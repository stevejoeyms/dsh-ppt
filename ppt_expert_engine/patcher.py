"""Targeted slide rework patcher (Mode A: SVG lane, Mode B: .pptx --roundtrip lane)."""

from __future__ import annotations

import hashlib
import json
import re
import shutil
from pathlib import Path
from typing import Any

from .compiler import build_pptx
from .errors import EngineError
from .qa_lint import lint_pre_svgs
from .security import (
    atomic_write_bytes,
    atomic_write_json,
    atomic_write_text,
    parse_xml_safe,
    project_root,
    resolve_contained_path,
    validate_pptx_archive,
)
from .vendor import run_ppt_master_script, verify_vendor_integrity
from .workflow import (
    _check_idempotency,
    _record_idempotency,
    _validate_id,
    load_run_state,
    require_confirmed_plan,
    run_dir_for,
    save_run_state,
    verify_contract_integrity,
)


def _sha256_file(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def apply_review_patch(
    workspace_root: str | Path,
    run_id: str,
    target_patches: list[dict[str, Any]],
    caller_op_id: str | None = None,
    mode: str = "svg_patch",
    source_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Apply targeted slide patches with non-target SHA-256 locking and rework_round <= 2."""
    rdir = run_dir_for(workspace_root, run_id)
    state = load_run_state(rdir)
    contract = verify_contract_integrity(rdir)
    plan_doc = require_confirmed_plan(rdir)

    req_payload = {
        "mode": mode,
        "target_patches": target_patches,
        "source_pptx": str(source_pptx) if source_pptx else None,
    }
    cached = _check_idempotency(state, "apply-review-patch", caller_op_id, req_payload)
    if cached is not None:
        return cached

    max_rounds = int(contract.get("l1_locks", {}).get("max_rework_rounds_ceiling", 2))
    current_round = int(state.get("rework_round", 0))
    if state.get("stage") == "needs_human" or current_round >= max_rounds:
        state["stage"] = "needs_human"
        save_run_state(rdir, state)
        raise EngineError(
            "REWORK_CAP_EXCEEDED",
            f"Rework round limit ({max_rounds}) exceeded; human review required.",
            {"rework_round": current_round, "max_rework_rounds": max_rounds},
        )

    if not isinstance(target_patches, list) or not target_patches:
        raise EngineError("INVALID_PATCH_REQUEST", "target_patches must be a non-empty list.")

    ws = Path(workspace_root).resolve()
    allowed = [ws, project_root()]

    if mode == "svg_patch":
        declared_ids = [s["slide_id"] for s in plan_doc.get("slides", [])]
        target_ids: set[str] = set()
        patch_contents: dict[str, str] = {}
        for item in target_patches:
            sid = _validate_id(str(item.get("slide_id", "")), "slide_id")
            if sid not in declared_ids:
                raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{sid}' is not in confirmed plan.")
            svg_src = resolve_contained_path(item["svg_path"], allowed)
            svg_txt = svg_src.read_text(encoding="utf-8")
            parse_xml_safe(svg_txt)
            target_ids.add(sid)
            patch_contents[sid] = svg_txt

        # Snapshot non-target SHA-256
        non_target_hashes = {
            sid: _sha256_file(rdir / "pages" / sid / "slide.svg")
            for sid in declared_ids
            if sid not in target_ids and (rdir / "pages" / sid / "slide.svg").exists()
        }

        next_round = current_round + 1
        backup_dir = rdir / ".review" / "backup" / f"round_{next_round}"
        backup_dir.mkdir(parents=True, exist_ok=True)
        for sid in target_ids:
            src = rdir / "pages" / sid / "slide.svg"
            if src.exists():
                atomic_write_text(backup_dir / f"{sid}.svg", src.read_text(encoding="utf-8"))

        try:
            for sid, txt in patch_contents.items():
                atomic_write_text(rdir / "pages" / sid / "slide.svg", txt)

            target_svg_paths = [rdir / "pages" / sid / "slide.svg" for sid in sorted(target_ids)]
            lint_res = lint_pre_svgs(target_svg_paths, contract, run_vendor_checker=True)
            if not lint_res["ok"]:
                raise EngineError("PRE_GATE_FAILED", "Patched SVG failed qa_lint --stage pre.", lint_res)

            for sid, old_hash in non_target_hashes.items():
                new_hash = _sha256_file(rdir / "pages" / sid / "slide.svg")
                if new_hash != old_hash:
                    raise EngineError("UNEXPECTED_SIBLING_MUTATION", f"Non-target slide '{sid}' mutated.")

            build_res = build_pptx(workspace_root, run_id)
        except Exception:
            # Restore backup on failure; do NOT increment rework_round or record caller_op_id
            for sid in target_ids:
                bak = backup_dir / f"{sid}.svg"
                if bak.exists():
                    atomic_write_text(rdir / "pages" / sid / "slide.svg", bak.read_text(encoding="utf-8"))
            raise

        state = load_run_state(rdir)
        state["rework_round"] = next_round
        state["stage"] = "rework_applied"
        result = {
            "ok": True,
            "mode": mode,
            "run_id": run_id,
            "rework_round": next_round,
            "patched_slides": sorted(target_ids),
            "locked_slides": sorted(non_target_hashes.keys()),
            "output_pptx": build_res["output_pptx"],
        }
        atomic_write_json(rdir / "review_patch_request.json", {**req_payload, "result": result, "status": "applied"})
        _record_idempotency(state, "apply-review-patch", caller_op_id, req_payload, result)
        save_run_state(rdir, state)
        return result

    elif mode == "roundtrip_patch":
        if not source_pptx:
            raise EngineError("INVALID_PATCH_REQUEST", "roundtrip_patch requires source_pptx.")
        src_pptx_path = resolve_contained_path(source_pptx, allowed)
        validate_pptx_archive(src_pptx_path)
        verify_vendor_integrity()

        next_round = current_round + 1
        rt_ws = rdir / ".review" / f"roundtrip_{next_round}"
        if rt_ws.exists():
            shutil.rmtree(rt_ws)
        rt_ws.mkdir(parents=True, exist_ok=True)

        unpack_proc = run_ppt_master_script(
            "pptx_to_svg.py",
            [str(src_pptx_path), "-o", str(rt_ws), "--roundtrip"],
            cwd=rdir,
            check_attribution=False,
        )
        if unpack_proc.returncode != 0:
            raise EngineError(
                "ROUNDTRIP_UNPACK_FAILED",
                "pptx_to_svg.py --roundtrip failed.",
                {"stderr": unpack_proc.stderr.strip()[-400:]},
            )

        flat_dir = rt_ws / "authoring-svg-flat"
        all_slide_svgs = sorted(flat_dir.glob("slide_*.svg"))
        if not all_slide_svgs:
            raise EngineError("ROUNDTRIP_UNPACK_FAILED", "No authoring-svg-flat/slide_*.svg emitted.")

        target_files: set[str] = set()
        patch_contents_rt: dict[Path, str] = {}
        for item in target_patches:
            slide_num = int(item["slide_number"])
            fname = f"slide_{slide_num:02d}.svg"
            target_path = resolve_contained_path(flat_dir / fname, [flat_dir])
            if not target_path.exists():
                raise EngineError("UNKNOWN_SLIDE_ID", f"Slide {fname} not found in roundtrip workspace.")
            svg_src = resolve_contained_path(item["svg_path"], allowed)
            svg_txt = svg_src.read_text(encoding="utf-8")
            parse_xml_safe(svg_txt)
            target_files.add(fname)
            patch_contents_rt[target_path] = svg_txt

        non_target_rt = {p.name: _sha256_file(p) for p in all_slide_svgs if p.name not in target_files}

        for tp, txt in patch_contents_rt.items():
            atomic_write_text(tp, txt)

        qc_rt = run_ppt_master_script(
            "svg_quality_checker.py",
            [str(rt_ws), "--roundtrip", "--json"],
            cwd=rdir,
            check_attribution=False,
        )
        if qc_rt.returncode != 0:
            raise EngineError(
                "PRE_GATE_FAILED",
                "svg_quality_checker.py --roundtrip failed.",
                {"stdout": qc_rt.stdout.strip()[-400:]},
            )

        for fname, old_h in non_target_rt.items():
            if _sha256_file(flat_dir / fname) != old_h:
                raise EngineError("UNEXPECTED_SIBLING_MUTATION", f"Non-target {fname} mutated in roundtrip.")

        out_pptx = rdir / "exports" / f"{run_id}_patched_r{next_round}.pptx"
        tmp_out = rt_ws / f"out_r{next_round}.pptx"
        comp_rt = run_ppt_master_script(
            "svg_to_pptx.py",
            [str(rt_ws), "-o", str(tmp_out), "--roundtrip"],
            cwd=rdir,
            check_attribution=False,
        )
        if comp_rt.returncode != 0 or not tmp_out.exists():
            raise EngineError(
                "COMPILE_FAILED",
                "svg_to_pptx.py --roundtrip failed.",
                {"stdout": comp_rt.stdout.strip()[-400:], "stderr": comp_rt.stderr.strip()[-400:]},
            )
        atomic_write_bytes(out_pptx, tmp_out.read_bytes())

        state["rework_round"] = next_round
        state["stage"] = "rework_applied"
        state["export_pptx"] = str(out_pptx)
        result = {
            "ok": True,
            "mode": mode,
            "run_id": run_id,
            "rework_round": next_round,
            "patched_slides": sorted(target_files),
            "locked_slides": sorted(non_target_rt.keys()),
            "output_pptx": str(out_pptx),
        }
        atomic_write_json(rdir / "review_patch_request.json", {**req_payload, "result": result, "status": "applied"})
        _record_idempotency(state, "apply-review-patch", caller_op_id, req_payload, result)
        save_run_state(rdir, state)
        return result

    else:
        raise EngineError("INVALID_PATCH_REQUEST", f"Unsupported patch mode: {mode}")
