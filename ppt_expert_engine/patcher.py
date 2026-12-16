"""Targeted slide rework patcher (Mode A: SVG lane, Mode B: .pptx --roundtrip lane)."""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import uuid
from pathlib import Path
from typing import Any

from .compiler import (
    build_pptx,
    detect_expected_native_objects,
    parse_roundtrip_receipt,
    verify_compiled_native_objects,
)
from .errors import EngineError
from .qa_lint import lint_post_pptx, lint_pre_svgs, run_qa_gate
from .security import (
    atomic_write_bytes,
    atomic_write_json,
    atomic_write_text,
    canonical_sha256,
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
    canonical_plan_sha256,
    file_sha256,
    load_run_state,
    require_confirmed_plan,
    run_dir_for,
    run_lock,
    save_run_state,
    slide_svg_sort_key,
    verify_contract_integrity,
)


def _sha256_file(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def _effective_max_rework_rounds(contract: dict[str, Any]) -> int:
    l1_cap = int(contract.get("l1_locks", {}).get("max_rework_rounds_ceiling", 2))
    profile_cap = int(contract.get("profile", {}).get("max_rework_rounds", l1_cap))
    return min(l1_cap, profile_cap)


def unpack_roundtrip(
    workspace_root: str | Path,
    run_id: str,
    source_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Unpack a PPTX into an isolated .review/unpack directory for roundtrip editing."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        verify_contract_integrity(rdir)
        verify_vendor_integrity()

        ws = Path(workspace_root).resolve()
        allowed = [ws, project_root()]
        raw_src = source_pptx or state.get("export_pptx")
        if not raw_src:
            raise EngineError("INVALID_PATCH_REQUEST", "No source_pptx provided and no built export_pptx exists.")
        src_pptx_path = resolve_contained_path(raw_src, allowed)
        validate_pptx_archive(src_pptx_path, error_code="ROUNDTRIP_UNPACK_FAILED")

        unpack_dir = rdir / ".review" / f"unpack_{os.getpid()}_{uuid.uuid4().hex[:8]}"
        unpack_dir.mkdir(parents=True, exist_ok=True)
        proc = run_ppt_master_script(
            "pptx_to_svg.py",
            [str(src_pptx_path), "-o", str(unpack_dir), "--roundtrip"],
            cwd=rdir,
            check_attribution=False,
        )
        if proc.returncode != 0:
            shutil.rmtree(unpack_dir, ignore_errors=True)
            raise EngineError(
                "ROUNDTRIP_UNPACK_FAILED",
                "pptx_to_svg.py --roundtrip failed.",
                {"stderr": proc.stderr.strip()[-400:]},
            )
        flat_dir = unpack_dir / "authoring-svg-flat"
        svgs = sorted(flat_dir.glob("slide_*.svg"), key=slide_svg_sort_key)
        if not svgs:
            shutil.rmtree(unpack_dir, ignore_errors=True)
            raise EngineError("ROUNDTRIP_UNPACK_FAILED", "No authoring-svg-flat/slide_*.svg emitted.")
        return {
            "ok": True,
            "run_id": run_id,
            "unpack_dir": str(unpack_dir),
            "authoring_svg_flat_dir": str(flat_dir),
            "slides": [str(p) for p in svgs],
        }


def apply_review_patch(
    workspace_root: str | Path,
    run_id: str,
    target_patches: list[dict[str, Any]],
    caller_op_id: str | None = None,
    mode: str = "svg_patch",
    source_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Apply targeted slide patches with non-target SHA-256 locking and effective rework cap."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        contract = verify_contract_integrity(rdir)
        plan_doc = require_confirmed_plan(rdir, state)

        ws = Path(workspace_root).resolve()
        allowed = [ws, project_root()]

        patch_content_hashes: list[dict[str, Any]] = []
        if isinstance(target_patches, list):
            for item in target_patches:
                if isinstance(item, dict) and item.get("svg_path"):
                    try:
                        p_res = resolve_contained_path(item["svg_path"], allowed)
                        p_sha = _sha256_file(p_res) if p_res.is_file() else None
                    except EngineError:
                        p_sha = None
                    patch_content_hashes.append(
                        {
                            "slide_id": item.get("slide_id"),
                            "slide_number": item.get("slide_number"),
                            "svg_path": str(item.get("svg_path")),
                            "svg_sha256": p_sha,
                        }
                    )
                else:
                    patch_content_hashes.append({"raw": item})

        src_sha = None
        if source_pptx:
            try:
                sp_res = resolve_contained_path(source_pptx, allowed)
                if sp_res.is_file():
                    src_sha = _sha256_file(sp_res)
            except EngineError:
                src_sha = None

        req_payload = {
            "mode": mode,
            "target_patches": target_patches,
            "patch_content_hashes": patch_content_hashes,
            "source_pptx": str(source_pptx) if source_pptx else None,
            "source_pptx_sha256": src_sha,
        }
        cached = _check_idempotency(state, "apply-review-patch", caller_op_id, req_payload)
        if cached is not None:
            cur_r = int(state.get("rework_round", 0))
            rec_r = cached.get("rework_round")
            if isinstance(rec_r, int) and cur_r not in {rec_r, max(0, rec_r - 1)}:
                raise EngineError(
                    "IDEMPOTENCY_CONFLICT",
                    f"caller_op_id '{caller_op_id}' belongs to rework_round={rec_r}, current={cur_r}.",
                )
            return cached

        max_rounds = _effective_max_rework_rounds(contract)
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

        if mode == "svg_patch":
            if state.get("authoritative_mode") == "pptx_roundtrip":
                raise EngineError(
                    "REVISION_CONFLICT",
                    "Run is in pptx_roundtrip revision mode; subsequent patches must use mode='roundtrip_patch'.",
                )
            declared_ids = [s["slide_id"] for s in plan_doc.get("slides", [])]
            target_ids: set[str] = set()
            patch_contents: dict[str, str] = {}
            for idx, item in enumerate(target_patches):
                if not isinstance(item, dict) or not item.get("slide_id") or not item.get("svg_path"):
                    raise EngineError("INVALID_PATCH_REQUEST", f"Patch #{idx} requires 'slide_id' and 'svg_path'.")
                sid = _validate_id(str(item["slide_id"]), "slide_id")
                if sid not in declared_ids:
                    raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{sid}' is not in confirmed plan.")
                svg_src = resolve_contained_path(item["svg_path"], allowed)
                svg_txt = svg_src.read_text(encoding="utf-8")
                parse_xml_safe(svg_txt)
                target_ids.add(sid)
                patch_contents[sid] = svg_txt

            non_target_hashes = {
                sid: _sha256_file(rdir / "pages" / sid / "slide.svg")
                for sid in declared_ids
                if sid not in target_ids and (rdir / "pages" / sid / "slide.svg").exists()
            }

            next_round = current_round + 1
            backup_dir = rdir / ".review" / "backup" / f"round_{next_round}"
            if backup_dir.exists():
                shutil.rmtree(backup_dir)
            backup_dir.mkdir(parents=True, exist_ok=True)
            for sid in target_ids:
                pdir = rdir / "pages" / sid
                pdir.mkdir(parents=True, exist_ok=True)
                src = pdir / "slide.svg"
                if src.exists():
                    atomic_write_text(backup_dir / f"{sid}.svg", src.read_text(encoding="utf-8"))
                meta_src = pdir / "meta.json"
                if meta_src.exists():
                    atomic_write_text(backup_dir / f"{sid}.meta.json", meta_src.read_text(encoding="utf-8"))
            state_backup = (rdir / "run_state.json").read_text(encoding="utf-8")
            bm_path = rdir / "build_manifest.json"
            bm_backup = bm_path.read_text(encoding="utf-8") if bm_path.exists() else None
            qa_path = rdir / "qa_report.json"
            qa_backup = qa_path.read_text(encoding="utf-8") if qa_path.exists() else None
            prev_export_raw = state.get("export_pptx") or str(rdir / "exports" / f"{run_id}.pptx")
            prev_export_path = Path(prev_export_raw)
            prev_export_bytes = prev_export_path.read_bytes() if prev_export_path.is_file() else None

            try:
                for sid, txt in patch_contents.items():
                    pdir = rdir / "pages" / sid
                    atomic_write_text(pdir / "slide.svg", txt)
                    atomic_write_json(
                        pdir / "meta.json",
                        {"slide_id": sid, "svg_sha256": hashlib.sha256(txt.encode("utf-8")).hexdigest()},
                    )

                target_svg_paths = [rdir / "pages" / sid / "slide.svg" for sid in sorted(target_ids)]
                lint_res = lint_pre_svgs(target_svg_paths, contract, run_vendor_checker=True)
                if not lint_res["ok"]:
                    raise EngineError("PRE_GATE_FAILED", "Patched SVG failed qa_lint --stage pre.", lint_res)

                for sid, old_hash in non_target_hashes.items():
                    new_hash = _sha256_file(rdir / "pages" / sid / "slide.svg")
                    if new_hash != old_hash:
                        raise EngineError("UNEXPECTED_SIBLING_MUTATION", f"Non-target slide '{sid}' mutated.")

                state["revision"] = int(state.get("revision", 1)) + 1
                state["rework_round"] = next_round
                save_run_state(rdir, state)
                build_res = build_pptx(workspace_root, run_id)
                post_res = lint_post_pptx(Path(build_res["output_pptx"]), expected_slide_count=len(declared_ids))
                if not post_res["ok"]:
                    raise EngineError("POST_GATE_FAILED", "Patched PPTX failed post-lint.", post_res)
                run_qa_gate(workspace_root, run_id)
            except Exception:
                for sid in target_ids:
                    pdir = rdir / "pages" / sid
                    bak = backup_dir / f"{sid}.svg"
                    if bak.exists():
                        atomic_write_text(pdir / "slide.svg", bak.read_text(encoding="utf-8"))
                    else:
                        (pdir / "slide.svg").unlink(missing_ok=True)
                    mbak = backup_dir / f"{sid}.meta.json"
                    if mbak.exists():
                        atomic_write_text(pdir / "meta.json", mbak.read_text(encoding="utf-8"))
                    else:
                        (pdir / "meta.json").unlink(missing_ok=True)
                if prev_export_bytes is not None:
                    atomic_write_bytes(prev_export_path, prev_export_bytes)
                else:
                    prev_export_path.unlink(missing_ok=True)
                atomic_write_text(rdir / "run_state.json", state_backup)
                if bm_backup is not None:
                    atomic_write_text(bm_path, bm_backup)
                else:
                    bm_path.unlink(missing_ok=True)
                if qa_backup is not None:
                    atomic_write_text(qa_path, qa_backup)
                else:
                    qa_path.unlink(missing_ok=True)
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
            if source_pptx:
                raw_src = source_pptx
            else:
                bm_path = rdir / "build_manifest.json"
                if not bm_path.is_file():
                    raise EngineError("STALE_BUILD_ARTIFACT", "Missing build_manifest.json for default roundtrip source.")
                bm_cur = json.loads(bm_path.read_text(encoding="utf-8"))
                if (
                    bm_cur.get("stale") is True
                    or bm_cur.get("revision") != state.get("revision")
                    or state.get("last_build_manifest_sha256") != canonical_sha256(bm_cur)
                ):
                    raise EngineError(
                        "STALE_BUILD_ARTIFACT",
                        "Default export_pptx is stale; rebuild via build-pptx before roundtrip patching.",
                    )
                raw_src = bm_cur.get("export_path") or state.get("export_pptx")
                if not raw_src or not Path(raw_src).is_file() or file_sha256(Path(raw_src)) != bm_cur.get("export_sha256"):
                    raise EngineError(
                        "STALE_BUILD_ARTIFACT",
                        "Default export_pptx is missing or modified since build_manifest.json was recorded.",
                    )
            if not raw_src:
                raise EngineError("INVALID_PATCH_REQUEST", "roundtrip_patch requires source_pptx or existing export_pptx.")
            src_pptx_path = resolve_contained_path(raw_src, allowed)
            validate_pptx_archive(src_pptx_path, error_code="ROUNDTRIP_UNPACK_FAILED")
            verify_vendor_integrity()

            next_round = current_round + 1
            rt_ws = rdir / ".review" / f"roundtrip_{next_round}"
            if rt_ws.exists():
                shutil.rmtree(rt_ws)
            rt_ws.mkdir(parents=True, exist_ok=True)

            try:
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
                all_slide_svgs = sorted(flat_dir.glob("slide_*.svg"), key=slide_svg_sort_key)
                if not all_slide_svgs:
                    raise EngineError("ROUNDTRIP_UNPACK_FAILED", "No authoring-svg-flat/slide_*.svg emitted.")

                ordered_plan = sorted(
                    plan_doc.get("slides", []),
                    key=lambda s: (s.get("seq", 10**9), slide_svg_sort_key(Path(str(s["slide_id"])))),
                )
                if len(all_slide_svgs) != len(ordered_plan):
                    raise EngineError(
                        "ROUNDTRIP_UNPACK_FAILED",
                        f"Roundtrip slide count ({len(all_slide_svgs)}) != confirmed plan count ({len(ordered_plan)}).",
                    )

                target_files: set[str] = set()
                patch_contents_rt: dict[Path, str] = {}
                for idx, item in enumerate(target_patches):
                    if not isinstance(item, dict) or "slide_number" not in item or not item.get("svg_path"):
                        raise EngineError(
                            "INVALID_PATCH_REQUEST",
                            f"Roundtrip patch #{idx} requires 'slide_number' and 'svg_path'.",
                        )
                    try:
                        slide_num = int(item["slide_number"])
                    except (TypeError, ValueError) as exc:
                        raise EngineError("INVALID_PATCH_REQUEST", f"Invalid slide_number in patch #{idx}.") from exc
                    if slide_num < 1:
                        raise EngineError("INVALID_PATCH_REQUEST", f"slide_number must be >= 1 (got {slide_num}).")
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

                post_res = lint_post_pptx(tmp_out, expected_slide_count=len(all_slide_svgs))
                if not post_res["ok"]:
                    raise EngineError("POST_GATE_FAILED", "Roundtrip PPTX failed post-lint.", post_res)

                slide_pairs = [(sl["slide_id"], svg_p) for sl, svg_p in zip(ordered_plan, all_slide_svgs)]
                expected_native = detect_expected_native_objects(slide_pairs)
                native_counts = verify_compiled_native_objects(
                    tmp_out,
                    expected_native,
                    ordered_slide_ids=[sid for sid, _ in slide_pairs],
                )
                target_slide_nums = {int(item["slide_number"]) for item in target_patches}
                rt_receipt = parse_roundtrip_receipt(
                    rt_ws,
                    tmp_out.stem,
                    expected_slide_count=len(all_slide_svgs),
                    target_slide_numbers=target_slide_nums,
                )

                out_pptx = rdir / "exports" / f"{run_id}_patched_r{next_round}.pptx"
                tmp_bytes = tmp_out.read_bytes()
                export_sha = hashlib.sha256(tmp_bytes).hexdigest()

                ordered_manifest = [
                    {"slide_id": sid, "svg_sha256": file_sha256(sp)} for sid, sp in slide_pairs
                ]
                new_rev = int(state.get("revision", 1)) + 1
                manifest = {
                    "schema_version": "1.0",
                    "run_id": run_id,
                    "revision": new_rev,
                    "authoritative_mode": "pptx_roundtrip",
                    "active_roundtrip_dir": str(rt_ws),
                    "roundtrip_receipt": rt_receipt,
                    "contract_sha256": state["contract_sha256"],
                    "confirmed_plan_sha256": canonical_plan_sha256(plan_doc),
                    "ordered_slides": ordered_manifest,
                    "export_path": str(out_pptx),
                    "export_sha256": export_sha,
                    "expected_native_objects": expected_native,
                    "actual_native_counts": native_counts,
                    "stale": False,
                }
                cand_state = {
                    **state,
                    "revision": new_rev,
                    "authoritative_mode": "pptx_roundtrip",
                    "active_roundtrip_dir": str(rt_ws),
                    "rework_round": next_round,
                    "export_pptx": str(out_pptx),
                    "qa_passed": False,
                    "last_build_manifest_sha256": canonical_sha256(manifest),
                }
                qa_res = run_qa_gate(
                    workspace_root,
                    run_id,
                    candidate_state=cand_state,
                    candidate_manifest=manifest,
                    candidate_pptx=tmp_out,
                    commit=False,
                )
                qa_report = {k: v for k, v in qa_res.items() if k != "ok"}

                # Candidate QA certified in isolated rt_ws; now commit active artifacts, with run_state.json last.
                atomic_write_bytes(out_pptx, tmp_bytes)
                atomic_write_json(rdir / "build_manifest.json", manifest)
                atomic_write_json(rdir / "qa_report.json", qa_report)

                result = {
                    "ok": True,
                    "mode": mode,
                    "run_id": run_id,
                    "rework_round": next_round,
                    "patched_slides": sorted(target_files),
                    "locked_slides": sorted(non_target_rt.keys()),
                    "output_pptx": str(out_pptx),
                    "export_sha256": export_sha,
                    "roundtrip_receipt": rt_receipt,
                }
                atomic_write_json(rdir / "review_patch_request.json", {**req_payload, "result": result, "status": "applied"})
                cand_state["stage"] = "rework_applied"
                cand_state["qa_passed"] = True
                _record_idempotency(cand_state, "apply-review-patch", caller_op_id, req_payload, result)
                save_run_state(rdir, cand_state)
                return result
            except Exception:
                shutil.rmtree(rt_ws, ignore_errors=True)
                raise

        else:
            raise EngineError("INVALID_PATCH_REQUEST", f"Unsupported patch mode: {mode}")
