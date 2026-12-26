"""Targeted slide rework patcher (Mode A: SVG lane, Mode B: .pptx --roundtrip lane)."""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .compiler import (
    build_pptx,
    detect_expected_native_objects,
    parse_roundtrip_receipt,
    verify_compiled_native_objects,
)
from .errors import EngineError
from .preset_loader import load_review_rules
from .qa_lint import lint_post_pptx, lint_pre_svgs, run_qa_gate
from .rework_evidence import check_no_op_svg_patches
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


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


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


def _load_strict_json(path: Path, code: str, label: str) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError(code, f"Corrupt or unreadable {label} at {path.name}: {exc}") from exc
    if not isinstance(data, dict):
        raise EngineError(code, f"{label} at {path.name} must be a JSON object.")
    return data


def _validate_patch_binding(
    rdir: Path,
    state: dict[str, Any],
    plan_doc: dict[str, Any],
    target_patches: list[dict[str, Any]],
    *,
    mode: str,
    finding_ids: list[str] | None,
    base_export_sha256: str | None,
    origin: str,
) -> list[dict[str, Any]]:
    if origin not in {"legacy", "finding_bound", "user_requested"}:
        raise EngineError("INVALID_PATCH_REQUEST", f"Unsupported patch origin: {origin!r}")

    if finding_ids is None and base_export_sha256 is None and origin == "legacy":
        return []

    bm_path = rdir / "build_manifest.json"
    manifest: dict[str, Any] | None = None
    if bm_path.is_file():
        manifest = _load_strict_json(bm_path, "STALE_EXPORT_HASH", "build_manifest.json")

    if base_export_sha256 is not None:
        if (
            manifest is None
            or manifest.get("stale") is True
            or manifest.get("export_sha256") != base_export_sha256
        ):
            raise EngineError(
                "STALE_EXPORT_HASH",
                "base_export_sha256 does not match active build_manifest.json.",
                {"provided": base_export_sha256, "actual": manifest.get("export_sha256") if manifest else None},
            )

    if origin == "user_requested":
        return []

    if not isinstance(finding_ids, list) or not finding_ids or any(not isinstance(f, str) or not f.strip() for f in finding_ids):
        raise EngineError("INVALID_PATCH_REQUEST", "finding_ids must be a non-empty list of finding IDs.")

    if manifest is None or manifest.get("stale") is True:
        raise EngineError("STALE_BUILD_ARTIFACT", "build_manifest.json is missing or stale for finding-bound patch.")
    export_sha = str(manifest.get("export_sha256") or "")
    rev = int(state.get("revision", 1))

    rr_path = rdir / "render_report.json"
    rev_path = rdir / "review_report.json"
    if not rr_path.is_file() or not rev_path.is_file():
        raise EngineError("INVALID_PATCH_REQUEST", "Finding-bound patch requires render_report.json and review_report.json.")
    render_rep = _load_strict_json(rr_path, "INVALID_RENDER_REPORT", "render_report.json")
    review_rep = _load_strict_json(rev_path, "INVALID_REVIEW_REPORT", "review_report.json")

    if (
        render_rep.get("status") != "RENDERED"
        or render_rep.get("delivery_eligible") is not True
        or render_rep.get("export_sha256") != export_sha
        or int(render_rep.get("revision", -1)) != rev
    ):
        raise EngineError("STALE_RENDER_REPORT", "render_report.json is stale or not RENDERED for current build.")
    if (
        review_rep.get("delivery_eligible") is not True
        or review_rep.get("export_sha256") != export_sha
        or review_rep.get("render_sha256") != render_rep.get("render_sha256")
        or int(review_rep.get("revision", -1)) != rev
    ):
        raise EngineError("STALE_REVIEW_REPORT", "review_report.json is stale or not delivery_eligible for current render.")

    by_id = {
        str(f.get("finding_id")): f
        for f in review_rep.get("findings", [])
        if isinstance(f, dict) and f.get("finding_id")
    }
    selected: list[dict[str, Any]] = []
    for fid in finding_ids:
        f_obj = by_id.get(fid)
        if f_obj is None:
            raise EngineError("UNKNOWN_FINDING_ID", f"Finding '{fid}' not found in active review_report.json.")
        if f_obj.get("page_id") == "deck" or f_obj.get("scope") == "deck_wide":
            raise EngineError(
                "DECK_WIDE_REQUIRES_REPLAN",
                f"Finding '{fid}' is deck-wide; return to save-plan -> confirm-plan.",
            )
        if f_obj.get("decision") != "accept":
            raise EngineError(
                "INVALID_PATCH_REQUEST",
                f"Finding '{fid}' has decision={f_obj.get('decision')!r}; only decision='accept' can be patched.",
            )
        selected.append(f_obj)

    max_soft = int(load_review_rules()["review_rules"].get("max_soft_findings_per_round", 2))
    soft_count = sum(1 for f in selected if f.get("severity") in {"medium", "low"})
    if soft_count > max_soft:
        raise EngineError(
            "SOFT_FINDING_CAP_EXCEEDED",
            f"Selected {soft_count} medium/low findings, exceeding max_soft_findings_per_round={max_soft}.",
        )

    finding_pages = {str(f["page_id"]) for f in selected}
    target_pages: set[str] = set()
    if mode == "svg_patch":
        for item in target_patches:
            if isinstance(item, dict) and item.get("slide_id"):
                target_pages.add(str(item["slide_id"]))
    elif mode == "roundtrip_patch":
        ordered_plan = sorted(
            plan_doc.get("slides", []),
            key=lambda s: (s.get("seq", 10**9), slide_svg_sort_key(Path(str(s["slide_id"])))),
        )
        for item in target_patches:
            if isinstance(item, dict) and "slide_number" in item:
                snum = int(item["slide_number"])
                if 1 <= snum <= len(ordered_plan):
                    target_pages.add(str(ordered_plan[snum - 1]["slide_id"]))
    if finding_pages != target_pages:
        raise EngineError(
            "INVALID_PATCH_REQUEST",
            f"finding_ids pages {sorted(finding_pages)} do not match target_patches pages {sorted(target_pages)}.",
        )
    return selected


def _capture_patch_snapshot(
    rdir: Path,
    state: dict[str, Any],
    patch_id: str,
    run_id: str,
    slide_files: list[tuple[str, Path, Path | None]],
) -> dict[str, Any]:
    """Capture pre-patch immutable snapshot under .review/patches/<patch_id>/snapshot/."""
    patch_dir = rdir / ".review" / "patches" / patch_id
    snap_dir = patch_dir / "snapshot"
    slides_dir = snap_dir / "slides"
    slides_dir.mkdir(parents=True, exist_ok=True)

    atomic_write_text(snap_dir / "run_state.json", (rdir / "run_state.json").read_text(encoding="utf-8"))
    for fname in ("build_manifest.json", "qa_report.json", "review_patch_request.json"):
        fpath = rdir / fname
        if fpath.is_file():
            atomic_write_text(snap_dir / fname, fpath.read_text(encoding="utf-8"))

    pre_export_raw = state.get("export_pptx") or str(rdir / "exports" / f"{run_id}.pptx")
    pre_export_path = Path(pre_export_raw)
    pre_export_sha: str | None = None
    if pre_export_path.is_file():
        exp_bytes = pre_export_path.read_bytes()
        pre_export_sha = hashlib.sha256(exp_bytes).hexdigest()
        atomic_write_bytes(snap_dir / "export.pptx", exp_bytes)

    for label, svg_p, meta_p in slide_files:
        if svg_p.is_file():
            atomic_write_text(slides_dir / f"{label}.svg", svg_p.read_text(encoding="utf-8"))
        if meta_p is not None and meta_p.is_file():
            atomic_write_text(slides_dir / f"{label}.meta.json", meta_p.read_text(encoding="utf-8"))

    return {
        "patch_dir": patch_dir,
        "pre_revision": int(state.get("revision", 1)),
        "pre_authoritative_mode": state.get("authoritative_mode", "svg_authored"),
        "pre_active_roundtrip_dir": state.get("active_roundtrip_dir"),
        "pre_export_pptx": str(pre_export_path) if pre_export_sha else None,
        "pre_export_sha256": pre_export_sha,
    }


def _restore_metadata_backups(
    rdir: Path,
    state_backup: str,
    bm_path: Path,
    bm_backup: str | None,
    qa_path: Path,
    qa_backup: str | None,
    rpr_path: Path,
    rpr_backup: str | None,
    *,
    export_path: Path | None = None,
    export_backup: bytes | None = None,
) -> None:
    first_err: BaseException | None = None

    def _restore_bytes(path: Path, bak: bytes | None) -> None:
        nonlocal first_err
        try:
            if bak is not None:
                atomic_write_bytes(path, bak)
            else:
                path.unlink(missing_ok=True)
        except Exception as exc:
            if first_err is None:
                first_err = exc

    def _restore_text(path: Path, bak: str | None) -> None:
        nonlocal first_err
        try:
            if bak is not None:
                atomic_write_text(path, bak)
            else:
                path.unlink(missing_ok=True)
        except Exception as exc:
            if first_err is None:
                first_err = exc

    if export_path is not None:
        _restore_bytes(export_path, export_backup)
    _restore_text(rdir / "run_state.json", state_backup)
    for path, bak in ((bm_path, bm_backup), (qa_path, qa_backup), (rpr_path, rpr_backup)):
        _restore_text(path, bak)

    if first_err is not None:
        raise first_err


def _write_patch_receipt(
    snap_info: dict[str, Any],
    *,
    patch_id: str,
    run_id: str,
    mode: str,
    origin: str,
    finding_ids: list[str] | None,
    rework_round: int,
    new_revision: int,
    new_export_sha256: str,
    patched_slides: list[str],
) -> dict[str, Any]:
    receipt = {
        "schema_version": "2.0",
        "patch_id": patch_id,
        "run_id": run_id,
        "mode": mode,
        "origin": origin,
        "finding_ids": list(finding_ids or []),
        "rework_round": rework_round,
        "base_revision": snap_info["pre_revision"],
        "new_revision": new_revision,
        "base_export_sha256": snap_info["pre_export_sha256"],
        "new_export_sha256": new_export_sha256,
        "patched_slides": patched_slides,
        "pre_authoritative_mode": snap_info["pre_authoritative_mode"],
        "pre_active_roundtrip_dir": snap_info["pre_active_roundtrip_dir"],
        "pre_export_pptx": snap_info["pre_export_pptx"],
        "rolled_back": False,
        "created_at": _utc_now(),
    }
    atomic_write_json(snap_info["patch_dir"] / "receipt.json", receipt)
    return receipt


def apply_review_patch(
    workspace_root: str | Path,
    run_id: str,
    target_patches: list[dict[str, Any]],
    caller_op_id: str | None = None,
    mode: str = "svg_patch",
    source_pptx: str | Path | None = None,
    finding_ids: list[str] | None = None,
    base_export_sha256: str | None = None,
    origin: str = "legacy",
) -> dict[str, Any]:
    """Apply targeted slide patches with non-target SHA-256 locking, finding binding, and snapshot receipt."""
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
            "finding_ids": finding_ids,
            "base_export_sha256": base_export_sha256,
            "origin": origin,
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

        _validate_patch_binding(
            rdir,
            state,
            plan_doc,
            target_patches,
            mode=mode,
            finding_ids=finding_ids,
            base_export_sha256=base_export_sha256,
            origin=origin,
        )

        if mode == "svg_patch":
            if state.get("authoritative_mode") == "pptx_roundtrip":
                raise EngineError(
                    "REVISION_CONFLICT",
                    "Run is in pptx_roundtrip revision mode; subsequent patches must use mode='roundtrip_patch'.",
                )
            declared_ids = [s["slide_id"] for s in plan_doc.get("slides", [])]
            target_ids: set[str] = set()
            patch_contents: dict[str, str] = {}
            noop_check_items: list[tuple[str, Path, bytes]] = []
            for idx, item in enumerate(target_patches):
                if not isinstance(item, dict) or not item.get("slide_id") or not item.get("svg_path"):
                    raise EngineError("INVALID_PATCH_REQUEST", f"Patch #{idx} requires 'slide_id' and 'svg_path'.")
                sid = _validate_id(str(item["slide_id"]), "slide_id")
                if sid not in declared_ids:
                    raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{sid}' is not in confirmed plan.")
                svg_src = resolve_contained_path(item["svg_path"], allowed)
                svg_bytes = svg_src.read_bytes()
                svg_txt = svg_bytes.decode("utf-8")
                parse_xml_safe(svg_txt)
                noop_check_items.append((sid, rdir / "pages" / sid / "slide.svg", svg_bytes))
                target_ids.add(sid)
                patch_contents[sid] = svg_txt

            check_no_op_svg_patches(noop_check_items)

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
            rpr_path = rdir / "review_patch_request.json"
            rpr_backup = rpr_path.read_text(encoding="utf-8") if rpr_path.exists() else None
            prev_export_raw = state.get("export_pptx") or str(rdir / "exports" / f"{run_id}.pptx")
            prev_export_path = Path(prev_export_raw)
            prev_export_bytes = prev_export_path.read_bytes() if prev_export_path.is_file() else None

            patch_id = f"p{next_round:03d}_rev{int(state.get('revision', 1)) + 1:03d}_{uuid.uuid4().hex[:6]}"
            slide_snap_files = [
                (sid, rdir / "pages" / sid / "slide.svg", rdir / "pages" / sid / "meta.json")
                for sid in sorted(target_ids)
            ]
            snap_info = _capture_patch_snapshot(rdir, state, patch_id, run_id, slide_snap_files)

            try:
                from .deck_context import compute_slide_context_sha256

                fb_doc_patch: dict[str, Any] | None = None
                fb_path_patch = rdir / "fact_base.json"
                if fb_path_patch.is_file():
                    try:
                        loaded_fb_p = json.loads(fb_path_patch.read_text(encoding="utf-8"))
                        if isinstance(loaded_fb_p, dict):
                            fb_doc_patch = loaded_fb_p
                    except Exception:
                        fb_doc_patch = None

                for sid, txt in patch_contents.items():
                    pdir = rdir / "pages" / sid
                    atomic_write_text(pdir / "slide.svg", txt)
                    ctx_sha = compute_slide_context_sha256(contract, fb_doc_patch, plan_doc, sid)
                    meta_doc: dict[str, Any] = {
                        "slide_id": sid,
                        "svg_sha256": hashlib.sha256(txt.encode("utf-8")).hexdigest(),
                        "context_sha256": ctx_sha,
                        "semantic_context_sha256": ctx_sha,
                        "confirmed_plan_sha256": state.get("confirmed_plan_sha256"),
                    }
                    if state.get("confirmed_fact_base_sha256"):
                        meta_doc["confirmed_fact_base_sha256"] = state["confirmed_fact_base_sha256"]
                    atomic_write_json(pdir / "meta.json", meta_doc)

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
                post_res = lint_post_pptx(
                    Path(build_res["output_pptx"]),
                    expected_slide_count=len(declared_ids),
                    fact_doc=fb_doc_patch,
                )
                if not post_res["ok"]:
                    raise EngineError("POST_GATE_FAILED", "Patched PPTX failed post-lint.", post_res)
                run_qa_gate(workspace_root, run_id)

                state = load_run_state(rdir)
                state["rework_round"] = next_round
                state["stage"] = "rework_applied"
                new_rev = int(state.get("revision", 1))
                _write_patch_receipt(
                    snap_info,
                    patch_id=patch_id,
                    run_id=run_id,
                    mode=mode,
                    origin=origin,
                    finding_ids=finding_ids,
                    rework_round=next_round,
                    new_revision=new_rev,
                    new_export_sha256=build_res["export_sha256"],
                    patched_slides=sorted(target_ids),
                )
                state["last_patch_id"] = patch_id
                state.setdefault("patch_history", []).append(
                    {
                        "patch_id": patch_id,
                        "revision": new_rev,
                        "export_sha256": build_res["export_sha256"],
                        "rework_round": next_round,
                        "rolled_back": False,
                    }
                )
                result = {
                    "ok": True,
                    "mode": mode,
                    "run_id": run_id,
                    "patch_id": patch_id,
                    "revision": new_rev,
                    "rework_round": next_round,
                    "patched_slides": sorted(target_ids),
                    "locked_slides": sorted(non_target_hashes.keys()),
                    "output_pptx": build_res["output_pptx"],
                    "export_sha256": build_res["export_sha256"],
                }
                atomic_write_json(rpr_path, {**req_payload, "result": result, "status": "applied"})
                _record_idempotency(state, "apply-review-patch", caller_op_id, req_payload, result)
                save_run_state(rdir, state)
                return result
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
                try:
                    _restore_metadata_backups(
                        rdir,
                        state_backup,
                        bm_path,
                        bm_backup,
                        qa_path,
                        qa_backup,
                        rpr_path,
                        rpr_backup,
                        export_path=prev_export_path,
                        export_backup=prev_export_bytes,
                    )
                finally:
                    shutil.rmtree(snap_info["patch_dir"], ignore_errors=True)
                raise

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
            if source_pptx is not None and (
                base_export_sha256 is not None or finding_ids is not None or origin == "finding_bound"
            ):
                expected_sha = base_export_sha256
                if not expected_sha:
                    bm_verify_path = rdir / "build_manifest.json"
                    if not bm_verify_path.is_file():
                        raise EngineError(
                            "STALE_EXPORT_HASH",
                            "Missing build_manifest.json for roundtrip source_pptx verification.",
                        )
                    bm_verify = _load_strict_json(bm_verify_path, "STALE_EXPORT_HASH", "build_manifest.json")
                    expected_sha = bm_verify.get("export_sha256")
                actual_src_sha = file_sha256(src_pptx_path)
                if not expected_sha or actual_src_sha != expected_sha:
                    raise EngineError(
                        "STALE_EXPORT_HASH",
                        "Explicit source_pptx does not match expected export SHA-256.",
                        {"expected": expected_sha, "actual": actual_src_sha},
                    )
            verify_vendor_integrity()

            next_round = current_round + 1
            patch_id = f"p{next_round:03d}_rev{int(state.get('revision', 1)) + 1:03d}_{uuid.uuid4().hex[:6]}"
            rt_ws = rdir / ".review" / f"roundtrip_{next_round}"
            if rt_ws.exists():
                shutil.rmtree(rt_ws)
            rt_ws.mkdir(parents=True, exist_ok=True)
            state_backup = (rdir / "run_state.json").read_text(encoding="utf-8")
            bm_path = rdir / "build_manifest.json"
            bm_backup = bm_path.read_text(encoding="utf-8") if bm_path.exists() else None
            qa_path = rdir / "qa_report.json"
            qa_backup = qa_path.read_text(encoding="utf-8") if qa_path.exists() else None
            rpr_path = rdir / "review_patch_request.json"
            rpr_backup = rpr_path.read_text(encoding="utf-8") if rpr_path.exists() else None
            out_pptx = rdir / "exports" / f"{run_id}_patched_r{next_round}.pptx"
            out_pptx_backup = out_pptx.read_bytes() if out_pptx.is_file() else None
            snap_info: dict[str, Any] | None = None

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
                rt_noop_items: list[tuple[str, Path, bytes]] = []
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
                    svg_bytes = svg_src.read_bytes()
                    svg_txt = svg_bytes.decode("utf-8")
                    parse_xml_safe(svg_txt)
                    rt_noop_items.append((fname, target_path, svg_bytes))
                    target_files.add(fname)
                    patch_contents_rt[target_path] = svg_txt

                check_no_op_svg_patches(rt_noop_items)
                snap_info = _capture_patch_snapshot(rdir, state, patch_id, run_id, [])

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

                _write_patch_receipt(
                    snap_info,
                    patch_id=patch_id,
                    run_id=run_id,
                    mode=mode,
                    origin=origin,
                    finding_ids=finding_ids,
                    rework_round=next_round,
                    new_revision=new_rev,
                    new_export_sha256=export_sha,
                    patched_slides=sorted(target_files),
                )
                result = {
                    "ok": True,
                    "mode": mode,
                    "run_id": run_id,
                    "patch_id": patch_id,
                    "revision": new_rev,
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
                cand_state["last_patch_id"] = patch_id
                cand_state.setdefault("patch_history", []).append(
                    {
                        "patch_id": patch_id,
                        "revision": new_rev,
                        "export_sha256": export_sha,
                        "rework_round": next_round,
                        "rolled_back": False,
                    }
                )
                _record_idempotency(cand_state, "apply-review-patch", caller_op_id, req_payload, result)
                save_run_state(rdir, cand_state)
                return result
            except Exception:
                try:
                    if snap_info is not None:
                        _restore_metadata_backups(
                            rdir,
                            state_backup,
                            bm_path,
                            bm_backup,
                            qa_path,
                            qa_backup,
                            rpr_path,
                            rpr_backup,
                            export_path=out_pptx,
                            export_backup=out_pptx_backup,
                        )
                finally:
                    shutil.rmtree(rt_ws, ignore_errors=True)
                    if snap_info is not None:
                        shutil.rmtree(snap_info["patch_dir"], ignore_errors=True)
                raise

        else:
            raise EngineError("INVALID_PATCH_REQUEST", f"Unsupported patch mode: {mode}")


def rollback_review_patch(
    workspace_root: str | Path,
    run_id: str,
    patch_id: str | None = None,
) -> dict[str, Any]:
    """Roll forward a new revision restoring the stack-top patch snapshot without decrementing rework_round."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        verify_contract_integrity(rdir)

        if state.get("stage") == "needs_human":
            raise EngineError(
                "REWORK_CAP_EXCEEDED",
                "Run is in 'needs_human' state; rollback is blocked by circuit breaker.",
            )

        patches_dir = rdir / ".review" / "patches"
        receipt_files = sorted(patches_dir.glob("*/receipt.json")) if patches_dir.is_dir() else []
        if not receipt_files:
            raise EngineError("STALE_PATCH_SNAPSHOT", "No patch snapshots exist for this run.")

        receipts = [_load_strict_json(rf, "STALE_PATCH_SNAPSHOT", rf.name) for rf in receipt_files]
        receipts.sort(key=lambda r: (int(r.get("new_revision", 0)), str(r.get("created_at", ""))))
        top = receipts[-1]

        if top.get("rolled_back") is True:
            raise EngineError(
                "STALE_PATCH_SNAPSHOT",
                f"Stack-top patch '{top.get('patch_id')}' has already been rolled back.",
            )
        if patch_id is not None and patch_id != top.get("patch_id"):
            raise EngineError(
                "STALE_PATCH_SNAPSHOT",
                f"Only stack-top patch '{top.get('patch_id')}' can be rolled back (requested {patch_id!r}).",
            )

        cur_rev = int(state.get("revision", 1))
        if cur_rev != int(top.get("new_revision", -1)):
            raise EngineError(
                "STALE_PATCH_SNAPSHOT",
                f"Run revision ({cur_rev}) has drifted from stack-top patch revision ({top.get('new_revision')}).",
            )
        bm_path = rdir / "build_manifest.json"
        if not bm_path.is_file():
            raise EngineError("STALE_PATCH_SNAPSHOT", "build_manifest.json is missing.")
        cur_bm = _load_strict_json(bm_path, "STALE_PATCH_SNAPSHOT", "build_manifest.json")
        if cur_bm.get("stale") is True or cur_bm.get("export_sha256") != top.get("new_export_sha256"):
            raise EngineError(
                "STALE_PATCH_SNAPSHOT",
                "Active export_sha256 has drifted from stack-top patch; cannot roll back.",
            )

        top_id = str(top["patch_id"])
        snap_dir = patches_dir / top_id / "snapshot"
        snap_bm_path = snap_dir / "build_manifest.json"
        snap_exp_path = snap_dir / "export.pptx"
        if not snap_bm_path.is_file() or not snap_exp_path.is_file():
            raise EngineError("STALE_PATCH_SNAPSHOT", f"Incomplete snapshot in {snap_dir}.")

        pre_bm = _load_strict_json(snap_bm_path, "STALE_PATCH_SNAPSHOT", "snapshot/build_manifest.json")
        pre_mode = str(top.get("pre_authoritative_mode") or pre_bm.get("authoritative_mode") or "svg_authored")
        pre_rt_dir = top.get("pre_active_roundtrip_dir")
        pre_export_str = str(top.get("pre_export_pptx") or pre_bm.get("export_path") or (rdir / "exports" / f"{run_id}.pptx"))
        pre_export_dest = resolve_contained_path(pre_export_str, [rdir])

        if pre_mode == "svg_authored":
            slides_snap = snap_dir / "slides"
            if slides_snap.is_dir():
                for svg_file in sorted(slides_snap.glob("*.svg")):
                    sid = svg_file.stem
                    pdir = rdir / "pages" / sid
                    pdir.mkdir(parents=True, exist_ok=True)
                    atomic_write_text(pdir / "slide.svg", svg_file.read_text(encoding="utf-8"))
                    meta_file = slides_snap / f"{sid}.meta.json"
                    if meta_file.is_file():
                        atomic_write_text(pdir / "meta.json", meta_file.read_text(encoding="utf-8"))

        atomic_write_bytes(pre_export_dest, snap_exp_path.read_bytes())

        new_rev = cur_rev + 1
        pre_bm["revision"] = new_rev
        pre_bm["stale"] = False
        pre_bm["export_path"] = str(pre_export_dest)
        atomic_write_json(bm_path, pre_bm)

        state["revision"] = new_rev
        state["authoritative_mode"] = pre_mode
        if pre_rt_dir:
            state["active_roundtrip_dir"] = pre_rt_dir
        else:
            state.pop("active_roundtrip_dir", None)
        state["export_pptx"] = str(pre_export_dest)
        state["last_build_manifest_sha256"] = canonical_sha256(pre_bm)
        state["qa_passed"] = False
        state["stage"] = "built"
        # Preserve rework_round and op_receipts monotonically to prevent patch->rollback loops.
        save_run_state(rdir, state)

        run_qa_gate(workspace_root, run_id)

        top["rolled_back"] = True
        top["rolled_back_at"] = _utc_now()
        top["rollback_revision"] = new_rev
        atomic_write_json(patches_dir / top_id / "receipt.json", top)

        state = load_run_state(rdir)
        for entry in state.get("patch_history", []):
            if isinstance(entry, dict) and entry.get("patch_id") == top_id:
                entry["rolled_back"] = True
                entry["rollback_revision"] = new_rev
        state["last_rollback_patch_id"] = top_id
        save_run_state(rdir, state)

        return {
            "ok": True,
            "run_id": run_id,
            "rolled_back_patch_id": top_id,
            "revision": new_rev,
            "rework_round": state.get("rework_round", 0),
            "authoritative_mode": state.get("authoritative_mode"),
            "export_pptx": state.get("export_pptx"),
            "export_sha256": pre_bm.get("export_sha256"),
            "qa_passed": bool(state.get("qa_passed")),
        }
