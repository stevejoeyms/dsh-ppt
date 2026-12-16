"""PPT Master staging bridge and native PPTX compiler wrapper."""

from __future__ import annotations

import json
import os
import posixpath
import shutil
import uuid
import zipfile
from pathlib import Path
from typing import Any

from .errors import EngineError
from .qa_lint import lint_pre_svgs
from .security import (
    atomic_write_bytes,
    atomic_write_json,
    atomic_write_text,
    canonical_sha256,
    parse_xml_safe,
    resolve_writable_workspace_path,
)
from .vendor import run_ppt_master_script, verify_vendor_integrity
from .workflow import (
    canonical_plan_sha256,
    file_sha256,
    invalidate_build_state,
    load_run_state,
    require_confirmed_plan,
    resolve_active_slides,
    run_dir_for,
    run_lock,
    save_run_state,
    verify_contract_integrity,
)


def _synthesize_spec_lock(contract: dict[str, Any], primary_language: str = "zh-CN") -> str:
    w = contract["canvas"]["width_px"]
    h = contract["canvas"]["height_px"]
    typo = contract["typography"]
    profile = contract.get("profile", {})
    colors = contract["color_slots"]
    ff = typo["svg_font_family"]
    body_pt = int(profile.get("body_font_pt_min", 14) or 14)
    body_px = round(body_pt / 0.75)
    title_px = round(max(24, body_pt + 10) / 0.75)
    sub_px = round(max(12, body_pt - 2) / 0.75)
    foot_px = round(max(10, body_pt - 4) / 0.75)
    return f"""# Spec Lock ({contract['template_alias']} / {contract['theme_id']})

## communication
- primary_language: {primary_language}

## pptx_structure
- mode: flat

## canvas
- format: 16:9
- viewBox: 0 0 {w} {h}

## typography
- font_family: {ff}
- title_family: {ff}
- body_family: {ff}
- title: {title_px}
- subtitle: {sub_px}
- body: {body_px}
- footnote: {foot_px}

## colors
- bg: {colors['bg']}
- secondary_bg: {colors['surface']}
- text: {colors['text_primary']}
- text_secondary: {colors['text_muted']}
- primary: {colors['accent']}
- accent: {colors['accent']}
"""


def detect_expected_native_objects(slide_pairs: list[tuple[str, Path]]) -> dict[str, list[str]]:
    """Parse SVGs via defusedxml to collect expected native charts/tables per slide_id."""
    expected: dict[str, list[str]] = {}
    for sid, sf in slide_pairs:
        root = parse_xml_safe(sf.read_text(encoding="utf-8"))
        kinds: list[str] = []
        for elem in root.iter():
            val = (elem.attrib.get("data-pptx-replace-with") or "").strip().lower()
            if val in {"chart", "table"}:
                kinds.append(val)
        if kinds:
            expected[sid] = kinds
    return expected


def verify_compiled_native_objects(
    pptx_path: Path,
    expected: dict[str, list[str]],
    ordered_slide_ids: list[str] | None = None,
) -> dict[str, int]:
    """Verify compiled PPTX contains per-slide referenced OOXML chart/table parts when expected."""
    if not expected:
        return {"charts": 0, "tables": 0}
    total_charts = 0
    total_tables = 0
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        slide_id_to_idx: dict[str, int] = {}
        if ordered_slide_ids:
            slide_id_to_idx = {sid: i for i, sid in enumerate(ordered_slide_ids, start=1)}

        def _slide_chart_count(s_idx: int) -> int:
            sname = f"ppt/slides/slide{s_idx}.xml"
            rels_name = f"ppt/slides/_rels/slide{s_idx}.xml.rels"
            if sname not in names or rels_name not in names:
                return 0
            r_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
            cx_ns = "http://schemas.microsoft.com/office/drawing/2014/chartex"
            rel_chart = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
            rel_chart_ex = "http://schemas.microsoft.com/office/2014/relationships/chartEx"

            sroot = parse_xml_safe(zf.read(sname))
            chart_rids_std: set[str] = set()
            chart_rids_ex: set[str] = set()
            for elem in sroot.iter():
                if elem.tag == f"{{{c_ns}}}chart" and r_id_attr in elem.attrib:
                    chart_rids_std.add(elem.attrib[r_id_attr])
                elif elem.tag == f"{{{cx_ns}}}chart" and r_id_attr in elem.attrib:
                    chart_rids_ex.add(elem.attrib[r_id_attr])
            if not chart_rids_std and not chart_rids_ex:
                return 0

            rroot = parse_xml_safe(zf.read(rels_name))
            cnt = 0
            for elem in rroot.iter():
                if elem.tag.split("}")[-1].lower() != "relationship":
                    continue
                rid = str(elem.attrib.get("Id", ""))
                rtype = str(elem.attrib.get("Type", "")).strip()
                target = str(elem.attrib.get("Target", "")).strip()
                expected_root_tag: str | None = None
                if rid in chart_rids_std and rtype == rel_chart:
                    expected_root_tag = f"{{{c_ns}}}chartSpace"
                elif rid in chart_rids_ex and rtype == rel_chart_ex:
                    expected_root_tag = f"{{{cx_ns}}}chartSpace"
                if expected_root_tag is None:
                    continue
                resolved = (
                    target.lstrip("/")
                    if target.startswith("/")
                    else posixpath.normpath(posixpath.join("ppt/slides", target))
                )
                if resolved in names and resolved.startswith("ppt/charts/") and resolved.endswith(".xml"):
                    croot = parse_xml_safe(zf.read(resolved))
                    if croot.tag == expected_root_tag:
                        cnt += 1
            return cnt

        def _slide_table_count(s_idx: int) -> int:
            sname = f"ppt/slides/slide{s_idx}.xml"
            if sname not in names:
                return 0
            sroot = parse_xml_safe(zf.read(sname))
            dml_tbl = "{http://schemas.openxmlformats.org/drawingml/2006/main}tbl"
            return sum(1 for elem in sroot.iter() if elem.tag == dml_tbl)

        for sid, kinds in expected.items():
            need_charts = sum(1 for k in kinds if k == "chart")
            need_tables = sum(1 for k in kinds if k == "table")
            if sid in slide_id_to_idx:
                s_idx = slide_id_to_idx[sid]
                got_c = _slide_chart_count(s_idx)
                got_t = _slide_table_count(s_idx)
            else:
                # Fallback when caller omits ordered_slide_ids: check total referenced charts/tables across slides
                slide_indices = sorted(
                    int(n.removeprefix("ppt/slides/slide").removesuffix(".xml"))
                    for n in names
                    if n.startswith("ppt/slides/slide") and n.endswith(".xml")
                    and n.removeprefix("ppt/slides/slide").removesuffix(".xml").isdigit()
                )
                got_c = sum(_slide_chart_count(i) for i in slide_indices)
                got_t = sum(_slide_table_count(i) for i in slide_indices)
            total_charts += got_c
            total_tables += got_t
            if need_charts > 0 and got_c < need_charts:
                raise EngineError(
                    "NATIVE_OBJECT_DEGRADED",
                    f"Slide '{sid}' expected {need_charts} referenced native chart(s), got {got_c}.",
                    {"slide_id": sid, "expected": expected, "actual_charts": got_c},
                )
            if need_tables > 0 and got_t < need_tables:
                raise EngineError(
                    "NATIVE_OBJECT_DEGRADED",
                    f"Slide '{sid}' expected {need_tables} native table(s), got {got_t}.",
                    {"slide_id": sid, "expected": expected, "actual_tables": got_t},
                )
    return {"charts": total_charts, "tables": total_tables}


def build_pptx(
    workspace_root: str | Path,
    run_id: str,
    output_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Stage confirmed pages, run svg_quality_checker final gate, and compile via svg_to_pptx.py."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        contract = verify_contract_integrity(rdir)
        plan_doc = require_confirmed_plan(rdir, state, check_circuit_breaker=True)
        verify_vendor_integrity()

        active_slides = resolve_active_slides(rdir, state, plan_doc)
        if not active_slides:
            raise EngineError("INVALID_PLAN", "No slides in storyline_plan.json.")

        ws_root = Path(workspace_root).resolve()
        if output_pptx is not None:
            dest_pptx = resolve_writable_workspace_path(output_pptx, ws_root)
        else:
            dest_pptx = rdir / "exports" / f"{run_id}.pptx"

        staging = rdir / f".build_staging.{os.getpid()}.{uuid.uuid4().hex[:8]}"
        svg_out = staging / "svg_output"

        try:
            is_rt = state.get("authoritative_mode") == "pptx_roundtrip"
            svg_out.mkdir(parents=True, exist_ok=True)
            staged_svgs: list[Path] = []
            ordered_manifest: list[dict[str, str]] = []
            for idx, (sid, src_svg) in enumerate(active_slides, start=1):
                if not src_svg.exists():
                    raise EngineError("SLIDE_MISSING", f"Compiled SVG missing for slide '{sid}'.")
                svg_bytes = src_svg.read_bytes()
                dst_svg = svg_out / f"{idx:02d}_{sid}.svg"
                dst_svg.write_bytes(svg_bytes)
                staged_svgs.append(dst_svg)
                ordered_manifest.append({"slide_id": sid, "svg_sha256": file_sha256(src_svg)})

            lang = str(plan_doc.get("primary_language", "zh-CN"))
            atomic_write_text(staging / "spec_lock.md", _synthesize_spec_lock(contract, primary_language=lang))

            # Enforce deterministic pre-compile hard gate before compiling PPTX
            pre_res = lint_pre_svgs(staged_svgs, contract, run_vendor_checker=False, require_6zones=not is_rt)
            if not pre_res["ok"]:
                raise EngineError(
                    "PRE_GATE_FAILED",
                    "Deterministic pre-compile qa_lint blocked PPTX build.",
                    pre_res,
                )

            expected_native = detect_expected_native_objects(active_slides)
            has_native = bool(expected_native)
            tmp_pptx = staging / f"{run_id}.pptx"

            if is_rt:
                rt_dir = Path(str(state.get("active_roundtrip_dir", "")))
                if not rt_dir.is_dir():
                    raise EngineError("BUILD_FAILED", "Active roundtrip directory missing for pptx_roundtrip rebuild.")
                qc_rt = run_ppt_master_script(
                    "svg_quality_checker.py",
                    [str(rt_dir), "--roundtrip", "--json"],
                    cwd=rdir,
                    check_attribution=False,
                )
                if qc_rt.returncode != 0:
                    raise EngineError(
                        "PRE_GATE_FAILED",
                        "ppt-master svg_quality_checker --roundtrip failed.",
                        {"stdout": qc_rt.stdout.strip()[-500:], "stderr": qc_rt.stderr.strip()[-300:]},
                    )
                comp_proc = run_ppt_master_script(
                    "svg_to_pptx.py",
                    [str(rt_dir), "-o", str(tmp_pptx), "--roundtrip"],
                    cwd=rdir,
                    check_attribution=False,
                )
            else:
                # Produce validation/svg_quality_report.json required by ppt-master release_quality_gate
                qc_proc = run_ppt_master_script(
                    "svg_quality_checker.py",
                    [str(svg_out), "--canonical-authoring", "--stage", "final", "--json"],
                    cwd=staging,
                    check_attribution=False,
                )
                if qc_proc.returncode != 0:
                    raise EngineError(
                        "PRE_GATE_FAILED",
                        "ppt-master svg_quality_checker --stage final failed.",
                        {"stdout": qc_proc.stdout.strip()[-500:], "stderr": qc_proc.stderr.strip()[-300:]},
                    )

                cli_args = [str(staging), "-o", str(tmp_pptx), "--no-notes"]
                if has_native:
                    cli_args.append("--native-charts-and-tables")

                comp_proc = run_ppt_master_script(
                    "svg_to_pptx.py",
                    cli_args,
                    cwd=staging,
                    check_attribution=False,
                )
            if comp_proc.returncode != 0 or not tmp_pptx.exists():
                raise EngineError(
                    "COMPILE_FAILED",
                    "ppt-master svg_to_pptx.py failed.",
                    {"stdout": comp_proc.stdout.strip()[-500:], "stderr": comp_proc.stderr.strip()[-500:]},
                )

            native_counts = verify_compiled_native_objects(
                tmp_pptx,
                expected_native,
                ordered_slide_ids=[sid for sid, _ in active_slides],
            )

            roundtrip_receipt = None
            if is_rt:
                roundtrip_receipt = parse_roundtrip_receipt(
                    rt_dir,
                    tmp_pptx.stem,
                    expected_slide_count=len(active_slides),
                )

            atomic_write_bytes(dest_pptx, tmp_pptx.read_bytes())
            export_sha = file_sha256(dest_pptx)
            manifest = {
                "schema_version": "1.0",
                "run_id": run_id,
                "revision": int(state.get("revision", 1)),
                "authoritative_mode": state.get("authoritative_mode", "svg_authored"),
                **({"active_roundtrip_dir": state["active_roundtrip_dir"]} if is_rt and state.get("active_roundtrip_dir") else {}),
                **({"roundtrip_receipt": roundtrip_receipt} if roundtrip_receipt is not None else {}),
                "contract_sha256": state["contract_sha256"],
                "confirmed_plan_sha256": canonical_plan_sha256(plan_doc),
                "ordered_slides": ordered_manifest,
                "export_path": str(dest_pptx),
                "export_sha256": export_sha,
                "expected_native_objects": expected_native,
                "actual_native_counts": native_counts,
                "stale": False,
            }
            atomic_write_json(rdir / "build_manifest.json", manifest)
            invalidate_build_state(rdir, state)
            atomic_write_json(rdir / "build_manifest.json", manifest)
            state["stage"] = "built"
            state["export_pptx"] = str(dest_pptx)
            state["qa_passed"] = False
            state["last_build_manifest_sha256"] = canonical_sha256(manifest)
            save_run_state(rdir, state)
            return {
                "ok": True,
                "run_id": run_id,
                "output_pptx": str(dest_pptx),
                "export_sha256": export_sha,
                "slide_count": len(staged_svgs),
                "native_charts_and_tables": has_native,
                "native_counts": native_counts,
                **({"roundtrip_receipt": roundtrip_receipt} if roundtrip_receipt is not None else {}),
            }
        finally:
            if staging.exists():
                shutil.rmtree(staging, ignore_errors=True)


def parse_roundtrip_receipt(
    project_dir: Path,
    output_stem: str,
    expected_slide_count: int,
    target_slide_numbers: set[int] | None = None,
    require_zero_rebuild: bool = False,
) -> dict[str, Any]:
    """Parse and validate ppt-master postflight JSON 4-bucket roundtrip receipt."""
    report_path = project_dir / "validation" / f"{output_stem}.report.json"
    if not report_path.is_file():
        raise EngineError(
            "ROUNDTRIP_RECEIPT_MISSING",
            f"Missing ppt-master postflight receipt: {report_path}",
        )
    try:
        report = json.loads(report_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise EngineError("ROUNDTRIP_RECEIPT_INVALID", f"Invalid JSON in {report_path}: {exc}") from exc

    art = (report.get("source") or {}).get("authoring_roundtrip")
    if not isinstance(art, dict):
        raise EngineError("ROUNDTRIP_RECEIPT_INVALID", "Postflight receipt missing source.authoring_roundtrip.")
    summary = art.get("export_summary")
    if not isinstance(summary, dict):
        raise EngineError("ROUNDTRIP_RECEIPT_INVALID", "Postflight receipt missing export_summary.")

    buckets = ("passthrough", "cloned_passthrough", "patched", "rebuilt")
    counts: dict[str, int] = {}
    for b in buckets:
        val = summary.get(b, 0)
        if not isinstance(val, int) or isinstance(val, bool) or val < 0:
            raise EngineError("ROUNDTRIP_RECEIPT_INVALID", f"Invalid bucket count {b}={val!r}.")
        counts[b] = val
    bucket_sum = sum(counts.values())
    output_pages = summary.get("output_pages", bucket_sum)
    if bucket_sum != expected_slide_count or output_pages != expected_slide_count:
        raise EngineError(
            "ROUNDTRIP_RECEIPT_INVALID",
            f"Roundtrip bucket sum ({bucket_sum}) / output_pages ({output_pages}) != expected slides ({expected_slide_count}).",
            {"export_summary": summary, "expected_slide_count": expected_slide_count},
        )
    if require_zero_rebuild and counts["rebuilt"] != 0:
        raise EngineError(
            "ROUNDTRIP_UNEXPECTED_REBUILD",
            f"Delivery-only roundtrip expected rebuilt=0, got {counts['rebuilt']}.",
            {"export_summary": summary},
        )

    passthrough_info = art.get("source_slide_passthrough") or {}
    slide_entries = passthrough_info.get("slides") if isinstance(passthrough_info, dict) else None
    passthrough_slides: list[int] = []
    rebuilt_slides: list[int] = []
    if isinstance(slide_entries, list) and slide_entries:
        for entry in slide_entries:
            if isinstance(entry, dict):
                snum = entry.get("slide_number") or entry.get("output_slide_number") or entry.get("source_slide_number")
                outcome = str(entry.get("outcome") or entry.get("bucket") or entry.get("status") or "").strip().lower()
                if snum is None:
                    continue
                snum_int = int(snum)
                if outcome in {"passthrough", "cloned_passthrough", "patched"} or entry.get("passthrough") is True:
                    passthrough_slides.append(snum_int)
                elif outcome == "rebuilt" or entry.get("rebuilt") is True:
                    rebuilt_slides.append(snum_int)
            elif isinstance(entry, int):
                passthrough_slides.append(entry)

    if target_slide_numbers is not None:
        unexpected = [s for s in rebuilt_slides if s not in target_slide_numbers]
        if unexpected:
            raise EngineError(
                "ROUNDTRIP_UNEXPECTED_REBUILD",
                f"Untargeted slides unexpectedly rebuilt in roundtrip: {unexpected}",
                {"unexpected_rebuilt": unexpected, "target_slides": sorted(target_slide_numbers)},
            )
        expected_untargeted = set(range(1, expected_slide_count + 1)) - target_slide_numbers
        if expected_untargeted:
            if isinstance(slide_entries, list):
                missing_passthrough = sorted(expected_untargeted - set(passthrough_slides))
                if missing_passthrough:
                    raise EngineError(
                        "ROUNDTRIP_UNEXPECTED_REBUILD",
                        f"Untargeted slides missing from roundtrip passthrough list: {missing_passthrough}",
                        {
                            "missing_passthrough": missing_passthrough,
                            "passthrough_slides": sorted(set(passthrough_slides)),
                            "target_slides": sorted(target_slide_numbers),
                        },
                    )
            elif (counts["passthrough"] + counts["cloned_passthrough"]) < len(expected_untargeted):
                raise EngineError(
                    "ROUNDTRIP_UNEXPECTED_REBUILD",
                    "Roundtrip passthrough count is smaller than untargeted slide count.",
                    {"export_summary": summary, "target_slides": sorted(target_slide_numbers)},
                )
        if not rebuilt_slides and counts["rebuilt"] > len(target_slide_numbers):
            raise EngineError(
                "ROUNDTRIP_UNEXPECTED_REBUILD",
                f"Roundtrip rebuilt count ({counts['rebuilt']}) exceeds targeted slides ({len(target_slide_numbers)}).",
                {"export_summary": summary, "target_slides": sorted(target_slide_numbers)},
            )

    return {
        "report_path": str(report_path),
        "export_summary": {**counts, "output_pages": output_pages},
        "passthrough_slides": sorted(set(passthrough_slides)),
        "rebuilt_slides": sorted(set(rebuilt_slides)),
    }
