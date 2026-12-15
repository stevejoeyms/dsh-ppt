"""PPT Master staging bridge and native PPTX compiler wrapper."""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Any

from .errors import EngineError
from .qa_lint import lint_pre_svgs
from .security import atomic_write_bytes, atomic_write_text, resolve_contained_path
from .vendor import run_ppt_master_script, verify_vendor_integrity
from .workflow import (
    load_run_state,
    require_confirmed_plan,
    run_dir_for,
    save_run_state,
    verify_contract_integrity,
)


def _synthesize_spec_lock(contract: dict[str, Any]) -> str:
    w = contract["canvas"]["width_px"]
    h = contract["canvas"]["height_px"]
    typo = contract["typography"]
    colors = contract["color_slots"]
    ff = typo["svg_font_family"]
    return f"""# Spec Lock ({contract['template_alias']} / {contract['theme_id']})

## communication
- primary_language: zh-CN

## pptx_structure
- mode: flat

## canvas
- format: 16:9
- viewBox: 0 0 {w} {h}

## typography
- font_family: {ff}
- title_family: {ff}
- body_family: {ff}
- title: 30
- subtitle: 16
- body: 18
- footnote: 13

## colors
- bg: {colors['bg']}
- surface: {colors['surface']}
- primary: {colors['accent']}
- accent: {colors['accent']}
- text_primary: {colors['text_primary']}
- text_muted: {colors['text_muted']}
"""


def _has_native_chart_or_table_markers(svg_files: list[Path]) -> bool:
    for sf in svg_files:
        txt = sf.read_text(encoding="utf-8")
        if 'data-pptx-replace-with="chart"' in txt or 'data-pptx-replace-with="table"' in txt:
            return True
    return False


def build_pptx(
    workspace_root: str | Path,
    run_id: str,
    output_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Stage confirmed pages, run svg_quality_checker final gate, and compile via svg_to_pptx.py."""
    rdir = run_dir_for(workspace_root, run_id)
    state = load_run_state(rdir)
    contract = verify_contract_integrity(rdir)
    plan_doc = require_confirmed_plan(rdir)
    verify_vendor_integrity()

    slides = sorted(plan_doc.get("slides", []), key=lambda s: int(s.get("seq", 0)))
    if not slides:
        raise EngineError("INVALID_PLAN", "No slides in storyline_plan.json.")

    staging = rdir / ".build_staging"
    if staging.exists():
        shutil.rmtree(staging)
    svg_out = staging / "svg_output"
    svg_out.mkdir(parents=True, exist_ok=True)

    staged_svgs: list[Path] = []
    for idx, sl in enumerate(slides, start=1):
        sid = sl["slide_id"]
        src_svg = rdir / "pages" / sid / "slide.svg"
        if not src_svg.exists():
            raise EngineError("SLIDE_MISSING", f"Compiled SVG missing for slide '{sid}'.")
        dst_svg = svg_out / f"{idx:02d}_{sid}.svg"
        dst_svg.write_text(src_svg.read_text(encoding="utf-8"), encoding="utf-8")
        staged_svgs.append(dst_svg)

    atomic_write_text(staging / "spec_lock.md", _synthesize_spec_lock(contract))

    try:
        # Enforce deterministic pre-compile hard gate before compiling PPTX
        pre_res = lint_pre_svgs(staged_svgs, contract, run_vendor_checker=False)
        if not pre_res["ok"]:
            raise EngineError(
                "PRE_GATE_FAILED",
                "Deterministic pre-compile qa_lint blocked PPTX build.",
                pre_res,
            )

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

        has_native = _has_native_chart_or_table_markers(staged_svgs)
        ws_root = Path(workspace_root).resolve()
        if output_pptx is not None:
            dest_pptx = resolve_contained_path(output_pptx, [ws_root])
        else:
            dest_pptx = rdir / "exports" / f"{run_id}.pptx"

        tmp_pptx = staging / f"{run_id}.pptx"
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

        atomic_write_bytes(dest_pptx, tmp_pptx.read_bytes())
        state["stage"] = "built"
        state["export_pptx"] = str(dest_pptx)
        save_run_state(rdir, state)
        return {
            "ok": True,
            "run_id": run_id,
            "output_pptx": str(dest_pptx),
            "slide_count": len(staged_svgs),
            "native_charts_and_tables": has_native,
        }
    finally:
        if staging.exists():
            shutil.rmtree(staging, ignore_errors=True)
