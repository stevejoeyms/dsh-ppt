"""V6 M1 preview_by_mode.pptx builder (1 variant = 1 slide, no truncation) and R/Y/G gate evaluator."""

from __future__ import annotations

import os
import uuid
from pathlib import Path
from typing import Any, Mapping

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Inches, Pt

from .distill_schemas import SCHEMA_VERSION
from .errors import EngineError
from .security import atomic_write_json

_SLIDE_WIDTH_EMU = Emu(12192000)   # 13.333 in (16:9)
_SLIDE_HEIGHT_EMU = Emu(6858000)   # 7.5 in (16:9)


def evaluate_m1_gate(catalog: dict[str, Any]) -> dict[str, Any]:
    """Evaluate R/Y/G M1 quality gate from s2_catalog."""
    coverage_ratio = float(catalog.get("coverage_ratio", 0.0))
    modes = list(catalog.get("expression_modes") or [])
    selected_variants = list(catalog.get("selected_variants") or [])
    warnings = list(catalog.get("warnings") or [])

    selected_by_mode: dict[str, int] = {}
    for v in selected_variants:
        eid = str(v.get("expression_id", ""))
        selected_by_mode[eid] = selected_by_mode.get(eid, 0) + 1

    blocked_modes = [
        str(m.get("expression_id", ""))
        for m in modes
        if selected_by_mode.get(str(m.get("expression_id", "")), 0) < 1
    ]
    scarcity_warnings = [w for w in warnings if isinstance(w, dict) and w.get("code") == "VARIANT_SCARCITY"]
    actionable_warnings = [
        w
        for w in warnings
        if isinstance(w, dict) and str(w.get("severity") or "warning").lower() != "info"
    ]

    reasons: list[str] = []
    if coverage_ratio < 1.0:
        reasons.append(f"coverage_ratio={coverage_ratio} < 1.0")
    if blocked_modes:
        reasons.append(f"{len(blocked_modes)} expression mode(s) lack a safe representative")

    if reasons:
        status = "red"
    elif actionable_warnings:
        status = "yellow"
        codes = sorted({str(w.get("code") or "WARNING") for w in actionable_warnings})
        reasons.append(
            f"{len(actionable_warnings)} actionable warning(s) flagged: {', '.join(codes)}"
        )
    else:
        status = "green"
        reasons.append("Full expression coverage; no actionable warnings")

    return {
        "status": status,
        "coverage_ratio": coverage_ratio,
        "scarcity_mode_count": len(scarcity_warnings),
        "blocked_mode_count": len(blocked_modes),
        "reasons": reasons,
    }


def evaluate_v6_gate(
    catalog: dict[str, Any],
    s4_cleaning: dict[str, Any],
    s5_theme_check: dict[str, Any],
    track_manifest: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Evaluate R/Y/G V6 production gate from S2 catalog, S4 cleaning, and S5 theme/trials."""
    m1_gate = evaluate_m1_gate(catalog)
    red_flags: list[dict[str, str]] = []
    warnings: list[dict[str, str]] = []
    seen_warn_codes: set[str] = set()

    def _add_red(code: str, msg: str) -> None:
        red_flags.append({"code": code, "message": msg})

    def _add_warn(code: str, msg: str) -> None:
        warnings.append({"code": code, "message": msg})
        seen_warn_codes.add(code)

    if float(catalog.get("coverage_ratio", 0.0)) < 1.0 or int(m1_gate.get("blocked_mode_count", 0)) > 0:
        _add_red("EXPRESSION_COVERAGE_INCOMPLETE", "Expression coverage < 1.0 or blocked mode without representative.")

    if not bool(s4_cleaning.get("sweep_passed", False)):
        _add_red("SANITIZATION_FAILED", "S4 zero-leakage sweep did not pass.")

    if int(s4_cleaning.get("clean_template_slide_count", -1)) != 0:
        _add_red(
            "SHELL_RECONSTRUCTION_FAILED",
            f"clean_template.pptx slide_count must be 0, got {s4_cleaning.get('clean_template_slide_count')}.",
        )

    if not bool(s5_theme_check.get("passed", False)):
        _add_red("THEME_OR_TRIAL_FAILED", "S5 theme validation or 3-tier layout trials failed.")

    for rf in (s5_theme_check.get("red_flags") or []):
        if isinstance(rf, dict):
            _add_red(str(rf.get("code") or "TEMPLATE_RED_FLAGS"), str(rf.get("message") or "S5 red flag"))
        else:
            _add_red("TEMPLATE_RED_FLAGS", str(rf))

    for w in (catalog.get("warnings") or []):
        if isinstance(w, dict):
            if str(w.get("severity") or "warning").lower() == "info":
                continue
            code = str(w.get("code") or "").strip()
            msg = str(w.get("message") or code)
            if code:
                _add_warn(code, msg)

    for w in (s5_theme_check.get("warnings") or []):
        if isinstance(w, dict):
            code = str(w.get("code") or "").strip()
            msg = str(w.get("message") or code)
            if code:
                _add_warn(code, msg)

    track_b_count = 0
    if isinstance(track_manifest, dict):
        track_b_count = int(track_manifest.get("track_b_count", 0) or 0)
    elif int(s4_cleaning.get("track_b_count", 0) or 0) > 0:
        track_b_count = int(s4_cleaning.get("track_b_count", 0) or 0)

    if track_b_count > 0 and "TRACK_B" not in seen_warn_codes and "TRACK_B_REFERENCE_ONLY" not in seen_warn_codes:
        _add_warn("TRACK_B", f"{track_b_count} variant(s) classified as Track B reference-only.")

    required_ack_codes = sorted(seen_warn_codes)
    if red_flags:
        status = "red"
        can_confirm = False
    elif required_ack_codes:
        status = "yellow"
        can_confirm = True
    else:
        status = "green"
        can_confirm = True

    return {
        "status": status,
        "can_confirm": can_confirm,
        "coverage_ratio": float(catalog.get("coverage_ratio", 0.0)),
        "red_flags": red_flags,
        "warnings": warnings,
        "required_ack_codes": required_ack_codes,
        "error_code": "TEMPLATE_RED_FLAGS" if red_flags else None,
        "reasons": [f["message"] for f in red_flags] or [w["message"] for w in warnings] or ["All V6 S4/S5/S6 gates passed"],
    }


def build_preview_deck(
    catalog: dict[str, Any],
    rendered_png_map: Mapping[str, str | Path],
    out_pptx: Path | str,
    *,
    analysis_only: bool = True,
) -> Path:
    """Build 16:9 preview_by_mode.pptx with 1 selected variant = 1 slide (no truncation)."""
    out_path = Path(out_pptx)
    variants = list(catalog.get("selected_variants") or [])

    prs = Presentation()
    prs.slide_width = _SLIDE_WIDTH_EMU
    prs.slide_height = _SLIDE_HEIGHT_EMU
    blank_layout = prs.slide_layouts[6]

    core = prs.core_properties
    core.title = "Distillation Mode Preview"
    core.subject = "human_preview_only"
    core.comments = (
        "Human review artifact only; not a delivery template and never a compile source."
    )

    for variant in variants:
        page_id = str(variant.get("page_id", ""))
        png_raw = rendered_png_map.get(page_id)
        if not png_raw:
            raise EngineError(
                "REPRESENTATIVE_RENDER_FAILED",
                f"Missing rendered PNG for selected variant '{variant.get('variant_id')}' (page_id={page_id}).",
                {"page_id": page_id, "variant_id": variant.get("variant_id")},
            )
        png_path = Path(png_raw)
        if not png_path.is_file():
            raise EngineError(
                "REPRESENTATIVE_RENDER_FAILED",
                f"Rendered PNG file not found for page_id={page_id}: {png_path}",
                {"page_id": page_id, "png_path": str(png_path)},
            )

        slide = prs.slides.add_slide(blank_layout)

        # Header metadata bar
        header_box = slide.shapes.add_textbox(Inches(0.35), Inches(0.18), Inches(9.4), Inches(0.55))
        tf = header_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        expr_id = str(variant.get("expression_id", ""))
        pattern_id = str(variant.get("mapped_pattern", ""))
        variant_id = str(variant.get("variant_id", ""))
        page_num = variant.get("page_number", "")
        p.text = f"expr={expr_id} | pattern={pattern_id} | variant={variant_id} | src_page={page_num}"
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = RGBColor(15, 23, 42)

        # Optional ANALYSIS ONLY banner
        if analysis_only:
            banner = slide.shapes.add_textbox(Inches(9.8), Inches(0.15), Inches(3.2), Inches(0.45))
            banner.fill.solid()
            banner.fill.fore_color.rgb = RGBColor(185, 28, 28)
            btf = banner.text_frame
            btf.word_wrap = True
            bp = btf.paragraphs[0]
            bp.text = "ANALYSIS ONLY - NOT FOR PRODUCTION"
            bp.font.size = Pt(10)
            bp.font.bold = True
            bp.font.color.rgb = RGBColor(255, 255, 255)

        # Rendered PNG preview
        slide.shapes.add_picture(
            str(png_path),
            Inches(0.65),
            Inches(0.85),
            width=Inches(12.0),
            height=Inches(6.35),
        )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.parent / f".{out_path.name}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp.pptx"
    try:
        prs.save(str(tmp_path))
        os.replace(tmp_path, out_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)

    return out_path


def build_mode_review_manifest(
    catalog: dict[str, Any],
    rendered_png_map: Mapping[str, str | Path],
    out_json: Path | str,
    *,
    base_dir: Path | str,
    track_manifest: dict[str, Any] | None = None,
) -> Path:
    """Write sanitized mode_review_manifest.json for human mode review.

    Contains only structural metadata (page numbers, relative PNG paths, track,
    classification_reason, geometry_family_id). No business text, no absolute paths.
    """
    base = Path(base_dir)
    track_by_variant: dict[str, dict[str, Any]] = {}
    if isinstance(track_manifest, dict):
        for entry in track_manifest.get("variants", []):
            if isinstance(entry, dict):
                track_by_variant[str(entry.get("variant_id", ""))] = entry

    selected_variants = list(catalog.get("selected_variants") or [])
    modes_out: list[dict[str, Any]] = []
    for mode in catalog.get("expression_modes", []):
        eid = str(mode.get("expression_id", ""))
        features = mode.get("expression_features", {}) or {}
        variants_out: list[dict[str, Any]] = []
        for v in selected_variants:
            if str(v.get("expression_id", "")) != eid:
                continue
            vid = str(v.get("variant_id", ""))
            png_raw = rendered_png_map.get(str(v.get("page_id", "")))
            png_rel = ""
            if png_raw:
                try:
                    png_rel = os.path.relpath(Path(png_raw), base)
                except ValueError:
                    png_rel = Path(png_raw).name
            t_entry = track_by_variant.get(vid, {})
            variants_out.append(
                {
                    "variant_id": vid,
                    "page_number": v.get("page_number"),
                    "preview_png": png_rel,
                    "track": t_entry.get("track", "unassigned"),
                    "classification_reason": t_entry.get("classification_reason", ""),
                    "geometry_family_id": str(
                        v.get("geometry_family_id")
                        or mode.get("geometry_family_id")
                        or ""
                    ),
                }
            )
        modes_out.append(
            {
                "expression_id": eid,
                "mapped_pattern": mode.get("mapped_pattern", ""),
                "primary_visual_carrier": features.get("primary_visual_carrier", ""),
                "variant_count": len(variants_out),
                "variants": variants_out,
            }
        )

    manifest: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "purpose": "human_preview_only",
        "mode_count": len(modes_out),
        "modes": modes_out,
    }
    out_path = Path(out_json)
    atomic_write_json(out_path, manifest)
    return out_path
