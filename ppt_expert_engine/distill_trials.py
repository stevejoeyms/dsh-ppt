"""V6 S5 3-tier density trial synthesis, rendering, and layout safety checks."""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any, Callable, Sequence

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Inches, Pt

from .distill_assist import AssistConfig, AssistTracker, inspect_trials
from .distill_schemas import SCHEMA_VERSION, validate_document
from .errors import EngineError
from .theme_validator import evaluate_theme_rules

TIERS: tuple[str, ...] = ("minimal", "normal", "crowded")
DEFAULT_FONT_FLOOR_PT = 9.0
_SLIDE_WIDTH_EMU = Emu(12192000)   # 13.333 in (16:9)
_SLIDE_HEIGHT_EMU = Emu(6858000)   # 7.5 in (16:9)


def _hex_to_rgb_tuple(hex_color: str) -> tuple[int, int, int]:
    h = hex_color.strip().lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _tier_payload(mode_label: str, tier: str) -> tuple[str, list[str], float]:
    if tier == "minimal":
        return (
            f"{mode_label} - Key Takeaway",
            [
                "Core metric improved by 14% year-over-year.",
                "Execution remains on schedule across primary regions.",
            ],
            14.0,
        )
    if tier == "normal":
        return (
            f"{mode_label} - Quarterly Performance & Drivers",
            [
                "Revenue grew 14.2% YoY driven by enterprise renewals and expansion.",
                "Gross margin expanded 180 bps following infrastructure optimization.",
                "Operating leverage improved across EMEA and APAC delivery hubs.",
                "Next quarter focus: accelerate mid-market onboarding velocity.",
            ],
            13.0,
        )
    # crowded (designed to fit comfortably within default 11.8 x 5.2 in box at 11pt)
    return (
        f"{mode_label} - Comprehensive Operational & Financial Breakdown",
        [
            "Enterprise ARR expanded 18% YoY with net dollar retention at 114%.",
            "Gross margin reached 74.5% as unit compute cost declined 12% QoQ.",
            "Sales cycle compressed by 9 days in regulated financial accounts.",
            "Product adoption: 82% of active seats use automated workflow checks.",
            "Support SLA compliance held at 99.4% across all priority tiers.",
            "Channel partners contributed 27% of net-new bookings in Q4.",
        ],
        11.0,
    )


def _boxes_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ax2, ay2 = ax1 + aw, ay1 + ah
    bx2, by2 = bx1 + bw, by1 + bh
    return not (ax2 <= bx1 or bx2 <= ax1 or ay2 <= by1 or by2 <= ay1)


def _estimate_text_overflow(text: str, box_w_in: float, box_h_in: float, font_size_pt: float) -> bool:
    box_w_pt = max(1.0, box_w_in * 72.0)
    box_h_pt = max(1.0, box_h_in * 72.0)
    chars_per_line = max(8, int(box_w_pt / max(1.0, font_size_pt * 0.55)))
    total_lines = 0
    for para in text.splitlines() or [""]:
        total_lines += max(1, math.ceil(len(para) / chars_per_line))
    required_h_pt = total_lines * font_size_pt * 1.35
    return required_h_pt > box_h_pt


def _invoke_renderer(
    renderer: Any | Callable[[Path, Path], Sequence[Path | str]] | None,
    pptx_path: Path,
    render_dir: Path,
    expected_count: int,
    bg_rgb: tuple[int, int, int],
    text_rgb: tuple[int, int, int],
    slide_labels: list[str],
) -> list[Path]:
    render_dir.mkdir(parents=True, exist_ok=True)
    if renderer is None:
        out_paths: list[Path] = []
        font = ImageFont.load_default()
        for idx, label in enumerate(slide_labels, start=1):
            p = render_dir / f"trial_{idx:03d}.png"
            img = Image.new("RGB", (960, 540), bg_rgb)
            draw = ImageDraw.Draw(img)
            draw.text((32, 32), label, fill=text_rgb, font=font)
            img.save(str(p), format="PNG")
            out_paths.append(p)
        return out_paths

    try:
        if callable(renderer):
            raw_outs = renderer(pptx_path, render_dir)
        elif hasattr(renderer, "render"):
            raw_outs = renderer.render(pptx_path, render_dir)
        else:
            raise TypeError("Renderer must be callable or provide a .render(pptx, out_dir) method.")
    except EngineError:
        raise
    except Exception as exc:
        raise EngineError(
            "TRIAL_RENDER_FAILED",
            f"Trial rendering failed: {exc}",
            {"pptx_path": str(pptx_path)},
        ) from exc

    paths = [Path(p) for p in (raw_outs or [])]
    if len(paths) != expected_count or any(not p.is_file() or p.stat().st_size == 0 for p in paths):
        raise EngineError(
            "TRIAL_RENDER_FAILED",
            f"Trial renderer produced {len(paths)}/{expected_count} valid PNGs.",
            {"expected_count": expected_count, "actual_count": len(paths)},
        )
    return paths


def run_trials(
    modes: Sequence[dict[str, Any] | str],
    shell_pptx: Path | str | None,
    theme_data: dict[str, Any],
    out_dir: Path | str,
    renderer: Any | Callable[[Path, Path], Sequence[Path | str]] | None = None,
    layout_overrides: dict[str, Any] | None = None,
    *,
    logo_rgb_locks: Any = None,
    font_floor_pt: float = DEFAULT_FONT_FLOOR_PT,
    strict_bt709: bool = True,
    alias: str | None = None,
    job_dir: Path | str | None = None,
    assist_config: AssistConfig | None = None,
    assist_tracker: AssistTracker | None = None,
    forbidden_tokens: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Run S5 theme validation and 3-tier ('minimal', 'normal', 'crowded') synthesis & render checks."""
    theme_val = evaluate_theme_rules(
        theme_data,
        logo_rgb_locks=logo_rgb_locks,
        diagnostic=False,
        strict_bt709=strict_bt709,
    )
    slots = theme_val["theme"]["color_slots"]
    bg_rgb = _hex_to_rgb_tuple(slots["bg"])
    text_rgb = _hex_to_rgb_tuple(slots["text_primary"])
    accent_rgb = _hex_to_rgb_tuple(slots["accent"])

    out_root = Path(out_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    trial_pptx = out_root / "s5_trials.pptx"
    render_dir = out_root / "trial_renders"

    mode_list = list(modes or [])
    if not mode_list:
        mode_list = [{"expression_id": "default_mode"}]

    if shell_pptx is not None and Path(shell_pptx).is_file():
        prs = Presentation(str(shell_pptx))
    else:
        prs = Presentation()
        prs.slide_width = _SLIDE_WIDTH_EMU
        prs.slide_height = _SLIDE_HEIGHT_EMU

    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    overrides = layout_overrides if isinstance(layout_overrides, dict) else {}

    trial_records: list[dict[str, Any]] = []
    layout_failures: list[dict[str, Any]] = []
    slide_labels: list[str] = []

    for mode_item in mode_list:
        if isinstance(mode_item, str):
            eid = mode_item
            vid = mode_item
        else:
            eid = str(mode_item.get("expression_id") or mode_item.get("mode_id") or "mode")
            vid = str(mode_item.get("variant_id") or eid)

        mode_ov = overrides.get(eid) or overrides.get(vid) or overrides.get("*") or {}

        for tier in TIERS:
            tier_ov = mode_ov.get(tier, {}) if isinstance(mode_ov, dict) else {}
            default_title, default_bullets, default_pt = _tier_payload(eid, tier)

            title_text = str(tier_ov.get("title", default_title))
            body_text = str(tier_ov.get("text", "\n".join(f"• {b}" for b in default_bullets)))
            font_pt = float(tier_ov.get("font_size_pt", default_pt))

            title_box = (
                float(tier_ov.get("title_left_in", 0.7)),
                float(tier_ov.get("title_top_in", 0.5)),
                float(tier_ov.get("title_width_in", 11.9)),
                float(tier_ov.get("title_height_in", 0.9)),
            )
            body_box = (
                float(tier_ov.get("body_left_in", 0.7)),
                float(tier_ov.get("body_top_in", 1.6)),
                float(tier_ov.get("box_width_in", 11.9)),
                float(tier_ov.get("box_height_in", 5.2)),
            )

            slide = prs.slides.add_slide(blank_layout)
            bg_fill = slide.background.fill
            bg_fill.solid()
            bg_fill.fore_color.rgb = RGBColor(*bg_rgb)

            t_shape = slide.shapes.add_textbox(
                Inches(title_box[0]), Inches(title_box[1]), Inches(title_box[2]), Inches(title_box[3])
            )
            tp = t_shape.text_frame.paragraphs[0]
            tp.text = title_text
            tp.font.size = Pt(max(12.0, font_pt + 6.0))
            tp.font.bold = True
            tp.font.color.rgb = RGBColor(*accent_rgb)

            b_shape = slide.shapes.add_textbox(
                Inches(body_box[0]), Inches(body_box[1]), Inches(body_box[2]), Inches(body_box[3])
            )
            b_tf = b_shape.text_frame
            b_tf.word_wrap = True
            bp = b_tf.paragraphs[0]
            bp.text = body_text
            bp.font.size = Pt(font_pt)
            bp.font.color.rgb = RGBColor(*text_rgb)

            overflow = bool(tier_ov.get("overflow", False)) or _estimate_text_overflow(
                body_text, body_box[2], body_box[3], font_pt
            )
            overlap = bool(tier_ov.get("overlap", False)) or _boxes_overlap(title_box, body_box)
            floor_breach = font_pt < font_floor_pt

            passed_tier = not (overflow or overlap or floor_breach)
            rec = {
                "expression_id": eid,
                "variant_id": vid,
                "tier": tier,
                "font_size_pt": font_pt,
                "overflow": overflow,
                "overlap": overlap,
                "font_floor_breach": floor_breach,
                "passed": passed_tier,
            }
            trial_records.append(rec)
            slide_labels.append(f"{eid} | {tier} | pt={font_pt}")
            if not passed_tier:
                layout_failures.append(rec)

    prs.save(str(trial_pptx))
    rendered_pngs = _invoke_renderer(
        renderer,
        trial_pptx,
        render_dir,
        len(trial_records),
        bg_rgb,
        text_rgb,
        slide_labels,
    )
    for rec, png in zip(trial_records, rendered_pngs):
        rec["png_path"] = str(png)

    if layout_failures:
        raise EngineError(
            "TRIAL_LAYOUT_FAILED",
            f"S5 layout trial failed on {len(layout_failures)} tier(s) (overflow/overlap/font floor breach).",
            {"failures": layout_failures},
        )

    node_tracker = assist_tracker if assist_tracker is not None else AssistTracker()
    calls_before = node_tracker.llm_call_count
    soft_warnings: list[dict[str, str]] = []
    if assist_config is not None and "s5" in assist_config.enabled_nodes:
        t_res = inspect_trials(
            alias or "default",
            job_dir,
            "s5_trials",
            rendered_pngs,
            {"status": "green", "passed": True, "red_flags": []},
            assist_config,
            tracker=node_tracker,
            forbidden_tokens=forbidden_tokens,
        )
        soft_warnings.extend(t_res.get("soft_warnings", []))

    result: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "passed": True,
        "color_slots": slots,
        "wcag_checks": theme_val["wcag_checks"],
        "trials": trial_records,
        "trial_results": trial_records,
        "trial_render_count": len(rendered_pngs),
        "theme_validation": theme_val,
        "trial_pptx_path": str(trial_pptx),
        "red_flags": [],
        "warnings": soft_warnings,
        "assist_status": node_tracker.assist_status if (assist_config and "s5" in assist_config.enabled_nodes) else "disabled",
        "llm_call_count": node_tracker.llm_call_count - calls_before,
    }
    validate_document("s5_theme_check", result, error_code="TRIAL_LAYOUT_FAILED")
    return result
