"""V6 S3 deterministic 0-token semantic extraction and S3->S4 lock verification."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Sequence

from pptx import Presentation

from .distill_assist import AssistConfig, AssistTracker, describe_rhetoric, extract_page_text_bboxes
from .distill_schemas import SCHEMA_VERSION, validate_document
from .distill_style import (
    build_safe_font_stack,
    extract_observed_fonts,
    extract_theme_scheme_colors,
    observe_colors,
)
from .errors import EngineError
from .security import canonical_sha256

_PATTERN_USAGE_HINTS: dict[str, str] = {
    "P01_cover_scope_nav": "Use for deck cover, section divider, or scope navigation.",
    "P02_exec_summary": "Use for executive summary, key takeaways, or structured narrative blocks.",
    "P03_chart_insight": "Use for data-driven chart insight paired with concise takeaway.",
    "P04_option_matrix": "Use for structured comparison matrix or tabular evaluation.",
    "P09_current_vs_target": "Use for two-column comparison, before/after, or current-vs-target framing.",
    "P11_process_service_blueprint": "Use for sequential process flow, milestones, or service blueprint.",
    "P14_concept_mechanism": "Use for conceptual mechanism, architecture, or grouped diagram.",
}


def compute_s3_sha256(spec: dict[str, Any]) -> str:
    """Compute canonical SHA-256 over S3 semantic spec excluding the lock field itself."""
    body = {k: v for k, v in spec.items() if k != "s3_sha256"}
    return canonical_sha256(body)


def validate_semantic_spec(spec: Any) -> dict[str, Any]:
    """Verify S3 semantic spec schema and canonical s3_sha256 integrity."""
    validated = validate_document("s3_semantic_spec", spec, error_code="INVALID_SEMANTIC_SPEC")
    expected = compute_s3_sha256(validated)
    if validated.get("s3_sha256") != expected:
        raise EngineError(
            "INVALID_SEMANTIC_SPEC",
            "S3 semantic spec s3_sha256 mismatch; artifact may be tampered or uncommitted.",
            {
                "expected_s3_sha256": expected,
                "actual_s3_sha256": validated.get("s3_sha256"),
            },
        )
    return validated


def verify_s3_lock(s3_spec: Any, expected_sha256: str | None) -> dict[str, Any]:
    """Fail-Closed S3->S4 lock check enforcing invariant I-06."""
    if not isinstance(expected_sha256, str) or not expected_sha256.strip():
        raise EngineError(
            "INVALID_SEMANTIC_SPEC",
            "Missing committed S3 semantic lock SHA-256; S4 cannot run before S3.",
        )
    if not isinstance(s3_spec, dict):
        raise EngineError(
            "INVALID_SEMANTIC_SPEC",
            "Missing S3 semantic spec; S4 cannot run before S3.",
        )
    validated = validate_semantic_spec(s3_spec)
    if validated["s3_sha256"] != expected_sha256:
        raise EngineError(
            "INVALID_SEMANTIC_SPEC",
            "S3 semantic lock SHA-256 mismatch against committed checkpoint.",
            {
                "expected_s3_sha256": expected_sha256,
                "actual_s3_sha256": validated["s3_sha256"],
            },
        )
    return validated


def _derive_slot_char_budgets(member_pages: list[dict[str, Any]]) -> tuple[list[str], dict[str, int], int]:
    slot_roles_set: set[str] = set()
    max_chars_per_slot: dict[str, int] = {}
    max_text_objs = 0

    for page in member_pages:
        text_objs = 0
        for obj in page.get("objects", []):
            role = str(obj.get("role", "free_shape"))
            if role in ("dt", "ftr", "sldnum"):
                continue
            slot_roles_set.add(role)
            if obj.get("category") == "text":
                text_objs += 1
            char_count = int(obj.get("text_char_count", 0) or 0)
            bbox = obj.get("bbox", [0.0, 0.0, 0.0, 0.0])
            area_budget = max(40, min(600, int((bbox[2] * bbox[3]) / 1200.0))) if len(bbox) == 4 else 120
            budget = max(char_count, area_budget)
            prev = max_chars_per_slot.get(role, 0)
            if budget > prev:
                max_chars_per_slot[role] = budget
        if text_objs > max_text_objs:
            max_text_objs = text_objs

    if not max_chars_per_slot:
        max_chars_per_slot["body"] = 240
    max_bullets = max(3, min(8, max_text_objs + 2))
    return sorted(slot_roles_set), max_chars_per_slot, max_bullets


def extract_semantics(
    s2_catalog: dict[str, Any],
    page_index: dict[str, Any],
    rendered_png_map: dict[str, Any] | None,
    s1_triage: dict[str, Any],
    source_pptx: Path | str | None = None,
    *,
    alias: str | None = None,
    job_dir: Path | str | None = None,
    assist_config: AssistConfig | None = None,
    assist_tracker: AssistTracker | None = None,
    forbidden_tokens: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Deterministic 0-token extraction of S3 layout usage guide, design language card, and S4 cleaning checklist."""
    pages_by_id = {p["page_id"]: p for p in page_index.get("pages", [])}
    has_hidden_slides = any(bool(p.get("hidden", False)) for p in page_index.get("pages", []))

    layout_usage_guide: dict[str, dict[str, Any]] = {}
    topologies: set[str] = set()

    for mode in s2_catalog.get("expression_modes", []):
        eid = str(mode["expression_id"])
        mapped_pattern = str(mode.get("mapped_pattern", "P14_concept_mechanism"))
        features = mode.get("expression_features", {})
        carrier = str(features.get("primary_visual_carrier", "text_blocks"))
        topology = str(features.get("content_region_topology", "single_panel"))
        topologies.add(topology)

        member_pages = [pages_by_id[pid] for pid in mode.get("member_page_ids", []) if pid in pages_by_id]
        slot_roles, max_chars_per_slot, max_bullets = _derive_slot_char_budgets(member_pages)

        hint = _PATTERN_USAGE_HINTS.get(
            mapped_pattern,
            f"Use for {carrier.replace('_', ' ')} layout with {topology.replace('_', ' ')} structure.",
        )
        forbidden = ["no_unapproved_rgb", "no_raw_business_data"]
        if carrier == "chart":
            forbidden.append("no_3d_charts")
        if carrier in ("grouped_diagram", "diagram_connector"):
            forbidden.append("no_overlapping_connectors")

        layout_usage_guide[eid] = {
            "expression_id": eid,
            "mapped_pattern": mapped_pattern,
            "when_to_use": hint,
            "max_bullets": max_bullets,
            "max_chars_per_slot": max_chars_per_slot,
            "slot_roles": slot_roles,
            "forbidden_uses": forbidden,
        }

    # Design language card (deterministic 0-token style extraction when source_pptx is available)
    if source_pptx is not None and Path(source_pptx).is_file():
        prs = Presentation(str(source_pptx))
        observed_fonts = extract_observed_fonts(prs)
        safe_stack = build_safe_font_stack(observed_fonts)
        scheme_colors = extract_theme_scheme_colors(prs)
        observed_palette = observe_colors(prs, scheme_colors)[:8]
    else:
        observed_fonts = []
        safe_stack = build_safe_font_stack([])
        scheme_colors = {
            "dk1": "#000000",
            "lt1": "#FFFFFF",
            "dk2": "#1F497D",
            "lt2": "#EEECE1",
            "accent1": "#4F81BD",
            "accent2": "#C0504D",
            "accent3": "#9BBB59",
            "accent4": "#8064A2",
            "accent5": "#4BACC6",
            "accent6": "#F79646",
        }
        observed_palette = []

    design_language_card: dict[str, Any] = {
        "canvas_aspect": "16:9",
        "typography_hierarchy": {
            "safe_font_stack": safe_stack,
            "observed_fonts": observed_fonts,
            "title_min_pt": 20,
            "body_min_pt": 11,
            "caption_min_pt": 9,
        },
        "color_discipline": {
            "scheme_colors": scheme_colors,
            "observed_top_colors": observed_palette,
            "wcag_body_min_ratio": 4.5,
            "wcag_graphic_min_ratio": 3.0,
            "bt709_min_delta": 12.0,
        },
        "layout_rhythm": {
            "triage_path": s1_triage.get("path", "B"),
            "expression_mode_count": len(layout_usage_guide),
            "dominant_topologies": sorted(topologies),
            "text_margin_buffer_ratio": 0.12,
        },
        "hard_taboos": [
            "no_3d_charts",
            "no_unapproved_rgb",
            "no_embedded_workbooks",
            "no_hidden_slide_leakage",
            "no_raw_business_text_in_shell",
        ],
        "soft_recommendations": [
            "prefer_placeholder_bound_slots",
            "keep_bullet_count_within_mode_budget",
            "preserve_16_9_safe_margins",
        ],
    }

    cleaning_checklist: dict[str, dict[str, Any]] = {}
    for variant in s2_catalog.get("selected_variants", []):
        vid = str(variant["variant_id"])
        pid = str(variant["page_id"])
        page = pages_by_id.get(pid, {})
        risks = set(page.get("risk_flags", []))
        counts = page.get("shape_counts", {})
        has_chart = int(counts.get("chart", 0) or 0) > 0
        has_text = int(counts.get("text", 0) or 0) > 0 or int(counts.get("table", 0) or 0) > 0
        cleaning_checklist[vid] = {
            "variant_id": vid,
            "expression_id": str(variant["expression_id"]),
            "page_id": pid,
            "slide_part": str(variant["slide_part"]),
            "risk_flags": sorted(risks),
            "text_to_placeholder": has_text or True,
            "strip_embedded_workbooks": True,
            "strip_chart_caches": has_chart or True,
            "strip_cropped_pixels": "cropped_image" in risks or int(counts.get("image", 0) or 0) > 0,
            "strip_notes": True,
            "strip_hidden_slides": has_hidden_slides or ("hidden" in risks),
        }

    node_tracker = assist_tracker if assist_tracker is not None else AssistTracker()
    calls_before = node_tracker.llm_call_count
    png_map = rendered_png_map or {}
    if assist_config is not None and "s3" in assist_config.enabled_nodes:
        seen_recs = set(design_language_card["soft_recommendations"])
        for eid, guide in layout_usage_guide.items():
            rep_png = None
            rep_pid = None
            for mode in s2_catalog.get("expression_modes", []):
                if str(mode.get("expression_id")) == eid:
                    for pid in mode.get("member_page_ids", []):
                        if pid in png_map:
                            rep_png = png_map[pid]
                            rep_pid = pid
                            break
                    break
            rep_bboxes = extract_page_text_bboxes(pages_by_id.get(rep_pid)) if rep_pid else []
            r_res = describe_rhetoric(
                alias or "default",
                job_dir,
                eid,
                rep_png,
                {
                    "expression_id": eid,
                    "mapped_pattern": guide["mapped_pattern"],
                    "slot_roles": guide["slot_roles"],
                },
                assist_config,
                tracker=node_tracker,
                forbidden_tokens=forbidden_tokens,
                text_bboxes=rep_bboxes,
            )
            if r_res.get("visual_rhetoric") is not None:
                guide["visual_rhetoric"] = r_res["visual_rhetoric"]
            for rec in r_res.get("soft_recommendations", []):
                if rec not in seen_recs:
                    seen_recs.add(rec)
                    design_language_card["soft_recommendations"].append(rec)

    spec: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "triage_path": str(s1_triage.get("path", "B")),
        "rendered_page_count": len(rendered_png_map or {}),
        "layout_usage_guide": layout_usage_guide,
        "design_language_card": design_language_card,
        "cleaning_checklist": cleaning_checklist,
        "assist_status": node_tracker.assist_status if (assist_config and "s3" in assist_config.enabled_nodes) else "disabled",
        "llm_call_count": node_tracker.llm_call_count - calls_before,
    }
    spec["s3_sha256"] = compute_s3_sha256(spec)
    return validate_semantic_spec(spec)
