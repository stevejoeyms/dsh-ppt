"""6-step offline template distillation pipeline wrapping ppt-master."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import uuid
from pathlib import Path
from typing import Any

import yaml
from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL, MSO_THEME_COLOR

from .errors import EngineError
from .security import (
    atomic_write_json,
    atomic_write_text,
    atomic_write_yaml,
    canonical_sha256,
    project_root,
    resolve_contained_path,
    validate_pptx_archive,
)
from .vendor import run_ppt_master_script, verify_vendor_integrity

_ALIAS_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{1,48}$")

# Safe Win/Mac/WPS font fallback mapping
FONT_FALLBACK_MAP: dict[str, dict[str, str]] = {
    "pingfang sc": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "hiragino sans gb": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "source han sans cn": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "noto sans sc": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "microsoft yahei": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "simhei": {"latin": "Arial", "ea_win": "SimHei", "ea_mac": "Heiti SC"},
    "calibri": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "arial": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "segoe ui": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "simsun": {"latin": "Arial", "ea_win": "SimSun", "ea_mac": "Songti SC"},
    "dengxian": {"latin": "Arial", "ea_win": "DengXian", "ea_mac": "PingFang SC"},
    "微软雅黑": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
}

DEFAULT_ZONES_6 = {
    "nav_bar": {"x": 80, "y": 28, "w": 1200, "h": 28},
    "status_badge": {"x": 1620, "y": 28, "w": 220, "h": 30},
    "title_band": {"x": 80, "y": 64, "w": 1520, "h": 76},
    "subtitle_scope": {"x": 80, "y": 146, "w": 1760, "h": 34},
    "canvas_body": {"x": 80, "y": 196, "w": 1760, "h": 804},
    "footer_source": {"x": 80, "y": 1018, "w": 1760, "h": 38},
}


def _templates_dir() -> Path:
    return project_root() / "templates"


def registry_path() -> Path:
    return _templates_dir() / "template_registry.yaml"


def load_registry() -> dict[str, Any]:
    rp = registry_path()
    if not rp.exists():
        return {"version": "1.0", "templates": {}}
    return yaml.safe_load(rp.read_text(encoding="utf-8")) or {"version": "1.0", "templates": {}}


def resolve_template_dir(alias: str) -> Path:
    """Resolve an explicit registered template alias; never guess fuzzily."""
    if not alias or not isinstance(alias, str) or not _ALIAS_RE.match(alias):
        raise EngineError("INVALID_PATH", f"Invalid template alias format: {alias!r}")
    reg = load_registry()
    entries = reg.get("templates", {})
    if alias not in entries:
        raise EngineError("UNKNOWN_TEMPLATE_ALIAS", f"Unregistered template alias: '{alias}'")
    tdir = resolve_contained_path(_templates_dir() / alias, [_templates_dir()])
    if not tdir.exists():
        raise EngineError("UNKNOWN_TEMPLATE_ALIAS", f"Template directory missing for '{alias}'")
    return tdir


def _map_pattern_for_layout(layout_name: str, roles: list[str]) -> tuple[str, str]:
    lname = layout_name.lower()
    if any(k in lname for k in ("cover", "title slide", "封面")):
        return "P01_cover_scope_nav", "core"
    if any(k in lname for k in ("section", "divider", "目录", "过渡", "ending", "封底")):
        return "P01_cover_scope_nav", "core"
    if any(k in lname for k in ("summary", "摘要")):
        return "P02_exec_summary", "core"
    if any(k in lname for k in ("chart", "data", "图表", "数据")) or any("chart" in r for r in roles):
        return "P03_chart_insight", "core"
    if any(k in lname for k in ("compare", "two content", "comparison", "对比")):
        return "P09_current_vs_target", "core"
    if any(k in lname for k in ("table", "matrix", "矩阵", "表格")) or any("table" in r for r in roles):
        return "P04_option_matrix", "core"
    if any(k in lname for k in ("process", "flow", "流程")):
        return "P11_process_service_blueprint", "core"
    if any(k in lname for k in ("blank", "空白", "content", "正文")):
        return "P02_exec_summary", "core"
    return "P14_concept_mechanism", "long_tail"


def _extract_observed_fonts(prs: Presentation) -> list[str]:
    fonts: set[str] = set()
    for master in prs.slide_masters:
        for shape in master.shapes:
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    if p.font.name:
                        fonts.add(p.font.name)
                    for run in p.runs:
                        if run.font.name:
                            fonts.add(run.font.name)
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    if p.font.name:
                        fonts.add(p.font.name)
                    for run in p.runs:
                        if run.font.name:
                            fonts.add(run.font.name)
    return sorted(fonts)


def _build_safe_font_stack(observed: list[str]) -> dict[str, Any]:
    mapped = FONT_FALLBACK_MAP["arial"]
    for f in observed:
        key = f.strip().lower()
        if key in FONT_FALLBACK_MAP:
            mapped = FONT_FALLBACK_MAP[key]
            break
    return {
        "latin": mapped["latin"],
        "ea_win": mapped["ea_win"],
        "ea_mac": mapped["ea_mac"],
        "svg_font_family": f"{mapped['latin']}, {mapped['ea_win']}, sans-serif",
        "observed_source_fonts": observed,
        "text_margin_buffer_ratio": 0.12,
    }


def _catalog_layouts(prs: Presentation) -> tuple[list[dict[str, Any]], int]:
    """Deduplicate layouts by (master_idx, sorted((role, idx, quantized_bbox)...))."""
    seen: set[tuple[Any, ...]] = set()
    catalog: list[dict[str, Any]] = []
    total_raw = 0
    for m_idx, master in enumerate(prs.slide_masters):
        for l_idx, layout in enumerate(master.slide_layouts):
            total_raw += 1
            roles: list[str] = []
            ph_items: list[tuple[str, int, tuple[int, int, int, int]]] = []
            qboxes: list[list[int]] = []
            for ph in layout.placeholders:
                ph_type = str(ph.placeholder_format.type).split(".")[-1].lower()
                ph_idx = int(getattr(ph.placeholder_format, "idx", 0) or 0)
                qbox = (
                    round((ph.left or 0) / 100000),
                    round((ph.top or 0) / 100000),
                    round((ph.width or 0) / 100000),
                    round((ph.height or 0) / 100000),
                )
                roles.append(ph_type)
                ph_items.append((ph_type, ph_idx, qbox))
                qboxes.append(list(qbox))
            sig = (m_idx, tuple(sorted(ph_items)))
            if sig in seen:
                continue
            seen.add(sig)
            pattern_id, tier = _map_pattern_for_layout(layout.name or f"layout_{l_idx}", roles)
            catalog.append(
                {
                    "layout_id": f"m{m_idx}_l{l_idx}",
                    "name": layout.name or f"Layout {l_idx}",
                    "master_index": m_idx,
                    "layout_index": l_idx,
                    "placeholder_roles": roles,
                    "placeholder_boxes": qboxes,
                    "mapped_pattern": pattern_id,
                    "tier": tier,
                }
            )
    return catalog, total_raw


def _strip_sample_slides(prs: Presentation, dest: Path) -> None:
    """Create clean_template.pptx keeping masters/layouts while removing sample body slides."""
    # Remove all non-first/non-fixed slides safely by dropping sldId XML nodes
    sld_id_lst = prs.slides._sldIdLst  # noqa: SLF001
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId
        prs.part.drop_rel(r_id)
        sld_id_lst.remove(sld_id)
    prs.save(str(dest))


def _render_anchor_a_svg(tokens: dict[str, Any]) -> str:
    z = tokens["zones_6"]
    ff = tokens["typography"]["svg_font_family"]
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     data-pptx-master="master_01" data-pptx-master-name="Corp Master"
     data-pptx-layout="layout_body_columns" data-pptx-layout-name="Swiss Minimal Columns Anchor A">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="{z['nav_bar']['x']},{z['nav_bar']['y']},{z['nav_bar']['w']},{z['nav_bar']['h']}">
    <text x="{z['nav_bar']['x']}" y="{z['nav_bar']['y'] + 20}" font-family="{ff}" font-size="14" fill="#64748B">SECTION 01 | CORE CAPABILITY</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="{z['status_badge']['x']},{z['status_badge']['y']},{z['status_badge']['w']},{z['status_badge']['h']}">
    <line x1="{z['status_badge']['x']}" y1="{z['status_badge']['y'] + 28}" x2="{z['status_badge']['x'] + z['status_badge']['w']}" y2="{z['status_badge']['y'] + 28}" stroke="#CBD5E1" stroke-width="1" />
    <text x="{z['status_badge']['x'] + 16}" y="{z['status_badge']['y'] + 21}" font-family="{ff}" font-size="14" fill="#475569">Illustrative</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="{z['title_band']['x']},{z['title_band']['y']},{z['title_band']['w']},{z['title_band']['h']}">
    <text x="{z['title_band']['x']}" y="{z['title_band']['y'] + 38}" font-family="{ff}" font-size="30" font-weight="bold" fill="#1A202C">Neutral Anchor A: Fine-Line Three-Column Synthesis</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="{z['subtitle_scope']['x']},{z['subtitle_scope']['y']},{z['subtitle_scope']['w']},{z['subtitle_scope']['h']}">
    <text x="{z['subtitle_scope']['x']}" y="{z['subtitle_scope']['y'] + 22}" font-family="{ff}" font-size="16" fill="#4A5568">Scope: Neutral benchmark sample | Unit: Index | Period: FY26</text>
    <line x1="{z['subtitle_scope']['x']}" y1="{z['subtitle_scope']['y'] + 38}" x2="{z['subtitle_scope']['x'] + z['subtitle_scope']['w']}" y2="{z['subtitle_scope']['y'] + 38}" stroke="#E2E8F0" stroke-width="1" />
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="{z['canvas_body']['x']},{z['canvas_body']['y']},{z['canvas_body']['w']},{z['canvas_body']['h']}">
    <line x1="80" y1="224" x2="620" y2="224" stroke="#1B4B8A" stroke-width="3" />
    <text x="80" y="268" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">01. Dimension Alpha</text>
    <text x="80" y="316" font-family="{ff}" font-size="18" fill="#1A202C">Primary evidence with neutral text.</text>
    <line x1="650" y1="224" x2="650" y2="920" stroke="#E2E8F0" stroke-width="1" />
    <line x1="680" y1="224" x2="1220" y2="224" stroke="#1B4B8A" stroke-width="3" />
    <text x="680" y="268" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">02. Dimension Beta</text>
    <text x="680" y="316" font-family="{ff}" font-size="18" fill="#1A202C">Balanced comparison with clean spacing.</text>
    <line x1="1250" y1="224" x2="1250" y2="920" stroke="#E2E8F0" stroke-width="1" />
    <line x1="1280" y1="224" x2="1840" y2="224" stroke="#1B4B8A" stroke-width="3" />
    <text x="1280" y="268" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">03. Dimension Gamma</text>
    <text x="1280" y="316" font-family="{ff}" font-size="18" fill="#1A202C">Third pillar keeps 15-25% whitespace.</text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="{z['footer_source']['x']},{z['footer_source']['y']},{z['footer_source']['w']},{z['footer_source']['h']}">
    <line x1="{z['footer_source']['x']}" y1="{z['footer_source']['y'] - 6}" x2="{z['footer_source']['x'] + z['footer_source']['w']}" y2="{z['footer_source']['y'] - 6}" stroke="#E2E8F0" stroke-width="1" />
    <text x="{z['footer_source']['x']}" y="{z['footer_source']['y'] + 22}" font-family="{ff}" font-size="13" fill="#64748B">Note: Synthetic anchor only. Source: Internal Benchmark Model</text>
  </g>
</svg>
"""


def _render_anchor_b_svg(tokens: dict[str, Any]) -> str:
    z = tokens["zones_6"]
    ff = tokens["typography"]["svg_font_family"]
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     data-pptx-master="master_01" data-pptx-master-name="Corp Master"
     data-pptx-layout="layout_data_insight" data-pptx-layout-name="Data Insight Anchor B">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="{z['nav_bar']['x']},{z['nav_bar']['y']},{z['nav_bar']['w']},{z['nav_bar']['h']}">
    <text x="{z['nav_bar']['x']}" y="{z['nav_bar']['y'] + 20}" font-family="{ff}" font-size="14" fill="#64748B">SECTION 02 | QUANTITATIVE EVIDENCE</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="{z['status_badge']['x']},{z['status_badge']['y']},{z['status_badge']['w']},{z['status_badge']['h']}">
    <line x1="{z['status_badge']['x']}" y1="{z['status_badge']['y'] + 28}" x2="{z['status_badge']['x'] + z['status_badge']['w']}" y2="{z['status_badge']['y'] + 28}" stroke="#CBD5E1" stroke-width="1" />
    <text x="{z['status_badge']['x'] + 16}" y="{z['status_badge']['y'] + 21}" font-family="{ff}" font-size="14" fill="#475569">Illustrative</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="{z['title_band']['x']},{z['title_band']['y']},{z['title_band']['w']},{z['title_band']['h']}">
    <text x="{z['title_band']['x']}" y="{z['title_band']['y'] + 38}" font-family="{ff}" font-size="30" font-weight="bold" fill="#1A202C">Neutral Anchor B: Zero-Baseline Chart With Direct Callout</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="{z['subtitle_scope']['x']},{z['subtitle_scope']['y']},{z['subtitle_scope']['w']},{z['subtitle_scope']['h']}">
    <text x="{z['subtitle_scope']['x']}" y="{z['subtitle_scope']['y'] + 22}" font-family="{ff}" font-size="16" fill="#4A5568">Metric: Synthetic Index (0-100) | Sample n=100 | Period: Q1-Q4</text>
    <line x1="{z['subtitle_scope']['x']}" y1="{z['subtitle_scope']['y'] + 38}" x2="{z['subtitle_scope']['x'] + z['subtitle_scope']['w']}" y2="{z['subtitle_scope']['y'] + 38}" stroke="#E2E8F0" stroke-width="1" />
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="{z['canvas_body']['x']},{z['canvas_body']['y']},{z['canvas_body']['w']},{z['canvas_body']['h']}">
    <line x1="160" y1="840" x2="1140" y2="840" stroke="#475569" stroke-width="2" />
    <rect x="240" y="540" width="120" height="300" fill="#94A3B8" />
    <text x="275" y="520" font-family="{ff}" font-size="18" fill="#1A202C">45</text>
    <rect x="460" y="440" width="120" height="400" fill="#94A3B8" />
    <text x="495" y="420" font-family="{ff}" font-size="18" fill="#1A202C">60</text>
    <rect x="680" y="340" width="120" height="500" fill="#1B4B8A" />
    <text x="715" y="320" font-family="{ff}" font-size="18" font-weight="bold" fill="#1B4B8A">75</text>
    <rect x="900" y="280" width="120" height="560" fill="#1E6F50" />
    <text x="930" y="260" font-family="{ff}" font-size="18" font-weight="bold" fill="#1E6F50">+84</text>
    <line x1="1240" y1="224" x2="1240" y2="920" stroke="#CBD5E1" stroke-width="1" />
    <line x1="1280" y1="224" x2="1840" y2="224" stroke="#1B4B8A" stroke-width="3" />
    <text x="1280" y="276" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">Key Insight Callout</text>
    <text x="1280" y="330" font-family="{ff}" font-size="18" fill="#1A202C">Direct callout highlights Q4 (+84).</text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="{z['footer_source']['x']},{z['footer_source']['y']},{z['footer_source']['w']},{z['footer_source']['h']}">
    <line x1="{z['footer_source']['x']}" y1="{z['footer_source']['y'] - 6}" x2="{z['footer_source']['x'] + z['footer_source']['w']}" y2="{z['footer_source']['y'] - 6}" stroke="#E2E8F0" stroke-width="1" />
    <text x="{z['footer_source']['x']}" y="{z['footer_source']['y'] + 22}" font-family="{ff}" font-size="13" fill="#64748B">1. Zero-baseline preserved. Source: Synthetic Benchmark Dataset</text>
  </g>
</svg>
"""


def _anchors_design_spec_md(alias: str) -> str:
    return f"""---
native_structure_mode: structured
canvas_viewbox: "0 0 1920 1080"
template_alias: "{alias}"
---

# Design Specification: {alias} Certified Anchors

## I. Page Roster

| Page | Slide File | Role |
| --- | --- | --- |
| 1 | `anchor_a.svg` | Neutral Three-Pillar Content Anchor |
| 2 | `anchor_b.svg` | Neutral Quantitative Insight Anchor |
"""


def _norm_hex_color(raw: Any, fallback: str) -> str:
    if isinstance(raw, str):
        val = raw.strip()
        if re.fullmatch(r"#[0-9A-Fa-f]{6}", val):
            return val.upper()
    return fallback


def _parse_hex_rgb(hex_color: str) -> tuple[int, int, int]:
    h = hex_color.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _is_chromatic_rgb(rgb: tuple[int, int, int]) -> bool:
    return (max(rgb) - min(rgb)) > 30


def _is_bg_neutral_rgb(rgb: tuple[int, int, int]) -> bool:
    return min(rgb) >= 235 and (max(rgb) - min(rgb)) <= 20


def _extract_solid_fill_rgb(fill_obj: Any) -> tuple[int, int, int] | None:
    try:
        if getattr(fill_obj, "type", None) != MSO_FILL.SOLID:
            return None
        fc = fill_obj.fore_color
        if fc.type == MSO_COLOR_TYPE.RGB and fc.rgb is not None:
            return (int(fc.rgb[0]), int(fc.rgb[1]), int(fc.rgb[2]))
        if fc.type == MSO_COLOR_TYPE.SCHEME:
            tc = fc.theme_color
            if tc in {
                MSO_THEME_COLOR.ACCENT_1,
                MSO_THEME_COLOR.ACCENT_2,
                MSO_THEME_COLOR.ACCENT_3,
                MSO_THEME_COLOR.ACCENT_4,
                MSO_THEME_COLOR.ACCENT_5,
                MSO_THEME_COLOR.ACCENT_6,
            }:
                return (27, 75, 138)
            if tc in {MSO_THEME_COLOR.BACKGROUND_1, MSO_THEME_COLOR.LIGHT_1}:
                return (255, 255, 255)
            if tc in {
                MSO_THEME_COLOR.BACKGROUND_2,
                MSO_THEME_COLOR.LIGHT_2,
                MSO_THEME_COLOR.DARK_1,
                MSO_THEME_COLOR.DARK_2,
                MSO_THEME_COLOR.TEXT_1,
                MSO_THEME_COLOR.TEXT_2,
            }:
                return (128, 128, 128)
    except Exception:
        return None
    return None


def _estimate_native_budget_ratio(prs: Presentation | None, bg_hex: str) -> dict[str, int]:
    """Estimate 75-20-5 budget_ratio from actual source PPTX background and shape fills."""
    if _is_chromatic_rgb(_parse_hex_rgb(bg_hex)):
        return {"bg_neutral": 0, "neutral": 0, "accent": 100}

    if prs is None or not getattr(prs, "slide_width", 0) or not getattr(prs, "slide_height", 0):
        return {"bg_neutral": 75, "neutral": 20, "accent": 5}

    slide_area = float(prs.slide_width * prs.slide_height)
    slides = list(prs.slides)
    containers: list[Any] = slides if slides else (list(prs.slide_masters[:1]) if prs.slide_masters else [])
    if not containers:
        return {"bg_neutral": 75, "neutral": 20, "accent": 5}

    accent_fracs: list[float] = []
    neutral_fracs: list[float] = []
    for container in containers:
        accent_area = 0.0
        neutral_area = 0.0
        bg_rgb = _extract_solid_fill_rgb(getattr(getattr(container, "background", None), "fill", None))
        if bg_rgb is None and hasattr(container, "slide_layout"):
            bg_rgb = _extract_solid_fill_rgb(getattr(getattr(container.slide_layout, "background", None), "fill", None))
            if bg_rgb is None and hasattr(container.slide_layout, "slide_master"):
                bg_rgb = _extract_solid_fill_rgb(
                    getattr(getattr(container.slide_layout.slide_master, "background", None), "fill", None)
                )
        if bg_rgb is not None:
            if _is_chromatic_rgb(bg_rgb):
                accent_area = slide_area
            elif not _is_bg_neutral_rgb(bg_rgb):
                neutral_area = slide_area

        shape_sources = list(container.shapes)
        if hasattr(container, "slide_layout") and hasattr(container.slide_layout, "slide_master"):
            shape_sources.extend(container.slide_layout.slide_master.shapes)

        for sh in shape_sources:
            if getattr(sh, "is_placeholder", False):
                continue
            w = float(getattr(sh, "width", 0) or 0)
            h = float(getattr(sh, "height", 0) or 0)
            area = max(0.0, w * h)
            if area <= 0.0:
                continue
            rgb = _extract_solid_fill_rgb(getattr(sh, "fill", None))
            if rgb is None:
                continue
            if _is_chromatic_rgb(rgb):
                accent_area += area
            elif not _is_bg_neutral_rgb(rgb):
                neutral_area += area

        a_frac = min(1.0, accent_area / slide_area)
        n_frac = min(1.0 - a_frac, neutral_area / slide_area)
        accent_fracs.append(a_frac)
        neutral_fracs.append(n_frac)

    avg_accent = sum(accent_fracs) / len(accent_fracs)
    avg_neutral = sum(neutral_fracs) / len(neutral_fracs)
    if avg_accent == 0.0 and avg_neutral == 0.0:
        return {"bg_neutral": 75, "neutral": 20, "accent": 5}

    accent_pct = min(100, max(0, int(round(avg_accent * 100))))
    neutral_pct = min(100 - accent_pct, max(0, int(round(avg_neutral * 100))))
    bg_neutral_pct = 100 - accent_pct - neutral_pct
    return {"bg_neutral": bg_neutral_pct, "neutral": neutral_pct, "accent": accent_pct}


def _build_native_theme(
    alias: str,
    manifest: dict[str, Any],
    prs: Presentation | None = None,
) -> dict[str, Any]:
    """Project source PPTX theme colors and fill budget into native_theme.json."""
    raw_colors = ((manifest.get("theme") or {}).get("colors")) or {}
    bg = _norm_hex_color(raw_colors.get("lt1"), "#FFFFFF")
    surface = _norm_hex_color(raw_colors.get("lt2"), "#F4F6F9")
    text_primary = _norm_hex_color(raw_colors.get("dk1"), "#1A202C")
    text_muted = _norm_hex_color(raw_colors.get("dk2"), "#4A5568")
    accent = _norm_hex_color(raw_colors.get("accent1"), "#1B4B8A")

    series: list[str] = []
    for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
        c = _norm_hex_color(raw_colors.get(k), "")
        if c and c not in series:
            series.append(c)
    for fallback_c in ("#1B4B8A", "#64748B", "#0F766E", "#CBD5E1"):
        if len(series) >= 2:
            break
        if fallback_c not in series:
            series.append(fallback_c)
    series = series[:6]

    return {
        "theme_id": "template-native",
        "display_name": f"{alias} Native Theme",
        "color_slots": {
            "bg": bg,
            "surface": surface,
            "text_primary": text_primary,
            "text_muted": text_muted,
            "accent": accent,
            "ibcs_pos": "#1E6F50",
            "ibcs_neg": "#B83227",
            "ibcs_neutral": "#718096",
            "series": series,
        },
        "budget_ratio": _estimate_native_budget_ratio(prs, bg),
        "dual_encoding": {
            "ibcs_pos_symbol": "+",
            "ibcs_neg_symbol": "-",
            "use_pattern_for_forecast": True,
            "series_patterns_or_markers": True,
        },
        "brand_compliance": {
            "color_status": "approx",
            "source_reference": None,
            "logo_policy": "none",
            "rights_note": "Extracted from source PPTX theme colors",
        },
    }


def _synthesize_workspace_design_spec_md(
    alias: str,
    catalog: list[dict[str, Any]],
    typography: dict[str, Any],
    native_theme: dict[str, Any],
) -> str:
    slots = native_theme["color_slots"]
    rows = "\n".join(
        f"| {item['layout_id']} | {item['name']} | {item['mapped_pattern']} | {item['tier']} |"
        for item in catalog[:32]
    )
    if not rows:
        rows = "| m0_l0 | Default Layout | P02_exec_summary | core |"
    return f"""---
native_structure_mode: structured
canvas_viewbox: "0 0 1920 1080"
template_alias: "{alias}"
---

# Design Specification: {alias}

## I. Visual & Typography Baseline
- **Canvas**: 1920x1080 (16:9)
- **Font Stack**: `{typography['svg_font_family']}` (Latin: `{typography['latin']}`, Win EA: `{typography['ea_win']}`, Mac EA: `{typography['ea_mac']}`)
- **Native Colors**: bg `{slots['bg']}`, surface `{slots['surface']}`, text `{slots['text_primary']}`, muted `{slots['text_muted']}`, accent `{slots['accent']}`

## II. Native Layout Catalog

| Layout ID | Name | Mapped Pattern | Tier |
| --- | --- | --- | --- |
{rows}
"""


def _synthesize_workspace_spec_lock_md(
    alias: str,
    catalog: list[dict[str, Any]],
    typography: dict[str, Any],
    native_theme: dict[str, Any],
    manifest: dict[str, Any],
) -> str:
    slots = native_theme["color_slots"]
    ff = typography["svg_font_family"]
    masters_raw = manifest.get("masters") or []
    master_lines = []
    seen_masters: set[str] = set()
    for idx, m in enumerate(masters_raw):
        m_key = f"master-{idx}"
        m_name = str(m.get("displayName") or m.get("name") or f"Master {idx}").strip()
        if m_key not in seen_masters:
            seen_masters.add(m_key)
            master_lines.append(f"- {m_key}: {m_name}")
    if not master_lines:
        for item in catalog:
            m_key = f"master-{item['master_index']}"
            if m_key not in seen_masters:
                seen_masters.add(m_key)
                master_lines.append(f"- {m_key}: Master {item['master_index']}")
    if not master_lines:
        master_lines.append("- master-0: Default Master")

    layout_lines = [
        f"- {item['layout_id']}: master-{item['master_index']} | {item['name']} | {item['mapped_pattern']}"
        for item in catalog
    ]
    if not layout_lines:
        layout_lines.append("- m0_l0: master-0 | Default Layout | P02_exec_summary")

    first_layout_id = catalog[0]["layout_id"] if catalog else "m0_l0"
    return f"""<!-- ppt-master-schema: spec-lock/v1 -->
# Execution Lock

## communication
- primary_language: zh-CN
- audience: Executive Stakeholders
- objective: Present structured evidence while preserving native template masters.
- core_message: {alias} structured native template deck

## canvas
- format: 16:9
- viewBox: 0 0 1920 1080

## mode
- mode: custom
- mode_behavior: Consulting structured communication

## visual_style
- visual_style: swiss-minimal

## typography
- font_family: {ff}
- title_family: {ff}
- body_family: {ff}
- title: 40
- subtitle: 21
- body: 19
- footnote: 14

## colors
- bg: {slots['bg']}
- secondary_bg: {slots['surface']}
- text: {slots['text_primary']}
- text_secondary: {slots['text_muted']}
- primary: {slots['accent']}
- accent: {slots['accent']}

## icons
- library: none
- inventory: none

## page_rhythm
- P01: anchor

## pptx_structure
- mode: structured
- template_reuse_scope: layout
- template_adherence: strict

## pptx_masters
{chr(10).join(master_lines)}

## pptx_layouts
{chr(10).join(layout_lines)}

## page_pptx_layouts
- P01: {first_layout_id}

## page_layouts
- P01: {first_layout_id}

## forbidden
- `mask`, `<style>`, `class`, external CSS, `<foreignObject>`, `textPath`, `@font-face`, `<animate*>`, `<set>`, `<script>` / event attributes, `<iframe>`
- HTML named entities in text; write typography as raw Unicode and escape XML reserved characters
"""


def distill_template(
    source_pptx: str | Path,
    alias: str,
    force: bool = False,
    allowed_roots: list[Path] | None = None,
) -> dict[str, Any]:
    """Run the 6-step offline template distillation pipeline."""
    if not alias or not isinstance(alias, str) or not _ALIAS_RE.match(alias):
        raise EngineError("INVALID_PATH", f"Invalid template alias: {alias!r}")

    roots = allowed_roots or [project_root(), Path.cwd()]
    src_path = resolve_contained_path(source_pptx, roots)

    # Preflight checks before staging
    validate_pptx_archive(src_path)
    verify_vendor_integrity()

    t_root = _templates_dir()
    target_dir = resolve_contained_path(t_root / alias, [t_root])
    if target_dir.exists() and not force:
        raise EngineError(
            "TEMPLATE_EXISTS",
            f"Template alias '{alias}' already exists. Pass --force to replace.",
        )

    run_suffix = f"{alias}.{os.getpid()}.{uuid.uuid4().hex[:6]}"
    staging_dir = t_root / ".staging" / run_suffix
    backup_dir = t_root / ".backup" / run_suffix
    if staging_dir.exists():
        shutil.rmtree(staging_dir)
    staging_dir.mkdir(parents=True, exist_ok=True)

    try:
        try:
            prs = Presentation(str(src_path))
        except Exception as exc:
            raise EngineError("DISTILL_FAILED", f"Cannot open PPTX via python-pptx: {exc}") from exc

        sw = int(getattr(prs, "slide_width", 0) or 0)
        sh = int(getattr(prs, "slide_height", 0) or 0)
        if sw <= 0 or sh <= 0 or abs((sw / sh) - (16.0 / 9.0)) > 0.03:
            raise EngineError(
                "UNSUPPORTED_ASPECT_RATIO",
                f"Only 16:9 templates are supported by distillation (got {sw}x{sh} EMU).",
            )

        # Step 1: Invoke ppt-master pptx_template_import.py (full native workspace extraction)
        import_dir = staging_dir / "_import_work"
        imp_proc = run_ppt_master_script(
            "pptx_template_import.py",
            [str(src_path), "-o", str(import_dir)],
            cwd=staging_dir,
            check_attribution=False,
        )
        if imp_proc.returncode != 0:
            raise EngineError(
                "DISTILL_FAILED",
                "ppt-master pptx_template_import.py failed.",
                {"stderr": imp_proc.stderr.strip()[-400:]},
            )

        # Preserve native template workspace artifacts from import_dir
        for sub_name in ("analysis", "svg", "authoring-svg", "images", "icons", "templates"):
            src_sub = import_dir / sub_name
            if src_sub.is_dir():
                dst_sub = staging_dir / sub_name
                if dst_sub.exists():
                    shutil.rmtree(dst_sub)
                shutil.copytree(src_sub, dst_sub)

        if not (staging_dir / "templates").exists() and (staging_dir / "svg").is_dir():
            tpl_dir = staging_dir / "templates"
            tpl_dir.mkdir(parents=True, exist_ok=True)
            for svg_file in sorted((staging_dir / "svg").glob("*.svg")):
                shutil.copy2(svg_file, tpl_dir / svg_file.name)

        manifest_file = staging_dir / "analysis" / "manifest.json"
        manifest: dict[str, Any] = {}
        if manifest_file.is_file():
            try:
                manifest = json.loads(manifest_file.read_text(encoding="utf-8"))
            except json.JSONDecodeError:
                manifest = {}

        observed_fonts = _extract_observed_fonts(prs)
        typography = _build_safe_font_stack(observed_fonts)

        # Clean template without sample slides
        clean_pptx = staging_dir / "clean_template.pptx"
        _strip_sample_slides(prs, clean_pptx)

        # Step 2: 6-zone lock + canonical tokens_hash (no local absolute paths / timestamps)
        tokens_immutable = {
            "schema_version": "1.0",
            "alias": alias,
            "canvas": {"width_px": 1920, "height_px": 1080, "aspect_ratio": "16:9"},
            "grid": {"columns": 12, "step_px": 8},
            "zones_6": DEFAULT_ZONES_6,
            "typography": {
                "latin": typography["latin"],
                "ea_win": typography["ea_win"],
                "ea_mac": typography["ea_mac"],
                "svg_font_family": typography["svg_font_family"],
                "text_margin_buffer_ratio": typography["text_margin_buffer_ratio"],
            },
            "color_slot_schema": [
                "bg", "surface", "text_primary", "text_muted",
                "accent", "ibcs_pos", "ibcs_neg", "ibcs_neutral", "series",
            ],
            "anchors_policy_version": "1.0",
        }
        tokens_hash = canonical_sha256(tokens_immutable)
        tokens_base_doc = {
            **tokens_immutable,
            "tokens_schema_version": "2.0",
            "default_theme": "template-native",
            "observed_source_fonts": typography["observed_source_fonts"],
            "tokens_hash": tokens_hash,
        }

        # Step 3: Layout catalog deduplication & mapping to 16 core patterns
        src_prs_for_catalog = Presentation(str(src_path))
        catalog, total_raw = _catalog_layouts(src_prs_for_catalog)
        atomic_write_yaml(
            staging_dir / "layout_catalog.yaml",
            {
                "alias": alias,
                "raw_layout_count": total_raw,
                "unique_layout_count": len(catalog),
                "layouts": catalog,
            },
        )

        # Step 3b: Native theme extraction + workspace design_spec.md & spec_lock.md
        native_theme = _build_native_theme(alias, manifest, prs=src_prs_for_catalog)
        native_theme_path = staging_dir / "native_theme.json"
        atomic_write_json(native_theme_path, native_theme)

        imp_design_spec = import_dir / "design_spec.md"
        design_spec_text = (
            imp_design_spec.read_text(encoding="utf-8")
            if imp_design_spec.is_file()
            else _synthesize_workspace_design_spec_md(alias, catalog, typography, native_theme)
        )
        design_spec_path = staging_dir / "design_spec.md"
        atomic_write_text(design_spec_path, design_spec_text)

        imp_spec_lock = import_dir / "spec_lock.md"
        spec_lock_text = (
            imp_spec_lock.read_text(encoding="utf-8")
            if imp_spec_lock.is_file()
            else _synthesize_workspace_spec_lock_md(alias, catalog, typography, native_theme, manifest)
        )
        spec_lock_path = staging_dir / "spec_lock.md"
        atomic_write_text(spec_lock_path, spec_lock_text)

        # Step 4: Concise style_card.md
        style_card = (
            f"# Style Card: {alias}\n\n"
            f"- **tokens_hash**: `{tokens_hash}`\n"
            f"- **Canvas**: 1920x1080 (16:9), 12-col grid, 8px step\n"
            f"- **Font Family**: `{typography['svg_font_family']}` (12% text box width margin)\n"
            f"- **6 Fixed Zones**: `nav_bar`, `status_badge`, `title_band`, `subtitle_scope`, `canvas_body`, `footer_source`\n"
            f"- **Default Theme**: `template-native` (swappable via `--theme`)\n"
        )
        atomic_write_text(staging_dir / "style_card.md", style_card)

        # Step 5: Certified orthogonal neutral anchors A/B + design_spec.md + policy.yaml
        anchors_dir = staging_dir / "anchors"
        anchors_dir.mkdir(parents=True, exist_ok=True)
        atomic_write_text(anchors_dir / "anchor_a.svg", _render_anchor_a_svg(tokens_base_doc))
        atomic_write_text(anchors_dir / "anchor_b.svg", _render_anchor_b_svg(tokens_base_doc))
        atomic_write_text(anchors_dir / "design_spec.md", _anchors_design_spec_md(alias))
        atomic_write_yaml(
            anchors_dir / "policy.yaml",
            {
                "version": "1.0",
                "anchor_a": "anchor_a.svg",
                "anchor_b": "anchor_b.svg",
                "inherit_whitelist": [
                    "zones_6_coordinates",
                    "font_hierarchy",
                    "whitespace_balance",
                ],
                "inherit_blacklist": [
                    "sample_text",
                    "sample_entities_and_numbers",
                    "absolute_body_coordinates",
                    "fixed_card_count",
                    "fixed_chart_type",
                ],
            },
        )

        # Clean import_work from staging before template-mode check
        shutil.rmtree(import_dir, ignore_errors=True)

        # Step 6: Validate anchors via ppt-master svg_quality_checker.py --template-mode + pre-lint
        qc_proc = run_ppt_master_script(
            "svg_quality_checker.py",
            [str(anchors_dir), "--template-mode", "--json"],
            cwd=staging_dir,
            check_attribution=False,
        )
        if qc_proc.returncode != 0:
            raise EngineError(
                "DISTILL_FAILED",
                "ppt-master svg_quality_checker --template-mode failed on distilled anchors.",
                {"stdout": qc_proc.stdout.strip()[-400:], "stderr": qc_proc.stderr.strip()[-400:]},
            )
        from .qa_lint import lint_pre_svgs

        anchor_lint = lint_pre_svgs(
            [anchors_dir / "anchor_a.svg", anchors_dir / "anchor_b.svg"],
            {"zones_6": tokens_base_doc["zones_6"], "typography": tokens_base_doc["typography"]},
            run_vendor_checker=False,
        )
        if not anchor_lint["ok"]:
            raise EngineError(
                "DISTILL_FAILED",
                "Distilled anchors failed pre-lint checks.",
                {"findings": anchor_lint["findings"]},
            )

        def _sha256_file(p: Path) -> str:
            return hashlib.sha256(p.read_bytes()).hexdigest()

        asset_hashes = {
            "clean_template_sha256": _sha256_file(clean_pptx),
            "layout_catalog_sha256": _sha256_file(staging_dir / "layout_catalog.yaml"),
            "anchor_a_sha256": _sha256_file(anchors_dir / "anchor_a.svg"),
            "anchor_b_sha256": _sha256_file(anchors_dir / "anchor_b.svg"),
            "design_spec_sha256": _sha256_file(design_spec_path),
            "spec_lock_sha256": _sha256_file(spec_lock_path),
            "native_theme_sha256": _sha256_file(native_theme_path),
        }
        tokens_doc = {
            **tokens_base_doc,
            "asset_hashes": asset_hashes,
        }
        atomic_write_json(staging_dir / "tokens.json", tokens_doc)

        # Transactional swap + registry update with rollback on failure
        had_existing = target_dir.exists()
        if had_existing:
            if backup_dir.exists():
                shutil.rmtree(backup_dir)
            backup_dir.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(target_dir), str(backup_dir))

        try:
            shutil.move(str(staging_dir), str(target_dir))
            reg = load_registry()
            reg.setdefault("templates", {})[alias] = {
                "alias": alias,
                "tokens_hash": tokens_hash,
                "default_theme": "template-native",
                "unique_layout_count": len(catalog),
                "anchor_a_svg": f"templates/{alias}/anchors/anchor_a.svg",
                "anchor_b_svg": f"templates/{alias}/anchors/anchor_b.svg",
                "asset_hashes": asset_hashes,
            }
            atomic_write_yaml(registry_path(), reg)
        except Exception as exc:
            if target_dir.exists():
                shutil.rmtree(target_dir, ignore_errors=True)
            if had_existing and backup_dir.exists():
                shutil.move(str(backup_dir), str(target_dir))
            raise EngineError("DISTILL_FAILED", f"Failed committing template '{alias}': {exc}") from exc

        if backup_dir.exists():
            shutil.rmtree(backup_dir, ignore_errors=True)

        return {
            "ok": True,
            "alias": alias,
            "tokens_hash": tokens_hash,
            "raw_layout_count": total_raw,
            "unique_layout_count": len(catalog),
            "template_dir": str(target_dir),
        }
    finally:
        if staging_dir.exists():
            shutil.rmtree(staging_dir, ignore_errors=True)
