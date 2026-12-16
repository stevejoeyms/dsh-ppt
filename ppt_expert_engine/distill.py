"""6-step offline template distillation pipeline wrapping ppt-master."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
from pathlib import Path
from typing import Any

import yaml
from pptx import Presentation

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
     data-pptx-layout="layout_body_cards" data-pptx-layout-name="Body Cards Anchor A">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="{z['nav_bar']['x']},{z['nav_bar']['y']},{z['nav_bar']['w']},{z['nav_bar']['h']}">
    <text x="{z['nav_bar']['x']}" y="{z['nav_bar']['y'] + 20}" font-family="{ff}" font-size="14" fill="#64748B">SECTION 01 | CORE CAPABILITY</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="{z['status_badge']['x']},{z['status_badge']['y']},{z['status_badge']['w']},{z['status_badge']['h']}">
    <rect x="{z['status_badge']['x']}" y="{z['status_badge']['y']}" width="{z['status_badge']['w']}" height="{z['status_badge']['h']}"
          rx="4" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="{z['status_badge']['x'] + 16}" y="{z['status_badge']['y'] + 21}" font-family="{ff}" font-size="14" fill="#475569">Illustrative</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="{z['title_band']['x']},{z['title_band']['y']},{z['title_band']['w']},{z['title_band']['h']}">
    <text x="{z['title_band']['x']}" y="{z['title_band']['y'] + 38}" font-family="{ff}" font-size="30" font-weight="bold" fill="#1A202C">Neutral Anchor A: Structured Three-Pillar Summary</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="{z['subtitle_scope']['x']},{z['subtitle_scope']['y']},{z['subtitle_scope']['w']},{z['subtitle_scope']['h']}">
    <text x="{z['subtitle_scope']['x']}" y="{z['subtitle_scope']['y'] + 22}" font-family="{ff}" font-size="16" fill="#4A5568">Scope: Neutral benchmark sample | Unit: Index | Period: FY26</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="{z['canvas_body']['x']},{z['canvas_body']['y']},{z['canvas_body']['w']},{z['canvas_body']['h']}">
    <rect x="80" y="216" width="560" height="720" rx="8" fill="#F4F6F9" stroke="#E2E8F0" stroke-width="1" />
    <text x="112" y="268" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">01. Dimension Alpha</text>
    <text x="112" y="316" font-family="{ff}" font-size="18" fill="#1A202C">Primary evidence with neutral text.</text>
    <rect x="680" y="216" width="560" height="720" rx="8" fill="#F4F6F9" stroke="#E2E8F0" stroke-width="1" />
    <text x="712" y="268" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">02. Dimension Beta</text>
    <text x="712" y="316" font-family="{ff}" font-size="18" fill="#1A202C">Balanced comparison with clean spacing.</text>
    <rect x="1280" y="216" width="560" height="720" rx="8" fill="#F4F6F9" stroke="#E2E8F0" stroke-width="1" />
    <text x="1312" y="268" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">03. Dimension Gamma</text>
    <text x="1312" y="316" font-family="{ff}" font-size="18" fill="#1A202C">Third pillar keeps 15-25% whitespace.</text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="{z['footer_source']['x']},{z['footer_source']['y']},{z['footer_source']['w']},{z['footer_source']['h']}">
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
    <rect x="{z['status_badge']['x']}" y="{z['status_badge']['y']}" width="{z['status_badge']['w']}" height="{z['status_badge']['h']}"
          rx="4" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="{z['status_badge']['x'] + 16}" y="{z['status_badge']['y'] + 21}" font-family="{ff}" font-size="14" fill="#475569">Illustrative</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="{z['title_band']['x']},{z['title_band']['y']},{z['title_band']['w']},{z['title_band']['h']}">
    <text x="{z['title_band']['x']}" y="{z['title_band']['y'] + 38}" font-family="{ff}" font-size="30" font-weight="bold" fill="#1A202C">Neutral Anchor B: Zero-Baseline Chart With Direct Callout</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="{z['subtitle_scope']['x']},{z['subtitle_scope']['y']},{z['subtitle_scope']['w']},{z['subtitle_scope']['h']}">
    <text x="{z['subtitle_scope']['x']}" y="{z['subtitle_scope']['y'] + 22}" font-family="{ff}" font-size="16" fill="#4A5568">Metric: Synthetic Index (0-100) | Sample n=100 | Period: Q1-Q4</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="{z['canvas_body']['x']},{z['canvas_body']['y']},{z['canvas_body']['w']},{z['canvas_body']['h']}">
    <rect x="80" y="216" width="1140" height="720" rx="8" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="1" />
    <line x1="160" y1="840" x2="1140" y2="840" stroke="#475569" stroke-width="2" />
    <rect x="240" y="540" width="120" height="300" fill="#94A3B8" />
    <text x="275" y="520" font-family="{ff}" font-size="18" fill="#1A202C">45</text>
    <rect x="460" y="440" width="120" height="400" fill="#94A3B8" />
    <text x="495" y="420" font-family="{ff}" font-size="18" fill="#1A202C">60</text>
    <rect x="680" y="340" width="120" height="500" fill="#1B4B8A" />
    <text x="715" y="320" font-family="{ff}" font-size="18" font-weight="bold" fill="#1B4B8A">75</text>
    <rect x="900" y="280" width="120" height="560" fill="#1E6F50" />
    <text x="930" y="260" font-family="{ff}" font-size="18" font-weight="bold" fill="#1E6F50">+84</text>
    <rect x="1260" y="216" width="580" height="720" rx="8" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="1296" y="276" font-family="{ff}" font-size="22" font-weight="bold" fill="#1B4B8A">Key Insight Callout</text>
    <text x="1296" y="330" font-family="{ff}" font-size="18" fill="#1A202C">Direct callout highlights Q4 (+84).</text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="{z['footer_source']['x']},{z['footer_source']['y']},{z['footer_source']['w']},{z['footer_source']['h']}">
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

    staging_dir = t_root / ".staging" / f"{alias}.{os.getpid()}"
    backup_dir = t_root / ".backup" / f"{alias}.{os.getpid()}"
    if staging_dir.exists():
        shutil.rmtree(staging_dir)
    staging_dir.mkdir(parents=True, exist_ok=True)

    try:
        # Step 1: Invoke ppt-master pptx_template_import.py (--manifest-only) for inspection
        import_dir = staging_dir / "_import_work"
        imp_proc = run_ppt_master_script(
            "pptx_template_import.py",
            [str(src_path), "-o", str(import_dir), "--manifest-only"],
            cwd=staging_dir,
            check_attribution=False,
        )
        if imp_proc.returncode != 0:
            raise EngineError(
                "DISTILL_FAILED",
                "ppt-master pptx_template_import.py failed.",
                {"stderr": imp_proc.stderr.strip()[-400:]},
            )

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
        tokens_doc = {
            **tokens_immutable,
            "default_theme": "corp-navy",
            "observed_source_fonts": typography["observed_source_fonts"],
            "tokens_hash": tokens_hash,
        }
        atomic_write_json(staging_dir / "tokens.json", tokens_doc)

        # Step 3: Layout catalog deduplication & mapping to 16 core patterns
        catalog, total_raw = _catalog_layouts(Presentation(str(src_path)))
        atomic_write_yaml(
            staging_dir / "layout_catalog.yaml",
            {
                "alias": alias,
                "raw_layout_count": total_raw,
                "unique_layout_count": len(catalog),
                "layouts": catalog,
            },
        )

        # Step 4: Concise style_card.md
        style_card = (
            f"# Style Card: {alias}\n\n"
            f"- **tokens_hash**: `{tokens_hash}`\n"
            f"- **Canvas**: 1920x1080 (16:9), 12-col grid, 8px step\n"
            f"- **Font Family**: `{typography['svg_font_family']}` (12% text box width margin)\n"
            f"- **6 Fixed Zones**: `nav_bar`, `status_badge`, `title_band`, `subtitle_scope`, `canvas_body`, `footer_source`\n"
            f"- **Default Theme**: `corp-navy` (swappable via `--theme`)\n"
        )
        atomic_write_text(staging_dir / "style_card.md", style_card)

        # Step 5: Certified orthogonal neutral anchors A/B + design_spec.md + policy.yaml
        anchors_dir = staging_dir / "anchors"
        anchors_dir.mkdir(parents=True, exist_ok=True)
        atomic_write_text(anchors_dir / "anchor_a.svg", _render_anchor_a_svg(tokens_doc))
        atomic_write_text(anchors_dir / "anchor_b.svg", _render_anchor_b_svg(tokens_doc))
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
                    "card_border_and_padding_rhythm",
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
            {"zones_6": tokens_doc["zones_6"], "typography": tokens_doc["typography"]},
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
        }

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
                "default_theme": "corp-navy",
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
