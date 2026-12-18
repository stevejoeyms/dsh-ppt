"""Adversarial & E2E QA tests covering items 1-7 of ppt-expert-dsh-plugin-and-qa/tasks.md."""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import signal
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator
from unittest import mock

from PIL import Image, ImageDraw
from pptx import Presentation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = PROJECT_ROOT / "scripts"
for p in (PROJECT_ROOT, SCRIPTS_DIR):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))

import archive_check  # noqa: E402
from run_gate import REQUIRED_GATE_STEPS, SCENARIO_EVIDENCE_MAP, compute_tree_digest  # noqa: E402
from ppt_expert_engine.compiler import (  # noqa: E402
    build_pptx,
    parse_roundtrip_receipt,
    verify_compiled_native_objects,
)
from ppt_expert_engine.contracts import freeze_contract  # noqa: E402
from ppt_expert_engine.delivery import evaluate_delivery_gate  # noqa: E402
from ppt_expert_engine.distill import distill_template  # noqa: E402
from ppt_expert_engine.template_registry import confirm_template  # noqa: E402
from ppt_expert_engine.errors import EngineError  # noqa: E402
from ppt_expert_engine.patcher import apply_review_patch, rollback_review_patch, unpack_roundtrip  # noqa: E402
from ppt_expert_engine.qa_lint import lint_post_pptx, lint_pre_svgs, run_qa_gate  # noqa: E402
from ppt_expert_engine.render_preview import (  # noqa: E402
    LibreOfficeRenderer,
    RendererBackend,
    _RENDERER_REGISTRY,
    build_contact_sheet,
    check_dimensions_and_aspect,
    check_page_count,
    diff_render_pages,
    register_renderer,
    render_pptx_preview,
)
from ppt_expert_engine.review import load_review_history  # noqa: E402
from ppt_expert_engine.security import resolve_contained_path, validate_pptx_archive  # noqa: E402
from ppt_expert_engine.vendor import run_ppt_master_script  # noqa: E402
from ppt_expert_engine.workflow import (  # noqa: E402
    compile_slide,
    confirm_plan,
    get_run_state,
    get_slide_brief,
    init_run,
    load_run_state,
    require_confirmed_plan,
    run_dir_for,
    save_plan,
    save_review_report,
    slide_svg_sort_key,
    validate_storyline_plan,
)


def _sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _valid_shape_svg(
    title: str = "Executive Summary: Growth Overview",
    subtitle: str = "Scope: FY26 Benchmark | Unit: Index | Source: Internal Model",
    body_heading: str = "01. Key Finding",
    body_text: str = "Structured shape layout with compliant contrast.",
    section: str = "SECTION 01 | OVERVIEW",
) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28">
    <text x="80" y="48" font-size="14" fill="#4A5568">{section}</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="1620,28,220,30">
    <rect x="1620" y="28" width="220" height="30" rx="4" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="1636" y="49" font-size="14" fill="#4A5568">Verified</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76">
    <text x="80" y="102" font-size="30" font-weight="bold" fill="#1A202C">{title}</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34">
    <text x="80" y="168" font-size="16" fill="#4A5568">{subtitle}</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <rect x="80" y="216" width="840" height="720" rx="8" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="112" y="268" font-size="22" font-weight="bold" fill="#1B4B8A">{body_heading}</text>
    <text x="112" y="316" font-size="18" fill="#1A202C">{body_text}</text>
    <rect x="960" y="216" width="880" height="720" rx="8" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="992" y="268" font-size="22" font-weight="bold" fill="#1B4B8A">02. Strategic Action</text>
    <text x="992" y="316" font-size="18" fill="#1A202C">Balanced whitespace and clean typography.</text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38">
    <text x="80" y="1040" font-size="13" fill="#4A5568">Source: Corporate Analytics Dataset FY26</text>
  </g>
</svg>
"""


def _valid_native_chart_svg(title: str = "Quarterly Revenue Index") -> str:
    chart_meta = json.dumps(
        {
            "name": "quarterly_revenue",
            "x": 80,
            "y": 216,
            "width": 1140,
            "height": 720,
            "type": "column",
            "axes": {"value": {"minimum": 0}},
            "categories": ["Q1", "Q2", "Q3", "Q4"],
            "series": [
                {"name": "Actual", "values": [45, 60, 75, 84]},
                {"name": "Baseline", "values": [40, 50, 62, 70]},
            ],
            "show_legend": True,
            "legend_position": "bottom",
            "style": {
                "colors": ["#1B4B8A", "#94A3B8"],
                "chart_area_fill": "#FFFFFF",
                "plot_area_fill": "#FFFFFF",
                "text_color": "#1A202C",
                "axis_color": "#475569",
                "grid_color": "#E2E8F0",
                "font_family": "Arial",
            },
        }
    )
    raw_svg = f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28">
    <text x="80" y="48" font-size="14" fill="#4A5568">SECTION 02 | QUANTITATIVE EVIDENCE</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="1620,28,220,30">
    <rect x="1620" y="28" width="220" height="30" rx="4" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="1636" y="49" font-size="14" fill="#4A5568">Native Chart</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76">
    <text x="80" y="102" font-size="30" font-weight="bold" fill="#1A202C">{title}</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34">
    <text x="80" y="168" font-size="16" fill="#4A5568">Metric: Revenue Index (0-100) | Period: Q1-Q4</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <rect x="1260" y="216" width="580" height="720" rx="8" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />
    <text x="1296" y="276" font-size="22" font-weight="bold" fill="#1B4B8A">Key Insight Callout</text>
    <text x="1296" y="330" font-size="18" fill="#1A202C">Q4 reaches 84 on a strict zero-baseline.</text>
  </g>
  <g id="native_chart_slot" data-pptx-bounds="80,216,1140,720" data-pptx-replace-with="chart">
    <metadata type="application/json">{chart_meta}</metadata>
    <rect x="80" y="216" width="1140" height="720" rx="8" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="1" />
    <line id="grid_line" x1="160" y1="540" x2="1140" y2="540" stroke="#E2E8F0" stroke-width="1" />
    <line id="axis_line" x1="160" y1="840" x2="1140" y2="840" stroke="#475569" stroke-width="2" />
    <rect x="240" y="540" width="60" height="300" fill="#1B4B8A" />
    <rect x="310" y="570" width="60" height="270" fill="#94A3B8" />
    <rect x="460" y="440" width="60" height="400" fill="#1B4B8A" />
    <rect x="530" y="500" width="60" height="340" fill="#94A3B8" />
    <rect x="680" y="340" width="60" height="500" fill="#1B4B8A" />
    <rect x="750" y="420" width="60" height="420" fill="#94A3B8" />
    <rect x="900" y="280" width="60" height="560" fill="#1B4B8A" />
    <rect x="970" y="380" width="60" height="460" fill="#94A3B8" />
    <text x="300" y="880" font-size="14" fill="#1A202C">Q1</text>
    <text x="520" y="880" font-size="14" fill="#1A202C">Q2</text>
    <text x="740" y="880" font-size="14" fill="#1A202C">Q3</text>
    <text x="960" y="880" font-size="14" fill="#1A202C">Q4</text>
    <text x="500" y="915" font-size="14" fill="#1A202C">Actual</text>
    <text x="640" y="915" font-size="14" fill="#1A202C">Baseline</text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38">
    <text x="80" y="1040" font-size="14" fill="#4A5568">1. Zero-baseline preserved. Source: Corporate Analytics</text>
  </g>
</svg>
"""
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "chart.svg"
        p.write_text(raw_svg, encoding="utf-8")
        proc = run_ppt_master_script("stamp_native_fallbacks.py", [str(p), "--write"], cwd=Path(tmp), check_attribution=False)
        if proc.returncode != 0:
            raise RuntimeError(f"stamp_native_fallbacks failed: {proc.stdout}\n{proc.stderr}")
        return p.read_text(encoding="utf-8")


def _mutate_pptx_zip(src_pptx: Path, dst_pptx: Path, mutations: dict[str, callable]) -> None:
    """Copy src_pptx to dst_pptx while transforming specified zip entry XML bytes."""
    with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(dst_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in mutations:
                data = mutations[item.filename](data)
            zout.writestr(item, data)


class TestQaPatchE2E(unittest.TestCase):
    """Tests 1-6 covering plan gate, idempotency, pre/post QA lint, rework, archive_check, and E2E PPTX."""

    def _setup_two_slide_run(self, ws: Path, run_id: str, confirm: bool = True) -> tuple[Path, Path, Path]:
        init_run(ws, run_id, template_alias="corp-default", theme_id="corp-navy", preset_id="consulting-async", fact_gate="legacy_exempt")
        save_plan(
            ws,
            run_id,
            {
                "plan_schema_version": "1.0",
                "title": "Two Slide Deck",
                "out_of_scope": ["Confidential pricing details"],
                "slides": [
                    {"slide_id": "p01", "seq": 1, "title": "Slide 1"},
                    {"slide_id": "p02", "seq": 2, "title": "Slide 2"},
                ],
            },
        )
        if confirm:
            confirm_plan(ws, run_id)
        svg1 = ws / "src_p01.svg"
        svg2 = ws / "src_p02.svg"
        svg1.write_text(_valid_shape_svg(title="Slide One: Context"), encoding="utf-8")
        svg2.write_text(_valid_shape_svg(title="Slide Two: Detail"), encoding="utf-8")
        if confirm:
            compile_slide(ws, run_id, "p01", svg1)
            compile_slide(ws, run_id, "p02", svg2)
        return run_dir_for(ws, run_id), svg1, svg2

    def test_01_plan_gate_and_contract_drift(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            # 1a. Unconfirmed plan (confirmed_at is null) -> build_pptx raises PLAN_NOT_CONFIRMED, zero .pptx
            rdir1, _, _ = self._setup_two_slide_run(ws, "run_unconfirmed", confirm=False)
            with self.assertRaises(EngineError) as ctx1:
                build_pptx(ws, "run_unconfirmed")
            self.assertEqual(ctx1.exception.code, "PLAN_NOT_CONFIRMED")
            self.assertEqual(list(rdir1.rglob("*.pptx")), [])

            # 1b. Empty out_of_scope -> save_plan rejects INVALID_PLAN; tampered on confirmed plan -> INVALID_PLAN
            init_run(ws, "run_empty_oos", fact_gate="legacy_exempt")
            with self.assertRaises(EngineError) as ctx_save:
                save_plan(
                    ws,
                    "run_empty_oos",
                    {
                        "title": "Bad Plan",
                        "out_of_scope": [],
                        "slides": [{"slide_id": "p01", "seq": 1, "title": "S1"}],
                    },
                )
            self.assertEqual(ctx_save.exception.code, "INVALID_PLAN")

            rdir2, _, _ = self._setup_two_slide_run(ws, "run_tamper_oos", confirm=True)
            plan_path = rdir2 / "storyline_plan.json"
            plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
            plan_doc["out_of_scope"] = []
            plan_path.write_text(json.dumps(plan_doc), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx2:
                build_pptx(ws, "run_tamper_oos")
            self.assertEqual(ctx2.exception.code, "INVALID_PLAN")
            self.assertEqual(list(rdir2.rglob("*.pptx")), [])

            # 1c. Tamper design_contract.json after init_run -> compile_slide & build_pptx raise CONTRACT_DRIFT
            rdir3, svg1, _ = self._setup_two_slide_run(ws, "run_drift", confirm=True)
            cpath = rdir3 / "design_contract.json"
            contract = json.loads(cpath.read_text(encoding="utf-8"))
            contract["color_slots"]["accent"] = "#000000"
            cpath.write_text(json.dumps(contract), encoding="utf-8")

            with self.assertRaises(EngineError) as ctx3a:
                compile_slide(ws, "run_drift", "p01", svg1)
            self.assertEqual(ctx3a.exception.code, "CONTRACT_DRIFT")

            with self.assertRaises(EngineError) as ctx3b:
                build_pptx(ws, "run_drift")
            self.assertEqual(ctx3b.exception.code, "CONTRACT_DRIFT")
            self.assertEqual(list(rdir3.rglob("*.pptx")), [])

    def test_02_caller_op_id_idempotency_conflict_and_no_poison(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            run_id = "run_idemp"
            init_run(ws, run_id, fact_gate="legacy_exempt")
            rdir = run_dir_for(ws, run_id)

            plan_payload = {
                "plan_schema_version": "1.0",
                "title": "Idempotent Plan",
                "out_of_scope": ["Legacy footnotes"],
                "slides": [
                    {"slide_id": "p01", "seq": 1, "title": "Slide 1"},
                    {"slide_id": "p02", "seq": 2, "title": "Slide 2"},
                ],
            }
            res1 = save_plan(ws, run_id, plan_payload, caller_op_id="op-save-1")
            res2 = save_plan(ws, run_id, plan_payload, caller_op_id="op-save-1")
            self.assertEqual(res1, res2)

            diff_plan_payload = {
                **plan_payload,
                "title": "Different Title",
            }
            with self.assertRaises(EngineError) as ctx_conflict:
                save_plan(ws, run_id, diff_plan_payload, caller_op_id="op-save-1")
            self.assertEqual(ctx_conflict.exception.code, "IDEMPOTENCY_CONFLICT")

            confirm_plan(ws, run_id)
            svg1 = ws / "p01.svg"
            svg2 = ws / "p02.svg"
            svg1.write_text(_valid_shape_svg(title="Page One"), encoding="utf-8")
            svg2.write_text(_valid_shape_svg(title="Page Two"), encoding="utf-8")
            compile_slide(ws, run_id, "p01", svg1)
            compile_slide(ws, run_id, "p02", svg2)

            # Failed apply_review_patch must NOT poison caller_op_id
            bad_svg = ws / "bad_p02.svg"
            bad_svg.write_text(
                _valid_shape_svg(title="Bad TBD Slide").replace("</svg>", "<filter id='f1'/></svg>"),
                encoding="utf-8",
            )
            with self.assertRaises(EngineError) as ctx_fail:
                apply_review_patch(
                    ws,
                    run_id,
                    [{"slide_id": "p02", "svg_path": str(bad_svg)}],
                    caller_op_id="op-patch-1",
                )
            self.assertEqual(ctx_fail.exception.code, "PRE_GATE_FAILED")
            self.assertEqual(load_run_state(rdir)["rework_round"], 0)

            # Retry with the SAME caller_op_id and a valid payload succeeds
            good_svg = ws / "good_p02.svg"
            good_svg.write_text(_valid_shape_svg(title="Page Two Fixed"), encoding="utf-8")
            patch_res1 = apply_review_patch(
                ws,
                run_id,
                [{"slide_id": "p02", "svg_path": str(good_svg)}],
                caller_op_id="op-patch-1",
            )
            self.assertTrue(patch_res1["ok"])
            self.assertEqual(patch_res1["rework_round"], 1)

            # Re-sending identical caller_op_id + payload returns cached receipt without incrementing rework_round
            patch_res2 = apply_review_patch(
                ws,
                run_id,
                [{"slide_id": "p02", "svg_path": str(good_svg)}],
                caller_op_id="op-patch-1",
            )
            self.assertEqual(patch_res1, patch_res2)
            self.assertEqual(load_run_state(rdir)["rework_round"], 1)

            # Same caller_op_id + different payload raises IDEMPOTENCY_CONFLICT
            with self.assertRaises(EngineError) as ctx_pconflict:
                apply_review_patch(
                    ws,
                    run_id,
                    [{"slide_id": "p01", "svg_path": str(svg1)}],
                    caller_op_id="op-patch-1",
                )
            self.assertEqual(ctx_pconflict.exception.code, "IDEMPOTENCY_CONFLICT")

    def test_03_qa_lint_pre_full_blocking(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_run(ws, "run_pre_lint", fact_gate="legacy_exempt")
            rdir = run_dir_for(ws, "run_pre_lint")
            contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))

            bad_svg_path = ws / "violations.svg"
            bad_svg_path.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <defs>
    <mask id="m1"/>
  </defs>
  <rect x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_title_band" data-pptx-bounds="82,64,1520,76">
    <text x="82" y="102" font-size="30" fill="#1A202C">Title with 2px jitter</text>
  </g>
  <g id="low_contrast_group" data-pptx-bounds="80,200,400,100">
    <rect x="80" y="200" width="400" height="100" fill="#FFFFFF" />
    <text x="90" y="240" font-size="16" fill="#94A3B8">Low contrast text</text>
  </g>
  <g id="chart_bad_attr" data-y-min="20" data-chart-series-colors="#1B4B8A,#1D4E8C">
    <metadata type="application/json">{"chart_type": "bar", "y_min": 25}</metadata>
  </g>
  <g id="overflow_group" data-pptx-bounds="80,320,120,60">
    <rect x="80" y="320" width="120" height="60" fill="#FFFFFF" />
    <text x="85" y="355" font-size="20" fill="#1A202C">中文MixedLatin超长溢出TextOverflow</text>
  </g>
  <g id="placeholders_group" data-pptx-bounds="80,450,800,200">
    <text x="80" y="480" font-size="16" fill="#1A202C">Value is TBD</text>
    <text x="80" y="510" font-size="16" fill="#1A202C">Lorem ipsum dolor</text>
    <text x="80" y="540" font-size="16" fill="#1A202C">Client {{token}}</text>
  </g>
</svg>
""",
                encoding="utf-8",
            )

            res = lint_pre_svgs([bad_svg_path], contract, run_vendor_checker=False, require_6zones=True)
            self.assertFalse(res["ok"])
            self.assertEqual(res["stage"], "pre")
            rule_ids = {f["rule_id"] for f in res["findings"]}
            expected_rules = {
                "G2_ZERO_BASELINE",
                "WCAG_CONTRAST_FAIL",
                "GRAYSCALE_FAIL",
                "ZONE_6_JITTER",
                "TEXT_HEADROOM_OVERFLOW",
                "SVG_FORBIDDEN_EFFECT",
                "G6_HYGIENE_PLACEHOLDER",
            }
            self.assertTrue(
                expected_rules.issubset(rule_ids),
                f"Missing expected rules {expected_rules - rule_ids}; got {rule_ids}",
            )
            # Verify both attr and metadata G2 violations were reported
            g2_msgs = [f["message"] for f in res["findings"] if f["rule_id"] == "G2_ZERO_BASELINE"]
            self.assertGreaterEqual(len(g2_msgs), 2)

            # Blind-review regression: ppt-master native chart schema ("type":"column", "axes":{"value":{"minimum":20}})
            native_trunc_svg = ws / "native_trunc.svg"
            native_trunc_svg.write_text(
                _valid_native_chart_svg().replace('"minimum": 0', '"minimum": 20'),
                encoding="utf-8",
            )
            res_nt = lint_pre_svgs([native_trunc_svg], contract, run_vendor_checker=False)
            self.assertIn("G2_ZERO_BASELINE", {f["rule_id"] for f in res_nt["findings"]})

            # Blind-review regression: build_pptx blocks non-compliant SVG and exports zero .pptx
            init_run(ws, "run_pre_block", template_alias="corp-default", fact_gate="legacy_exempt")
            save_plan(
                ws,
                "run_pre_block",
                {"plan_schema_version": "1.0", "out_of_scope": ["Legacy"], "slides": [{"slide_id": "p01", "seq": 1, "title": "Bad Slide", "pattern_id": "P02_exec_summary"}]},
            )
            confirm_plan(ws, "run_pre_block")
            compile_slide(ws, "run_pre_block", "p01", native_trunc_svg)
            with self.assertRaises(EngineError) as ctx_build:
                build_pptx(ws, "run_pre_block")
            self.assertEqual(ctx_build.exception.code, "PRE_GATE_FAILED")
            self.assertEqual(list((ws / ".ppt-expert" / "runs" / "run_pre_block" / "exports").glob("*.pptx")), [])

    def test_04_qa_lint_post_ooxml_checks(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            self._setup_two_slide_run(ws, "run_post_lint", confirm=True)
            built = build_pptx(ws, "run_post_lint")
            clean_pptx = Path(built["output_pptx"])

            # Valid compiled .pptx passes lint_post_pptx
            clean_res = lint_post_pptx(clean_pptx, expected_slide_count=2)
            self.assertTrue(clean_res["ok"], f"Expected clean PPTX to pass, got: {clean_res}")

            slide_xml_name = "ppt/slides/slide1.xml"

            # (a) Remove <a:ea> in slide XML -> OOXML_MISSING_FONT_TAG
            def drop_ea(raw: bytes) -> bytes:
                root = ET.fromstring(raw)
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                for parent in root.iter():
                    for child in list(parent):
                        if child.tag == f"{{{a_ns}}}ea":
                            parent.remove(child)
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_a = ws / "mut_a.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_a, {slide_xml_name: drop_ea})
            res_a = lint_post_pptx(pptx_a)
            self.assertFalse(res_a["ok"])
            self.assertIn("OOXML_MISSING_FONT_TAG", {f["rule_id"] for f in res_a["findings"]})

            # (b) Inject <a:normAutofit/> in regular <a:bodyPr> -> OOXML_NORMAUTOFIT_FORBIDDEN
            def inject_norm_autofit(raw: bytes) -> bytes:
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                root = ET.fromstring(raw)
                body_pr = root.find(f".//{{{a_ns}}}bodyPr")
                self.assertIsNotNone(body_pr)
                ET.SubElement(body_pr, f"{{{a_ns}}}normAutofit")
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_b = ws / "mut_b.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_b, {slide_xml_name: inject_norm_autofit})
            res_b = lint_post_pptx(pptx_b)
            self.assertFalse(res_b["ok"])
            self.assertIn("OOXML_NORMAUTOFIT_FORBIDDEN", {f["rule_id"] for f in res_b["findings"]})

            # (c) Inject <a:normAutofit/> inside <a14:m> -> NOT flagged as OOXML_NORMAUTOFIT_FORBIDDEN
            def inject_norm_autofit_in_formula(raw: bytes) -> bytes:
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                a14_ns = "http://schemas.microsoft.com/office/drawing/2010/main"
                root = ET.fromstring(raw)
                para = root.find(f".//{{{a_ns}}}p")
                self.assertIsNotNone(para)
                m_el = ET.SubElement(para, f"{{{a14_ns}}}m")
                ET.SubElement(m_el, f"{{{a_ns}}}normAutofit")
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_c = ws / "mut_c.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_c, {slide_xml_name: inject_norm_autofit_in_formula})
            res_c = lint_post_pptx(pptx_c)
            self.assertNotIn("OOXML_NORMAUTOFIT_FORBIDDEN", {f["rule_id"] for f in res_c["findings"]})

            # (d) Shape outside slide bounds -> OOXML_SHAPE_OUT_OF_BOUNDS (and <p:grpSp> child NOT flagged)
            def move_shape_oob(raw: bytes) -> bytes:
                p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                root = ET.fromstring(raw)
                sp_tree = root.find(f"./{{{p_ns}}}cSld/{{{p_ns}}}spTree")
                sp = sp_tree.find(f"./{{{p_ns}}}sp")
                self.assertIsNotNone(sp)
                off = sp.find(f"./{{{p_ns}}}spPr/{{{a_ns}}}xfrm/{{{a_ns}}}off")
                self.assertIsNotNone(off)
                off.attrib["x"] = "99999999"
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_d = ws / "mut_d.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_d, {slide_xml_name: move_shape_oob})
            res_d = lint_post_pptx(pptx_d)
            self.assertFalse(res_d["ok"])
            self.assertIn("OOXML_SHAPE_OUT_OF_BOUNDS", {f["rule_id"] for f in res_d["findings"]})

            def add_grpsp_child_high_coords(raw: bytes) -> bytes:
                p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                root = ET.fromstring(raw)
                sp_tree = root.find(f"./{{{p_ns}}}cSld/{{{p_ns}}}spTree")
                grp = ET.SubElement(sp_tree, f"{{{p_ns}}}grpSp")
                nv = ET.SubElement(grp, f"{{{p_ns}}}nvGrpSpPr")
                ET.SubElement(nv, f"{{{p_ns}}}cNvPr", {"id": "999", "name": "grp_test"})
                ET.SubElement(nv, f"{{{p_ns}}}cNvGrpSpPr")
                ET.SubElement(nv, f"{{{p_ns}}}nvPr")
                grp_pr = ET.SubElement(grp, f"{{{p_ns}}}grpSpPr")
                xfrm = ET.SubElement(grp_pr, f"{{{a_ns}}}xfrm")
                ET.SubElement(xfrm, f"{{{a_ns}}}off", {"x": "0", "y": "0"})
                ET.SubElement(xfrm, f"{{{a_ns}}}ext", {"cx": "1000", "cy": "1000"})
                ET.SubElement(xfrm, f"{{{a_ns}}}chOff", {"x": "0", "y": "0"})
                ET.SubElement(xfrm, f"{{{a_ns}}}chExt", {"cx": "100000000", "cy": "100000000"})
                child_sp = ET.SubElement(grp, f"{{{p_ns}}}sp")
                cnv = ET.SubElement(child_sp, f"{{{p_ns}}}nvSpPr")
                ET.SubElement(cnv, f"{{{p_ns}}}cNvPr", {"id": "1000", "name": "child_sp"})
                ET.SubElement(cnv, f"{{{p_ns}}}cNvSpPr")
                ET.SubElement(cnv, f"{{{p_ns}}}nvPr")
                csp_pr = ET.SubElement(child_sp, f"{{{p_ns}}}spPr")
                cxfrm = ET.SubElement(csp_pr, f"{{{a_ns}}}xfrm")
                ET.SubElement(cxfrm, f"{{{a_ns}}}off", {"x": "50000000", "y": "0"})
                ET.SubElement(cxfrm, f"{{{a_ns}}}ext", {"cx": "1000", "cy": "1000"})
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_grp = ws / "mut_grp.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_grp, {slide_xml_name: add_grpsp_child_high_coords})
            res_grp = lint_post_pptx(pptx_grp)
            self.assertNotIn("OOXML_SHAPE_OUT_OF_BOUNDS", {f["rule_id"] for f in res_grp["findings"]})

            # (e) <a:gridCol w="0"/> -> OOXML_TABLE_COL_WIDTH_MISSING
            def inject_zero_gridcol(raw: bytes) -> bytes:
                p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                root = ET.fromstring(raw)
                sp_tree = root.find(f"./{{{p_ns}}}cSld/{{{p_ns}}}spTree")
                tbl = ET.SubElement(sp_tree, f"{{{a_ns}}}tbl")
                ET.SubElement(tbl, f"{{{a_ns}}}tblPr")
                grid = ET.SubElement(tbl, f"{{{a_ns}}}tblGrid")
                ET.SubElement(grid, f"{{{a_ns}}}gridCol", {"w": "0"})
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_e = ws / "mut_e.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_e, {slide_xml_name: inject_zero_gridcol})
            res_e = lint_post_pptx(pptx_e)
            self.assertFalse(res_e["ok"])
            self.assertIn("OOXML_TABLE_COL_WIDTH_MISSING", {f["rule_id"] for f in res_e["findings"]})

            # (f) External media relationship -> POST_EXTERNAL_MEDIA_FORBIDDEN
            def inject_ext_media(raw: bytes) -> bytes:
                rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
                root = ET.fromstring(raw)
                ET.SubElement(
                    root,
                    f"{{{rel_ns}}}Relationship",
                    {
                        "Id": "rId999",
                        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                        "Target": "https://evil.example/ext.png",
                        "TargetMode": "External",
                    },
                )
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_f = ws / "mut_f.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_f, {"ppt/slides/_rels/slide1.xml.rels": inject_ext_media})
            res_f = lint_post_pptx(pptx_f)
            self.assertFalse(res_f["ok"])
            self.assertIn("POST_EXTERNAL_MEDIA_FORBIDDEN", {f["rule_id"] for f in res_f["findings"]})

            # (g) Table cell run missing <a:ea> & chart xml missing <a:ea> -> OOXML_MISSING_FONT_TAG
            def inject_tbl_missing_ea(raw: bytes) -> bytes:
                p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
                a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
                root = ET.fromstring(raw)
                sp_tree = root.find(f"./{{{p_ns}}}cSld/{{{p_ns}}}spTree")
                tbl = ET.SubElement(sp_tree, f"{{{a_ns}}}tbl")
                grid = ET.SubElement(tbl, f"{{{a_ns}}}tblGrid")
                ET.SubElement(grid, f"{{{a_ns}}}gridCol", {"w": "914400"})
                tr = ET.SubElement(tbl, f"{{{a_ns}}}tr", {"h": "370840"})
                tc = ET.SubElement(tr, f"{{{a_ns}}}tc")
                tx = ET.SubElement(tc, f"{{{a_ns}}}txBody")
                ET.SubElement(tx, f"{{{a_ns}}}bodyPr")
                p_el = ET.SubElement(tx, f"{{{a_ns}}}p")
                r_el = ET.SubElement(p_el, f"{{{a_ns}}}r")
                rpr = ET.SubElement(r_el, f"{{{a_ns}}}rPr")
                ET.SubElement(rpr, f"{{{a_ns}}}latin", {"typeface": "Arial"})
                t_el = ET.SubElement(r_el, f"{{{a_ns}}}t")
                t_el.text = "Cell"
                return ET.tostring(root, encoding="utf-8", xml_declaration=True)

            pptx_g = ws / "mut_g.pptx"
            _mutate_pptx_zip(clean_pptx, pptx_g, {slide_xml_name: inject_tbl_missing_ea})
            res_g = lint_post_pptx(pptx_g)
            self.assertFalse(res_g["ok"])
            self.assertIn("OOXML_MISSING_FONT_TAG", {f["rule_id"] for f in res_g["findings"]})

            pptx_h = ws / "mut_h.pptx"
            with zipfile.ZipFile(clean_pptx, "r") as zin, zipfile.ZipFile(pptx_h, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr(
                    "ppt/charts/chart1.xml",
                    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                    '<c:txPr><a:p><a:pPr><a:defRPr><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr>'
                    "</c:chartSpace>",
                )
            res_h = lint_post_pptx(pptx_h)
            self.assertFalse(res_h["ok"])
            self.assertIn("OOXML_MISSING_FONT_TAG", {f["rule_id"] for f in res_h["findings"]})

    def test_05_dual_lane_rework_and_cap_exceeded(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            # Mode A: svg_patch
            rdir, _, _ = self._setup_two_slide_run(ws, "run_rework_a", confirm=True)
            build_pptx(ws, "run_rework_a")

            p01_path = rdir / "pages" / "p01" / "slide.svg"
            p02_path = rdir / "pages" / "p02" / "slide.svg"
            p01_sha_initial = _sha256_file(p01_path)

            # Round 1 patch on p02
            p02_r1 = ws / "p02_r1.svg"
            p02_r1.write_text(_valid_shape_svg(title="Slide Two: Round 1 Patch"), encoding="utf-8")
            res1 = apply_review_patch(ws, "run_rework_a", [{"slide_id": "p02", "svg_path": str(p02_r1)}], mode="svg_patch")
            self.assertTrue(res1["ok"])
            self.assertEqual(res1["rework_round"], 1)
            self.assertEqual(_sha256_file(p01_path), p01_sha_initial)
            p02_sha_r1 = _sha256_file(p02_path)
            p02_meta_r1 = json.loads((rdir / "pages" / "p02" / "meta.json").read_text(encoding="utf-8"))
            self.assertEqual(p02_meta_r1["svg_sha256"], p02_sha_r1)

            # Failed patch restores .review/backup/ (both slide.svg and meta.json) and leaves rework_round at 1
            p02_bad = ws / "p02_bad.svg"
            p02_bad.write_text(
                _valid_shape_svg(title="Invalid Patch").replace("</svg>", "<filter id='bad'/></svg>"),
                encoding="utf-8",
            )
            with self.assertRaises(EngineError) as ctx_bad:
                apply_review_patch(ws, "run_rework_a", [{"slide_id": "p02", "svg_path": str(p02_bad)}], mode="svg_patch")
            self.assertEqual(ctx_bad.exception.code, "PRE_GATE_FAILED")
            self.assertTrue((rdir / ".review" / "backup" / "round_2" / "p02.svg").exists())
            self.assertEqual(_sha256_file(p02_path), p02_sha_r1)
            p02_meta_after_fail = json.loads((rdir / "pages" / "p02" / "meta.json").read_text(encoding="utf-8"))
            self.assertEqual(p02_meta_after_fail["svg_sha256"], p02_sha_r1)
            self.assertEqual(load_run_state(rdir)["rework_round"], 1)

            # Round 2 patch succeeds
            p02_r2 = ws / "p02_r2.svg"
            p02_r2.write_text(_valid_shape_svg(title="Slide Two: Round 2 Patch"), encoding="utf-8")
            res2 = apply_review_patch(ws, "run_rework_a", [{"slide_id": "p02", "svg_path": str(p02_r2)}], mode="svg_patch")
            self.assertTrue(res2["ok"])
            self.assertEqual(res2["rework_round"], 2)
            self.assertEqual(_sha256_file(p01_path), p01_sha_initial)
            p02_sha_r2 = _sha256_file(p02_path)

            # Round 3 -> REWORK_CAP_EXCEEDED and stage == "needs_human"
            p02_r3 = ws / "p02_r3.svg"
            p02_r3.write_text(_valid_shape_svg(title="Slide Two: Round 3 Blocked"), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_cap:
                apply_review_patch(ws, "run_rework_a", [{"slide_id": "p02", "svg_path": str(p02_r3)}], mode="svg_patch")
            self.assertEqual(ctx_cap.exception.code, "REWORK_CAP_EXCEEDED")
            self.assertEqual(load_run_state(rdir)["stage"], "needs_human")
            self.assertEqual(_sha256_file(p01_path), p01_sha_initial)
            self.assertEqual(_sha256_file(p02_path), p02_sha_r2)

            # needs_human state blocks compile_slide and build_pptx with REWORK_CAP_EXCEEDED
            with self.assertRaises(EngineError) as ctx_cs_blocked:
                compile_slide(ws, "run_rework_a", "p02", p02_r3)
            self.assertEqual(ctx_cs_blocked.exception.code, "REWORK_CAP_EXCEEDED")
            with self.assertRaises(EngineError) as ctx_bp_blocked:
                build_pptx(ws, "run_rework_a")
            self.assertEqual(ctx_bp_blocked.exception.code, "REWORK_CAP_EXCEEDED")

            # Mode B: roundtrip_patch on a compiled 2-slide .pptx
            rdir_b, _, _ = self._setup_two_slide_run(ws, "run_rework_b", confirm=True)
            built_b = build_pptx(ws, "run_rework_b")
            src_pptx = Path(built_b["output_pptx"])

            # Unpack once to obtain a valid roundtrip slide_02.svg and patch only its text
            rt_probe = ws / "rt_probe"
            rt_probe.mkdir()
            unpack = run_ppt_master_script(
                "pptx_to_svg.py",
                [str(src_pptx), "-o", str(rt_probe), "--roundtrip"],
                cwd=ws,
                check_attribution=False,
            )
            self.assertEqual(unpack.returncode, 0, f"Unpack probe failed: {unpack.stderr}")
            s1_orig_sha = _sha256_file(rt_probe / "authoring-svg-flat" / "slide_01.svg")
            s2_orig = (rt_probe / "authoring-svg-flat" / "slide_02.svg").read_text(encoding="utf-8")
            rt_patch_svg = ws / "rt_slide_02_patched.svg"
            rt_patch_svg.write_text(s2_orig.replace("Slide Two: Detail", "Slide Two: Fixed"), encoding="utf-8")

            res_rt = apply_review_patch(
                ws,
                "run_rework_b",
                [{"slide_number": 2, "svg_path": str(rt_patch_svg)}],
                mode="roundtrip_patch",
                source_pptx=src_pptx,
            )
            self.assertTrue(res_rt["ok"])
            self.assertEqual(res_rt["rework_round"], 1)
            self.assertEqual(res_rt["patched_slides"], ["slide_02.svg"])
            self.assertEqual(res_rt["locked_slides"], ["slide_01.svg"])
            self.assertEqual(
                _sha256_file(rdir_b / ".review" / "roundtrip_1" / "authoring-svg-flat" / "slide_01.svg"),
                s1_orig_sha,
            )
            out_pptx = Path(res_rt["output_pptx"])
            self.assertTrue(out_pptx.exists())
            prs_rt = Presentation(str(out_pptx))
            self.assertEqual(len(prs_rt.slides), 2)

    def test_06_archive_check_and_dual_track_e2e_pptx(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)

            # 6a. archive_check.verify_gate_report rejection & pass tests
            digest = "deadbeef" * 8
            valid_report = {
                "schema": "openspec-gate-report-v1",
                "run_id": "gate-test",
                "head": "abc1234",
                "tree_digest": digest,
                "status": "PASS",
                "steps": [{"name": step, "status": "PASS", "returncode": 0} for step in REQUIRED_GATE_STEPS],
                "scenarios": {sc: "PASS" for sc in SCENARIO_EVIDENCE_MAP},
                "scenario_evidence": {
                    sc: {"status": "PASS", "test": tref} for sc, tref in SCENARIO_EVIDENCE_MAP.items()
                },
            }
            rpt_path = ws / "report.json"
            rpt_path.write_text(json.dumps(valid_report), encoding="utf-8")
            ok, errs = archive_check.verify_gate_report(
                rpt_path,
                expected_digest=digest,
                require_committed=True,
                expected_head="abc1234",
            )
            self.assertTrue(ok, f"Expected valid gate report to pass: {errs}")

            bad_variants = [
                {**valid_report, "steps": []},
                {**valid_report, "steps": [{"name": "python_unittest", "status": "FAIL", "returncode": 1}]},
                {**valid_report, "status": "FAIL"},
                {**valid_report, "schema": "openspec-gate-report-v0"},
                {**valid_report, "scenarios": {k: v for k, v in valid_report["scenarios"].items() if k != "AC-12"}},
                {
                    **valid_report,
                    "scenario_evidence": {
                        k: v for k, v in valid_report["scenario_evidence"].items() if k != "AC-12"
                    },
                },
            ]
            for idx, variant in enumerate(bad_variants):
                vpath = ws / f"bad_report_{idx}.json"
                vpath.write_text(json.dumps(variant), encoding="utf-8")
                v_ok, _ = archive_check.verify_gate_report(vpath, expected_digest=digest)
                self.assertFalse(v_ok, f"Variant #{idx} should have been rejected")

            uncommitted_path = ws / "uncommitted_report.json"
            uncommitted_path.write_text(json.dumps({**valid_report, "head": "UNCOMMITTED"}), encoding="utf-8")
            uc_ok, _ = archive_check.verify_gate_report(uncommitted_path, expected_digest=digest, require_committed=True)
            self.assertFalse(uc_ok, "UNCOMMITTED head should be rejected when require_committed=True")

            drift_ok, _ = archive_check.verify_gate_report(rpt_path, expected_digest="0" * 64)
            self.assertFalse(drift_ok, "tree_digest drift should be rejected")

            # 6b. Track A: Pure-shape 2-slide SVG deck -> build_pptx + run_qa_gate -> PASS
            self._setup_two_slide_run(ws, "e2e_track_a", confirm=True)
            build_a = build_pptx(ws, "e2e_track_a")
            self.assertFalse(build_a["native_charts_and_tables"])
            qa_a = run_qa_gate(ws, "e2e_track_a")
            self.assertTrue(qa_a["ok"])
            self.assertEqual(qa_a["status"], "PASS")
            prs_a = Presentation(build_a["output_pptx"])
            self.assertEqual(len(prs_a.slides), 2)

            # 6c. Track B: Native-chart SVG deck -> build_pptx(native_charts_and_tables=True) + run_qa_gate -> PASS
            init_run(ws, "e2e_track_b", template_alias="corp-default", theme_id="corp-navy", preset_id="consulting-async", fact_gate="legacy_exempt")
            save_plan(
                ws,
                "e2e_track_b",
                {
                    "plan_schema_version": "1.0",
                    "title": "Native Chart Deck",
                    "out_of_scope": ["Raw unaggregated logs"],
                    "slides": [{"slide_id": "p01", "seq": 1, "title": "Chart Slide"}],
                },
            )
            confirm_plan(ws, "e2e_track_b")
            chart_svg = ws / "track_b_p01.svg"
            chart_svg.write_text(_valid_native_chart_svg(), encoding="utf-8")
            compile_slide(ws, "e2e_track_b", "p01", chart_svg)

            build_b = build_pptx(ws, "e2e_track_b")
            self.assertTrue(build_b["native_charts_and_tables"])
            qa_b = run_qa_gate(ws, "e2e_track_b")
            self.assertTrue(qa_b["ok"])
            self.assertEqual(qa_b["status"], "PASS")
            prs_b = Presentation(build_b["output_pptx"])
            self.assertEqual(len(prs_b.slides), 1)
            self.assertTrue(
                any(sh.has_chart for sh in prs_b.slides[0].shapes),
                "Expected at least one native chart shape in Track B PPTX.",
            )

    def test_07_stale_export_plan_binding_and_roundtrip_persistence(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)

            # 7a. Stale export: compile_slide after build_pptx -> run_qa_gate raises STALE_BUILD_ARTIFACT
            rdir_stale, _, _ = self._setup_two_slide_run(ws, "run_stale", confirm=True)
            build_pptx(ws, "run_stale")
            updated_p01 = ws / "updated_p01.svg"
            updated_p01.write_text(_valid_shape_svg(title="Slide One: Updated After Build"), encoding="utf-8")
            compile_slide(ws, "run_stale", "p01", updated_p01)
            with self.assertRaises(EngineError) as ctx_stale:
                run_qa_gate(ws, "run_stale")
            self.assertEqual(ctx_stale.exception.code, "STALE_BUILD_ARTIFACT")

            # 7b. confirm_plan digest binding & idempotency plan-change detection
            init_run(ws, "run_plan_bind", fact_gate="legacy_exempt")
            plan_v1 = {
                "plan_schema_version": "1.0",
                "title": "Plan V1",
                "out_of_scope": ["Legacy data"],
                "slides": [
                    {"slide_id": "p01", "seq": 1, "title": "First"},
                    {"slide_id": "p02", "seq": 2, "title": "Second"},
                ],
            }
            save_plan(ws, "run_plan_bind", plan_v1)
            c1 = confirm_plan(ws, "run_plan_bind", caller_op_id="op-confirm-1")
            self.assertTrue(c1["ok"])
            # Same plan + same caller_op_id is idempotent
            self.assertEqual(confirm_plan(ws, "run_plan_bind", caller_op_id="op-confirm-1"), c1)

            # Modifying plan and re-using same confirm caller_op_id raises IDEMPOTENCY_CONFLICT
            plan_v2 = {
                "plan_schema_version": "1.0",
                "title": "Plan V1",
                "out_of_scope": ["Legacy data"],
                "slides": [
                    {"slide_id": "p02", "seq": 1, "title": "Second"},
                    {"slide_id": "p01", "seq": 2, "title": "First"},
                ],
            }
            save_plan(ws, "run_plan_bind", plan_v2)
            with self.assertRaises(EngineError) as ctx_conf_idemp:
                confirm_plan(ws, "run_plan_bind", caller_op_id="op-confirm-1")
            self.assertEqual(ctx_conf_idemp.exception.code, "IDEMPOTENCY_CONFLICT")

            # Confirm v2 with new op_id, then tamper slide order directly on disk -> PLAN_NOT_CONFIRMED
            confirm_plan(ws, "run_plan_bind", caller_op_id="op-confirm-2")
            rdir_pb = run_dir_for(ws, "run_plan_bind")
            p01_svg = ws / "pb_p01.svg"
            p02_svg = ws / "pb_p02.svg"
            p01_svg.write_text(_valid_shape_svg(title="PB One"), encoding="utf-8")
            p02_svg.write_text(_valid_shape_svg(title="PB Two"), encoding="utf-8")
            compile_slide(ws, "run_plan_bind", "p01", p01_svg)
            compile_slide(ws, "run_plan_bind", "p02", p02_svg)

            plan_file = rdir_pb / "storyline_plan.json"
            tampered_plan = json.loads(plan_file.read_text(encoding="utf-8"))
            tampered_plan["slides"] = list(reversed(tampered_plan["slides"]))
            plan_file.write_text(json.dumps(tampered_plan), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_req:
                require_confirmed_plan(rdir_pb)
            self.assertEqual(ctx_req.exception.code, "PLAN_NOT_CONFIRMED")
            with self.assertRaises(EngineError) as ctx_bp_tamper:
                build_pptx(ws, "run_plan_bind")
            self.assertEqual(ctx_bp_tamper.exception.code, "PLAN_NOT_CONFIRMED")

            # 7c. unpack_roundtrip paths + roundtrip persistence across run_qa_gate -> build_pptx -> 2nd roundtrip_patch
            self._setup_two_slide_run(ws, "run_rt_persist", confirm=True)
            built_init = build_pptx(ws, "run_rt_persist")
            unpacked = unpack_roundtrip(ws, "run_rt_persist")
            self.assertTrue(unpacked["ok"])
            self.assertEqual(len(unpacked["slides"]), 2)
            for idx, sp in enumerate(unpacked["slides"], start=1):
                p = Path(sp)
                self.assertTrue(p.is_file())
                self.assertEqual(p.parent.name, "authoring-svg-flat")
                self.assertEqual(p.name, f"slide_{idx:02d}.svg")

            rt_s2_svg = Path(unpacked["slides"][1]).read_text(encoding="utf-8")
            rt_patch1 = ws / "rt_persist_r1.svg"
            rt_patch1.write_text(rt_s2_svg.replace("Slide Two: Detail", "Slide Two: Fixed"), encoding="utf-8")
            res_rt1 = apply_review_patch(
                ws,
                "run_rt_persist",
                [{"slide_number": 2, "svg_path": str(rt_patch1)}],
                mode="roundtrip_patch",
                source_pptx=built_init["output_pptx"],
            )
            self.assertTrue(res_rt1["ok"])
            qa_rt1 = run_qa_gate(ws, "run_rt_persist")
            self.assertEqual(qa_rt1["status"], "PASS")

            # Rebuild via build_pptx must preserve the roundtrip-patched text in exported PPTX XML
            rebuilt = build_pptx(ws, "run_rt_persist")
            with zipfile.ZipFile(rebuilt["output_pptx"], "r") as zf:
                slide2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
            self.assertIn("Slide Two: Fixed", slide2_xml)

            # Second roundtrip_patch succeeds
            unpacked2 = unpack_roundtrip(ws, "run_rt_persist", source_pptx=rebuilt["output_pptx"])
            rt_s2_svg_2 = Path(unpacked2["slides"][1]).read_text(encoding="utf-8")
            rt_patch2 = ws / "rt_persist_r2.svg"
            rt_patch2.write_text(rt_s2_svg_2.replace("Slide Two: Fixed", "Slide Two: R2"), encoding="utf-8")
            res_rt2 = apply_review_patch(
                ws,
                "run_rt_persist",
                [{"slide_number": 2, "svg_path": str(rt_patch2)}],
                mode="roundtrip_patch",
                source_pptx=rebuilt["output_pptx"],
            )
            self.assertTrue(res_rt2["ok"])
            self.assertEqual(res_rt2["rework_round"], 2)

    def test_08_native_single_quote_chart_and_pre_lint_edge_cases(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)

            # 8a. Single-quoted data-pptx-replace-with='chart' compiles with native /ppt/charts/chart*.xml
            init_run(ws, "run_sq_chart", fact_gate="legacy_exempt")
            save_plan(
                ws,
                "run_sq_chart",
                {
                    "plan_schema_version": "1.0",
                    "title": "Single Quote Chart",
                    "out_of_scope": ["Raw dumps"],
                    "slides": [{"slide_id": "p01", "seq": 1, "title": "Chart"}],
                },
            )
            confirm_plan(ws, "run_sq_chart")
            sq_svg = ws / "sq_chart.svg"
            sq_svg.write_text(
                _valid_native_chart_svg().replace('data-pptx-replace-with="chart"', "data-pptx-replace-with='chart'"),
                encoding="utf-8",
            )
            compile_slide(ws, "run_sq_chart", "p01", sq_svg)
            built = build_pptx(ws, "run_sq_chart")
            self.assertTrue(built["native_charts_and_tables"])
            with zipfile.ZipFile(built["output_pptx"], "r") as zf:
                chart_xmls = [n for n in zf.namelist() if n.startswith("ppt/charts/chart") and n.endswith(".xml")]
            self.assertGreaterEqual(len(chart_xmls), 1)

            # verify_compiled_native_objects raises NATIVE_OBJECT_DEGRADED if charts are missing
            stripped_pptx = ws / "no_charts.pptx"
            with zipfile.ZipFile(built["output_pptx"], "r") as zin, zipfile.ZipFile(stripped_pptx, "w") as zout:
                for item in zin.infolist():
                    if not item.filename.startswith("ppt/charts/"):
                        zout.writestr(item, zin.read(item.filename))
            with self.assertRaises(EngineError) as ctx_deg:
                verify_compiled_native_objects(stripped_pptx, {"p01": ["chart"]})
            self.assertEqual(ctx_deg.exception.code, "NATIVE_OBJECT_DEGRADED")

            # 8b. lint_pre_svgs passes on corp-default anchors and handles tspan, text-anchor, dark-card, px font-size
            rdir = run_dir_for(ws, "run_sq_chart", create=False)
            contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))
            anchors = [
                PROJECT_ROOT / "templates" / "corp-default" / "anchors" / "anchor_a.svg",
                PROJECT_ROOT / "templates" / "corp-default" / "anchors" / "anchor_b.svg",
            ]
            anc_res = lint_pre_svgs(anchors, contract, run_vendor_checker=False)
            self.assertTrue(anc_res["ok"], f"Anchor lint failed: {anc_res}")

            edge_svg = ws / "edge_cases.svg"
            edge_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28">
    <text x="80" y="48" font-size="14px" fill="#4A5568">SECTION 01 | EDGE</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="1620,28,220,30">
    <rect x="1620" y="28" width="220" height="30" fill="#F4F6F9" />
    <text x="1820" y="49" font-size="14px" text-anchor="end" fill="#4A5568">Verified</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76">
    <text x="840" y="102" font-size="30px" text-anchor="middle" font-weight="bold" fill="#1A202C">Centered Title</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34">
    <text x="80" y="168" font-size="16px" fill="#4A5568">Scope: Edge validation</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <rect x="80" y="216" width="1760" height="720" fill="#F4F6F9" />
    <rect x="110" y="246" width="600" height="240" fill="#1A202C" />
    <text x="140" y="295" font-size="18px" fill="#FFFFFF"><tspan x="140">Dark card line one</tspan><tspan x="140" dy="26">Dark card line two</tspan></text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38">
    <text x="80" y="1040" font-size="13px" fill="#4A5568">Source: Edge Suite</text>
  </g>
</svg>
""",
                encoding="utf-8",
            )
            edge_res = lint_pre_svgs([edge_svg], contract, run_vendor_checker=False)
            self.assertTrue(edge_res["ok"], f"Edge SVG lint failed: {edge_res}")

    def test_09_cli_error_containment_and_get_asset(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_run(ws, "run_cli", fact_gate="legacy_exempt")

            # Malformed inline JSON -> structured INVALID_JSON, no Python traceback
            p_bad_json = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "ppt_expert_engine.cli",
                    "--host-workspace",
                    str(ws),
                    "save-plan",
                    "--workspace",
                    str(ws),
                    "--run-id",
                    "run_cli",
                    "--plan",
                    "{not-valid-json",
                ],
                cwd=PROJECT_ROOT,
                capture_output=True,
                text=True,
            )
            self.assertEqual(p_bad_json.returncode, 2)
            self.assertNotIn("Traceback", p_bad_json.stderr)
            self.assertNotIn("Traceback", p_bad_json.stdout)
            err_json = json.loads(p_bad_json.stdout)
            self.assertFalse(err_json["ok"])
            self.assertEqual(err_json["error_code"], "INVALID_JSON")

            # qa-lint --target outside workspace -> INVALID_PATH
            outside_file = Path(tempfile.gettempdir()) / "outside_target.svg"
            p_oob = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "ppt_expert_engine.cli",
                    "--host-workspace",
                    str(ws),
                    "qa-lint",
                    "--stage",
                    "pre",
                    "--workspace",
                    str(ws),
                    "--run-id",
                    "run_cli",
                    "--target",
                    str(outside_file),
                ],
                cwd=PROJECT_ROOT,
                capture_output=True,
                text=True,
            )
            self.assertEqual(p_oob.returncode, 2)
            oob_json = json.loads(p_oob.stdout)
            self.assertFalse(oob_json["ok"])
            self.assertEqual(oob_json["error_code"], "INVALID_PATH")

            # get-asset --path presets/storyline_blueprints.md -> succeeds
            p_asset = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "ppt_expert_engine.cli",
                    "--host-workspace",
                    str(ws),
                    "get-asset",
                    "--path",
                    "presets/storyline_blueprints.md",
                ],
                cwd=PROJECT_ROOT,
                capture_output=True,
                text=True,
            )
            self.assertEqual(p_asset.returncode, 0, msg=p_asset.stderr)
            asset_json = json.loads(p_asset.stdout)
            self.assertTrue(asset_json["ok"])
            self.assertEqual(asset_json["path"], "presets/storyline_blueprints.md")
            self.assertTrue(len(asset_json["content"]) > 0)

    def test_10_remediation_edge_cases(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)

            # 10a. verify_compiled_native_objects: unreferenced orphan ppt/charts/chart99.xml raises NATIVE_OBJECT_DEGRADED
            self._setup_two_slide_run(ws, "run_orphan_chart", confirm=True)
            built_orphan_base = build_pptx(ws, "run_orphan_chart")
            orphan_pptx = ws / "orphan_chart.pptx"
            with zipfile.ZipFile(built_orphan_base["output_pptx"], "r") as zin, zipfile.ZipFile(orphan_pptx, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr(
                    "ppt/charts/chart99.xml",
                    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
                )
            with self.assertRaises(EngineError) as ctx_orphan:
                verify_compiled_native_objects(orphan_pptx, {"p01": ["chart"]}, ordered_slide_ids=["p01", "p02"])
            self.assertEqual(ctx_orphan.exception.code, "NATIVE_OBJECT_DEGRADED")

            # 10b. save_plan rejects seq: None (INVALID_PLAN)
            init_run(ws, "run_seq_none", fact_gate="legacy_exempt")
            with self.assertRaises(EngineError) as ctx_seq:
                save_plan(
                    ws,
                    "run_seq_none",
                    {
                        "title": "Null Seq Plan",
                        "out_of_scope": ["Legacy footnotes"],
                        "slides": [{"slide_id": "p01", "seq": None, "title": "Slide 1"}],
                    },
                )
            self.assertEqual(ctx_seq.exception.code, "INVALID_PLAN")

            # 10c. Re-saving identical plan clears confirmation; old confirm op_id raises IDEMPOTENCY_CONFLICT; new op_id re-confirms and restores confirmed_plan_sha256
            init_run(ws, "run_resave_confirm", fact_gate="legacy_exempt")
            rdir_rc = run_dir_for(ws, "run_resave_confirm", create=False)
            identical_plan = {
                "plan_schema_version": "1.0",
                "title": "Identical Plan",
                "out_of_scope": ["Legacy footnotes"],
                "slides": [{"slide_id": "p01", "seq": 1, "title": "Slide 1"}],
            }
            save_plan(ws, "run_resave_confirm", identical_plan)
            c_first = confirm_plan(ws, "run_resave_confirm", caller_op_id="op-rc-1")
            expected_sha = c_first["confirmed_plan_sha256"]
            self.assertEqual(load_run_state(rdir_rc)["confirmed_plan_sha256"], expected_sha)

            save_plan(ws, "run_resave_confirm", identical_plan)
            state_after_resave = load_run_state(rdir_rc)
            self.assertEqual(state_after_resave["stage"], "planned")
            self.assertNotIn("confirmed_plan_sha256", state_after_resave)
            with self.assertRaises(EngineError) as ctx_unconfirmed:
                require_confirmed_plan(rdir_rc)
            self.assertEqual(ctx_unconfirmed.exception.code, "PLAN_NOT_CONFIRMED")

            with self.assertRaises(EngineError) as ctx_old_op:
                confirm_plan(ws, "run_resave_confirm", caller_op_id="op-rc-1")
            self.assertEqual(ctx_old_op.exception.code, "IDEMPOTENCY_CONFLICT")
            self.assertNotIn("confirmed_plan_sha256", load_run_state(rdir_rc))

            c_reconfirm = confirm_plan(ws, "run_resave_confirm", caller_op_id="op-rc-2")
            self.assertTrue(c_reconfirm["ok"])
            self.assertEqual(c_reconfirm["confirmed_plan_sha256"], expected_sha)
            self.assertEqual(load_run_state(rdir_rc)["confirmed_plan_sha256"], expected_sha)
            self.assertEqual(load_run_state(rdir_rc)["stage"], "confirmed")

            # 10d. After hitting REWORK_CAP_EXCEEDED (stage == "needs_human"), run_qa_gate raises REWORK_CAP_EXCEEDED and leaves stage == "needs_human"
            rdir_cap, _, _ = self._setup_two_slide_run(ws, "run_cap_qa", confirm=True)
            build_pptx(ws, "run_cap_qa")
            for round_idx in (1, 2, 3):
                p_svg = ws / f"cap_p02_r{round_idx}.svg"
                p_svg.write_text(_valid_shape_svg(title=f"Cap Round {round_idx}"), encoding="utf-8")
                if round_idx < 3:
                    apply_review_patch(ws, "run_cap_qa", [{"slide_id": "p02", "svg_path": str(p_svg)}], mode="svg_patch")
                else:
                    with self.assertRaises(EngineError) as ctx_cap3:
                        apply_review_patch(ws, "run_cap_qa", [{"slide_id": "p02", "svg_path": str(p_svg)}], mode="svg_patch")
                    self.assertEqual(ctx_cap3.exception.code, "REWORK_CAP_EXCEEDED")
            self.assertEqual(load_run_state(rdir_cap)["stage"], "needs_human")
            with self.assertRaises(EngineError) as ctx_qa_cap:
                run_qa_gate(ws, "run_cap_qa")
            self.assertEqual(ctx_qa_cap.exception.code, "REWORK_CAP_EXCEEDED")
            self.assertEqual(load_run_state(rdir_cap)["stage"], "needs_human")

            # 10e. lint_pre_svgs catches shifted <tspan x="1400" y="300" fill="#1A202C"> onto dark #1A202C rect
            contract = json.loads((rdir_cap / "design_contract.json").read_text(encoding="utf-8"))
            tspan_shift_svg = ws / "tspan_shift.svg"
            tspan_shift_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28">
    <text x="80" y="48" font-size="14" fill="#4A5568">SECTION 01 | TSPAN</text>
  </g>
  <g id="zone_status_badge" data-pptx-bounds="1620,28,220,30">
    <rect x="1620" y="28" width="220" height="30" fill="#F4F6F9" />
    <text x="1636" y="49" font-size="14" fill="#4A5568">Verified</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76">
    <text x="80" y="102" font-size="30" font-weight="bold" fill="#1A202C">Shifted Tspan Contrast Check</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34">
    <text x="80" y="168" font-size="16" fill="#4A5568">Scope: Tspan coordinate resolution</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <rect x="1300" y="240" width="460" height="200" fill="#1A202C" />
    <text x="100" y="300" font-size="18" fill="#1A202C"><tspan x="1400" y="300" fill="#1A202C">Dark on dark</tspan></text>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38">
    <text x="80" y="1040" font-size="13" fill="#4A5568">Source: Test</text>
  </g>
</svg>
""",
                encoding="utf-8",
            )
            tspan_res = lint_pre_svgs([tspan_shift_svg], contract, run_vendor_checker=False)
            self.assertFalse(tspan_res["ok"])
            self.assertIn("WCAG_CONTRAST_FAIL", {f["rule_id"] for f in tspan_res["findings"]})

            # 10f. Failed post_lint inside apply_review_patch(..., mode="svg_patch") restores export_pptx, slide.svg, meta.json, run_state.json, build_manifest.json
            rdir_rb, _, _ = self._setup_two_slide_run(ws, "run_post_rollback", confirm=True)
            built_rb = build_pptx(ws, "run_post_rollback")
            export_path = Path(built_rb["output_pptx"])
            p02_svg_path = rdir_rb / "pages" / "p02" / "slide.svg"
            p02_meta_path = rdir_rb / "pages" / "p02" / "meta.json"
            state_path = rdir_rb / "run_state.json"
            bm_path = rdir_rb / "build_manifest.json"

            prev_export_bytes = export_path.read_bytes()
            prev_svg_bytes = p02_svg_path.read_bytes()
            prev_meta_bytes = p02_meta_path.read_bytes()
            prev_state_bytes = state_path.read_bytes()
            prev_bm_bytes = bm_path.read_bytes()

            p02_new = ws / "rb_p02.svg"
            p02_new.write_text(_valid_shape_svg(title="Slide Two: Should Rollback"), encoding="utf-8")
            with mock.patch(
                "ppt_expert_engine.patcher.lint_post_pptx",
                return_value={
                    "ok": False,
                    "stage": "post",
                    "findings": [{"page_id": "slide2", "rule_id": "FORCED_POST_FAIL", "message": "forced post lint failure"}],
                },
            ):
                with self.assertRaises(EngineError) as ctx_post_rb:
                    apply_review_patch(ws, "run_post_rollback", [{"slide_id": "p02", "svg_path": str(p02_new)}], mode="svg_patch")
                self.assertEqual(ctx_post_rb.exception.code, "POST_GATE_FAILED")

            self.assertEqual(export_path.read_bytes(), prev_export_bytes)
            self.assertEqual(p02_svg_path.read_bytes(), prev_svg_bytes)
            self.assertEqual(p02_meta_path.read_bytes(), prev_meta_bytes)
            self.assertEqual(state_path.read_bytes(), prev_state_bytes)
            self.assertEqual(bm_path.read_bytes(), prev_bm_bytes)

    def test_11_blind_review_adoption_table_and_evidence_chain(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_run(ws, "run_v2_review", fact_gate="legacy_exempt")
            rdir = run_dir_for(ws, "run_v2_review", create=False)
            report_file = rdir / "review_report.json"

            # 11a. save_review_report fails closed on malformed Adoption Table (zero write)
            bad_reports = [
                (
                    "missing_decision",
                    {
                        "is_isolated": True,
                        "findings": [{"page_id": "p01", "category": "layout", "issue": "Crowded", "reason": "Fix"}],
                    },
                ),
                (
                    "invalid_decision",
                    {
                        "is_isolated": True,
                        "findings": [
                            {
                                "page_id": "p01",
                                "category": "layout",
                                "issue": "Crowded",
                                "decision": "ignore",
                                "reason": "Fix",
                            }
                        ],
                    },
                ),
                (
                    "string_is_isolated",
                    {
                        "is_isolated": "true",
                        "findings": [
                            {
                                "page_id": "p01",
                                "category": "layout",
                                "issue": "Crowded",
                                "decision": "accept",
                                "reason": "Fix",
                            }
                        ],
                    },
                ),
            ]
            for label, payload in bad_reports:
                with self.subTest(case=label):
                    with self.assertRaises(EngineError) as ctx_rr:
                        save_review_report(ws, "run_v2_review", payload)
                    self.assertEqual(ctx_rr.exception.code, "INVALID_REVIEW_REPORT")
                    self.assertFalse(report_file.exists(), f"{label} must not write review_report.json")

            # Accepts 1 valid 'accept' finding (no minimum-3 gate) and persists is_isolated
            valid_rr = {
                "is_isolated": True,
                "findings": [
                    {
                        "page_id": "p01",
                        "category": "logic",
                        "issue": "Takeaway should lead with Q4 YoY delta.",
                        "decision": "accept",
                        "reason": "Actionable evidence-backed refinement.",
                    }
                ],
            }
            rr_res = save_review_report(ws, "run_v2_review", valid_rr)
            self.assertTrue(rr_res["ok"])
            self.assertIs(rr_res["is_isolated"], True)
            self.assertEqual(rr_res["findings_count"], 1)
            self.assertEqual(rr_res["accepted_count"], 1)
            self.assertEqual(rr_res["accepted_pages"], ["p01"])
            self.assertTrue(report_file.is_file())
            persisted_rr = json.loads(report_file.read_text(encoding="utf-8"))
            self.assertIs(persisted_rr["is_isolated"], True)
            self.assertEqual(persisted_rr["accepted_pages"], ["p01"])

            # 11b. save_plan / confirm_plan quantitative evidence chain & matrix axis contract
            base_ref = {
                "fact_id": "rev_q4",
                "value": 84.0,
                "unit": "USD_M",
                "period": "FY26-Q4",
                "source_ref": "Finance ERP Ledger v3",
            }
            invalid_plans = [
                (
                    "quant_missing_evidence_refs",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [{"slide_id": "p01", "seq": 1, "title": "Q4", "data_class": "quantitative"}],
                    },
                ),
                (
                    "quant_missing_source_ref",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Q4",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [{k: v for k, v in base_ref.items() if k != "source_ref"}],
                            }
                        ],
                    },
                ),
                (
                    "quant_missing_period",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Q4",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [{k: v for k, v in base_ref.items() if k != "period"}],
                            }
                        ],
                    },
                ),
                (
                    "quant_missing_unit",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Q4",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [{k: v for k, v in base_ref.items() if k != "unit"}],
                            }
                        ],
                    },
                ),
                (
                    "quant_nan_value",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Q4",
                                "data_class": "quantitative",
                                "evidence_refs": [{**base_ref, "value": float("nan")}],
                            }
                        ],
                    },
                ),
                (
                    "cross_slide_numeric_conflict",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Summary",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [base_ref],
                            },
                            {
                                "slide_id": "p02",
                                "seq": 2,
                                "title": "Detail",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [{**base_ref, "value": 91.5}],
                            },
                        ],
                    },
                ),
                (
                    "cross_slide_unit_conflict",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Summary",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [base_ref],
                            },
                            {
                                "slide_id": "p02",
                                "seq": 2,
                                "title": "Detail",
                                "fact_ids": ["rev_q4"],
                                "evidence_refs": [{**base_ref, "unit": "EUR_M"}],
                            },
                        ],
                    },
                ),
                (
                    "matrix_missing_axes",
                    {
                        "out_of_scope": ["Legacy data"],
                        "slides": [
                            {
                                "slide_id": "p01",
                                "seq": 1,
                                "title": "Options",
                                "pattern_id": "P04_option_matrix",
                                "row_axis": "Vendor",
                                "column_axis": "Evaluation Criteria",
                            }
                        ],
                    },
                ),
            ]
            for label, bad_plan in invalid_plans:
                with self.subTest(case=label):
                    with self.assertRaises(EngineError) as ctx_plan:
                        save_plan(ws, "run_v2_review", bad_plan)
                    self.assertEqual(ctx_plan.exception.code, "INVALID_PLAN")

            # Also confirm_plan rejects tampered confirmed quantitative / matrix plan on disk
            consistent_plan = {
                "plan_schema_version": "1.0",
                "title": "Consistent Quant + Matrix Plan",
                "out_of_scope": ["Raw transaction dumps"],
                "slides": [
                    {
                        "slide_id": "p01",
                        "seq": 1,
                        "title": "Q4 Revenue Reached 84M USD",
                        "data_class": "quantitative",
                        "fact_ids": ["rev_q4"],
                        "evidence_refs": [base_ref],
                    },
                    {
                        "slide_id": "p02",
                        "seq": 2,
                        "title": "Option B Dominates TCO & Delivery",
                        "pattern_id": "P04_option_matrix",
                        "row_axis": "Strategic Option",
                        "column_axis": "Decision Dimension",
                        "claim_served": "Option B lowers 3-year TCO while meeting Q4 SLA.",
                        "row_granularity": "One mutually exclusive option per row",
                        "fact_ids": ["rev_q4"],
                        "evidence_refs": [base_ref],
                    },
                ],
            }
            saved = save_plan(ws, "run_v2_review", consistent_plan)
            self.assertTrue(saved["ok"])
            self.assertEqual(saved["slide_count"], 2)
            confirmed = confirm_plan(ws, "run_v2_review")
            self.assertTrue(confirmed["ok"])
            self.assertEqual(confirmed["slide_count"], 2)

            # Tampering storyline_plan.json to remove axis field fails confirm_plan with INVALID_PLAN
            plan_path = rdir / "storyline_plan.json"
            tampered_doc = json.loads(plan_path.read_text(encoding="utf-8"))
            del tampered_doc["slides"][1]["row_granularity"]
            plan_path.write_text(json.dumps(tampered_doc), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_tamper_confirm:
                confirm_plan(ws, "run_v2_review")
            self.assertEqual(ctx_tamper_confirm.exception.code, "INVALID_PLAN")

    def test_12_roundtrip_receipt_atomic_qa_sorting_and_render_preview(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)

            # 12a. slide_svg_sort_key numeric sorting
            unsorted_names = [Path("slide_10.svg"), Path("slide_100.svg"), Path("slide_11.svg")]
            sorted_names = [p.name for p in sorted(unsorted_names, key=slide_svg_sort_key)]
            self.assertEqual(sorted_names, ["slide_10.svg", "slide_11.svg", "slide_100.svg"])

            # 12b. roundtrip_patch commits atomically with qa_passed=True, qa_report matching export_sha256,
            # roundtrip_receipt recorded, and CLI qa-lint --stage pre passes in pptx_roundtrip mode
            rdir, _, _ = self._setup_two_slide_run(ws, "run_v2_rt", confirm=True)
            built = build_pptx(ws, "run_v2_rt")
            src_pptx = Path(built["output_pptx"])
            unpacked = unpack_roundtrip(ws, "run_v2_rt", source_pptx=src_pptx)
            rt_s2 = Path(unpacked["slides"][1]).read_text(encoding="utf-8")
            patch_svg = ws / "rt_v2_patch.svg"
            patch_svg.write_text(rt_s2.replace("Slide Two: Detail", "Slide Two: V2"), encoding="utf-8")

            res_rt = apply_review_patch(
                ws,
                "run_v2_rt",
                [{"slide_number": 2, "svg_path": str(patch_svg)}],
                caller_op_id="op-rt-idemp",
                mode="roundtrip_patch",
                source_pptx=src_pptx,
            )
            self.assertTrue(res_rt["ok"])
            self.assertEqual(res_rt["rework_round"], 1)
            self.assertIn("roundtrip_receipt", res_rt)

            state_after = load_run_state(rdir)
            self.assertTrue(state_after["qa_passed"])
            self.assertEqual(state_after["authoritative_mode"], "pptx_roundtrip")
            qa_report = json.loads((rdir / "qa_report.json").read_text(encoding="utf-8"))
            self.assertEqual(qa_report["status"], "PASS")
            self.assertEqual(qa_report["export_sha256"], res_rt["export_sha256"])
            bm_doc = json.loads((rdir / "build_manifest.json").read_text(encoding="utf-8"))
            self.assertEqual(bm_doc["roundtrip_receipt"], res_rt["roundtrip_receipt"])

            # qa-lint --stage pre CLI in pptx_roundtrip mode scans active_roundtrip_dir/authoring-svg-flat without 6 zones
            p_cli_pre = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "ppt_expert_engine.cli",
                    "--host-workspace",
                    str(ws),
                    "qa-lint",
                    "--stage",
                    "pre",
                    "--workspace",
                    str(ws),
                    "--run-id",
                    "run_v2_rt",
                ],
                cwd=PROJECT_ROOT,
                capture_output=True,
                text=True,
            )
            self.assertEqual(p_cli_pre.returncode, 0, msg=f"qa-lint pre failed: {p_cli_pre.stdout}\n{p_cli_pre.stderr}")
            cli_pre_json = json.loads(p_cli_pre.stdout)
            self.assertTrue(cli_pre_json["ok"])
            self.assertEqual(cli_pre_json["stage"], "pre")

            # 12c. Same caller_op_id with identical file contents succeeds; different file contents raises IDEMPOTENCY_CONFLICT
            res_rt_retry = apply_review_patch(
                ws,
                "run_v2_rt",
                [{"slide_number": 2, "svg_path": str(patch_svg)}],
                caller_op_id="op-rt-idemp",
                mode="roundtrip_patch",
                source_pptx=src_pptx,
            )
            self.assertEqual(res_rt_retry, res_rt)

            patch_svg.write_text(rt_s2.replace("Slide Two: Detail", "Slide Two: Mutated Same Path"), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_idemp_diff:
                apply_review_patch(
                    ws,
                    "run_v2_rt",
                    [{"slide_number": 2, "svg_path": str(patch_svg)}],
                    caller_op_id="op-rt-idemp",
                    mode="roundtrip_patch",
                    source_pptx=src_pptx,
                )
            self.assertEqual(ctx_idemp_diff.exception.code, "IDEMPOTENCY_CONFLICT")

            # 12d. parse_roundtrip_receipt rejects unexpected rebuild on untargeted slide,
            # and rollback on receipt/QA failure leaves active export, build_manifest, qa_report, and run_state unchanged
            fake_proj = ws / "fake_rt_proj"
            (fake_proj / "validation").mkdir(parents=True)
            (fake_proj / "validation" / "deck.report.json").write_text(
                json.dumps(
                    {
                        "source": {
                            "authoring_roundtrip": {
                                "export_summary": {"passthrough": 1, "cloned_passthrough": 0, "patched": 0, "rebuilt": 1, "output_pages": 2},
                                "source_slide_passthrough": {
                                    "slides": [
                                        {"slide_number": 1, "outcome": "rebuilt"},
                                        {"slide_number": 2, "outcome": "passthrough"},
                                    ]
                                },
                            }
                        }
                    }
                ),
                encoding="utf-8",
            )
            with self.assertRaises(EngineError) as ctx_unexp_rt:
                parse_roundtrip_receipt(fake_proj, "deck", expected_slide_count=2, target_slide_numbers={2})
            self.assertEqual(ctx_unexp_rt.exception.code, "ROUNDTRIP_UNEXPECTED_REBUILD")

            # Also verify real upstream integer-list schema (`slides: [2]`, `rebuilt: 1`) catches untargeted slide 1 rebuild
            (fake_proj / "validation" / "deck_int.report.json").write_text(
                json.dumps(
                    {
                        "source": {
                            "authoring_roundtrip": {
                                "export_summary": {"passthrough": 1, "cloned_passthrough": 0, "patched": 0, "rebuilt": 1, "output_pages": 2},
                                "source_slide_passthrough": {"slides": [2]},
                            }
                        }
                    }
                ),
                encoding="utf-8",
            )
            with self.assertRaises(EngineError) as ctx_unexp_int:
                parse_roundtrip_receipt(fake_proj, "deck_int", expected_slide_count=2, target_slide_numbers={2})
            self.assertEqual(ctx_unexp_int.exception.code, "ROUNDTRIP_UNEXPECTED_REBUILD")

            active_export = Path(res_rt["output_pptx"])
            bm_path = rdir / "build_manifest.json"
            qa_path = rdir / "qa_report.json"
            state_path = rdir / "run_state.json"

            snap_export = active_export.read_bytes()
            snap_bm = bm_path.read_bytes()
            snap_qa = qa_path.read_bytes()
            snap_state = state_path.read_bytes()

            unpacked2 = unpack_roundtrip(ws, "run_v2_rt", source_pptx=active_export)
            patch_r2_svg = ws / "rt_v2_patch_r2.svg"
            patch_r2_svg.write_text(
                Path(unpacked2["slides"][1]).read_text(encoding="utf-8").replace("Slide Two: V2", "Slide Two: R2"),
                encoding="utf-8",
            )

            with mock.patch(
                "ppt_expert_engine.patcher.parse_roundtrip_receipt",
                side_effect=EngineError("ROUNDTRIP_UNEXPECTED_REBUILD", "Untargeted slide 1 rebuilt"),
            ):
                with self.assertRaises(EngineError) as ctx_rt_rb1:
                    apply_review_patch(
                        ws,
                        "run_v2_rt",
                        [{"slide_number": 2, "svg_path": str(patch_r2_svg)}],
                        mode="roundtrip_patch",
                        source_pptx=active_export,
                    )
                self.assertEqual(ctx_rt_rb1.exception.code, "ROUNDTRIP_UNEXPECTED_REBUILD")

            self.assertEqual(active_export.read_bytes(), snap_export)
            self.assertEqual(bm_path.read_bytes(), snap_bm)
            self.assertEqual(qa_path.read_bytes(), snap_qa)
            self.assertEqual(state_path.read_bytes(), snap_state)
            self.assertFalse((rdir / "exports" / "run_v2_rt_patched_r2.pptx").exists())

            with mock.patch(
                "ppt_expert_engine.patcher.run_qa_gate",
                side_effect=EngineError("QA_GATE_BLOCKED", "Simulated candidate QA failure"),
            ):
                with self.assertRaises(EngineError) as ctx_rt_rb2:
                    apply_review_patch(
                        ws,
                        "run_v2_rt",
                        [{"slide_number": 2, "svg_path": str(patch_r2_svg)}],
                        mode="roundtrip_patch",
                        source_pptx=active_export,
                    )
                self.assertEqual(ctx_rt_rb2.exception.code, "QA_GATE_BLOCKED")

            self.assertEqual(active_export.read_bytes(), snap_export)
            self.assertEqual(bm_path.read_bytes(), snap_bm)
            self.assertEqual(qa_path.read_bytes(), snap_qa)
            self.assertEqual(state_path.read_bytes(), snap_state)
            self.assertEqual(load_run_state(rdir)["rework_round"], 1)
            self.assertTrue(load_run_state(rdir)["qa_passed"])
            self.assertFalse((rdir / "exports" / "run_v2_rt_patched_r2.pptx").exists())

            # 12e. lint_pre_svgs: NaN bounds -> INVALID_ZONE_BOUNDS, 18pt tspan overflow -> TEXT_HEADROOM_OVERFLOW, missing zone -> ZONE_6_MISSING
            contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))
            pre_edge_svg = ws / "pre_edge_v2.svg"
            pre_edge_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <g id="zone_nav_bar" data-pptx-bounds="80,NaN,1200,28">
    <text x="80" y="48" font-size="14" fill="#4A5568">SECTION 01</text>
  </g>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76">
    <text x="80" y="102" font-size="30" font-weight="bold" fill="#1A202C">Valid Title</text>
  </g>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34">
    <text x="80" y="168" font-size="16" fill="#4A5568">Scope: Edge Check</text>
  </g>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <g id="narrow_card" data-pptx-bounds="80,220,150,80">
      <rect x="80" y="220" width="150" height="80" fill="#FFFFFF" />
      <text x="85" y="260" font-size="18pt" fill="#1A202C"><tspan x="85">Overflowing 18pt tspan text</tspan></text>
    </g>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38">
    <text x="80" y="1040" font-size="13" fill="#4A5568">Source: Edge Suite</text>
  </g>
</svg>
""",
                encoding="utf-8",
            )
            edge_res = lint_pre_svgs([pre_edge_svg], contract, run_vendor_checker=False, require_6zones=True)
            self.assertFalse(edge_res["ok"])
            edge_rules = {f["rule_id"] for f in edge_res["findings"]}
            self.assertIn("INVALID_ZONE_BOUNDS", edge_rules)
            self.assertIn("TEXT_HEADROOM_OVERFLOW", edge_rules)
            self.assertIn("ZONE_6_MISSING", edge_rules)

            # Same-line consecutive <tspan> accumulation overflow test (100px box, two short tspans totaling > 100px)
            multi_tspan_svg = ws / "multi_tspan_v2.svg"
            multi_tspan_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28"/>
  <g id="zone_status_badge" data-pptx-bounds="1620,28,220,30"/>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76"/>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34"/>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <g id="narrow_multi_tspan" data-pptx-bounds="80,220,100,80">
      <rect x="80" y="220" width="100" height="80" fill="#FFFFFF"/>
      <text x="85" y="260" font-size="18pt" fill="#1A202C"><tspan>一二三</tspan><tspan>四五六</tspan></text>
    </g>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38"/>
</svg>
""",
                encoding="utf-8",
            )
            mt_res = lint_pre_svgs([multi_tspan_svg], contract, run_vendor_checker=False)
            self.assertIn("TEXT_HEADROOM_OVERFLOW", {f["rule_id"] for f in mt_res["findings"]})

            # Adjacent <tspan> without artificial space fits 83px box (80.28px <= 83px < 85.66px), and white second <tspan> fails contrast
            multi_tspan_ok_and_contrast_svg = ws / "multi_tspan_contrast_v2.svg"
            multi_tspan_ok_and_contrast_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28"/>
  <g id="zone_status_badge" data-pptx-bounds="1620,28,220,30"/>
  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76"/>
  <g id="zone_subtitle_scope" data-pptx-bounds="80,146,1760,34"/>
  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">
    <g id="fit_multi_tspan" data-pptx-bounds="80,220,83,80">
      <rect x="80" y="220" width="83" height="80" fill="#FFFFFF"/>
      <text x="80" y="260" font-size="16" fill="#1A202C"><tspan>ABCD</tspan><tspan fill="#FFFFFF">EFGH</tspan></text>
    </g>
  </g>
  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38"/>
</svg>
""",
                encoding="utf-8",
            )
            mt2_res = lint_pre_svgs([multi_tspan_ok_and_contrast_svg], contract, run_vendor_checker=False)
            mt2_rules = {f["rule_id"] for f in mt2_res["findings"]}
            self.assertNotIn("TEXT_HEADROOM_OVERFLOW", mt2_rules)
            self.assertIn("WCAG_CONTRAST_FAIL", mt2_rules)

            # Verify unpack_roundtrip returns 100+ slides in numeric order
            def _fake_unpack_100(script_name: str, args_list: list[str], **kwargs: Any) -> Any:
                out_idx = args_list.index("-o") + 1
                out_dir = Path(args_list[out_idx]) / "authoring-svg-flat"
                out_dir.mkdir(parents=True, exist_ok=True)
                for n in (1, 10, 11, 100):
                    (out_dir / f"slide_{n:02d}.svg").write_text("<svg/>", encoding="utf-8")
                return mock.Mock(returncode=0, stdout="", stderr="")

            with mock.patch("ppt_expert_engine.patcher.run_ppt_master_script", side_effect=_fake_unpack_100):
                u100 = unpack_roundtrip(ws, "run_v2_rt", source_pptx=active_export)
            self.assertEqual([Path(p).name for p in u100["slides"]], ["slide_01.svg", "slide_10.svg", "slide_11.svg", "slide_100.svg"])

            # 12f. render_pptx_preview returns SKIPPED_NO_RENDERER when soffice is absent, and rejects .pptm / traversal
            with mock.patch("shutil.which", return_value=None):
                preview_res = render_pptx_preview(active_export, ws)
            self.assertTrue(preview_res["ok"])
            self.assertEqual(preview_res["status"], "SKIPPED_NO_RENDERER")
            self.assertFalse(preview_res["visual_verified"])
            self.assertEqual(preview_res["export_sha256"], _sha256_file(active_export))

            pptm_path = ws / "bad_preview.pptm"
            pptm_path.write_bytes(active_export.read_bytes())
            with self.assertRaises(EngineError) as ctx_pptm:
                render_pptx_preview(pptm_path, ws)
            self.assertEqual(ctx_pptm.exception.code, "UNSUPPORTED_MACRO_FORMAT")

            with self.assertRaises(EngineError) as ctx_trav:
                render_pptx_preview("../escape.pptx", ws)
            self.assertEqual(ctx_trav.exception.code, "INVALID_PATH")

    def test_13_archive_check_payload_ascii_skill_parity_and_step_rejections(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            tmp_repo = ws / "repo_copy"
            (tmp_repo / ".dsh" / "skills" / "ppt-expert").mkdir(parents=True)
            (tmp_repo / "plugins" / "ppt-expert" / "skills" / "ppt-expert").mkdir(parents=True)
            shutil.copy2(
                PROJECT_ROOT / ".dsh" / "skills" / "ppt-expert" / "SKILL.md",
                tmp_repo / ".dsh" / "skills" / "ppt-expert" / "SKILL.md",
            )
            shutil.copy2(
                PROJECT_ROOT / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md",
                tmp_repo / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md",
            )
            shutil.copytree(PROJECT_ROOT / "templates" / "corp-default", tmp_repo / "templates" / "corp-default")
            (tmp_repo / "third_party" / "ppt-master" / "skills" / "ppt-master").mkdir(parents=True)
            (tmp_repo / "third_party" / "ppt-master" / "skills" / "ppt-master" / "SKILL.md").write_text(
                "ppt-master stub\n", encoding="utf-8"
            )
            (tmp_repo / "ppt_expert_engine").mkdir(parents=True)
            (tmp_repo / "ppt_expert_engine" / "__init__.py").write_text("", encoding="utf-8")

            digest = compute_tree_digest(tmp_repo)
            base_report = {
                "schema": "openspec-gate-report-v1",
                "run_id": "gate-v2-test",
                "head": "abc1234",
                "tree_digest": digest,
                "status": "PASS",
                "steps": [{"name": step, "status": "PASS", "returncode": 0} for step in REQUIRED_GATE_STEPS],
                "scenarios": {sc: "PASS" for sc in SCENARIO_EVIDENCE_MAP},
                "scenario_evidence": {
                    sc: {"status": "PASS", "test": tref} for sc, tref in SCENARIO_EVIDENCE_MAP.items()
                },
            }
            rpt_path = ws / "report.json"
            rpt_path.write_text(json.dumps(base_report), encoding="utf-8")

            ok, errs = archive_check.verify_gate_report(
                rpt_path,
                expected_digest=digest,
                require_committed=True,
                expected_head="abc1234",
                repo_root=tmp_repo,
            )
            self.assertTrue(ok, f"Baseline tmp_repo report should pass: {errs}")

            # 13a. Missing required gate step (only python_unittest) rejected
            missing_step_rpt = ws / "missing_step.json"
            missing_step_rpt.write_text(
                json.dumps({**base_report, "steps": [{"name": "python_unittest", "status": "PASS", "returncode": 0}]}),
                encoding="utf-8",
            )
            ok_ms, errs_ms = archive_check.verify_gate_report(
                missing_step_rpt,
                expected_digest=digest,
                require_committed=True,
                expected_head="abc1234",
                repo_root=tmp_repo,
            )
            self.assertFalse(ok_ms)
            self.assertTrue(any("missing required passing steps" in e for e in errs_ms), errs_ms)

            # 13b. head != expected_head rejected when require_committed=True
            bad_head_rpt = ws / "bad_head.json"
            bad_head_rpt.write_text(json.dumps({**base_report, "head": "fff9999"}), encoding="utf-8")
            ok_hd, errs_hd = archive_check.verify_gate_report(
                bad_head_rpt,
                expected_digest=digest,
                require_committed=True,
                expected_head="abc1234",
                repo_root=tmp_repo,
            )
            self.assertFalse(ok_hd)
            self.assertTrue(any("head mismatch" in e for e in errs_hd), errs_hd)

            # 13c. compute_tree_digest ignores __pycache__, changes when templates/** or third_party/ppt-master/** changes
            pycache_dir = tmp_repo / "ppt_expert_engine" / "__pycache__"
            pycache_dir.mkdir(exist_ok=True)
            (pycache_dir / "junk.cpython-312.pyc").write_bytes(b"\x00\x01\x02")
            self.assertEqual(compute_tree_digest(tmp_repo), digest)

            tpl_probe = tmp_repo / "templates" / "corp-default" / "extra.txt"
            tpl_probe.write_text("changed\n", encoding="utf-8")
            digest_after_tpl = compute_tree_digest(tmp_repo)
            self.assertNotEqual(digest_after_tpl, digest)
            tpl_probe.unlink()
            self.assertEqual(compute_tree_digest(tmp_repo), digest)

            vendor_probe = tmp_repo / "third_party" / "ppt-master" / "skills" / "ppt-master" / "SKILL.md"
            vendor_probe.write_text("ppt-master modified\n", encoding="utf-8")
            self.assertNotEqual(compute_tree_digest(tmp_repo), digest)
            vendor_probe.write_text("ppt-master stub\n", encoding="utf-8")
            self.assertEqual(compute_tree_digest(tmp_repo), digest)

            # 13d. Non-ASCII file under templates/ rejected by verify_gate_report
            non_ascii_tpl = tmp_repo / "templates" / "中文模板.txt"
            non_ascii_tpl.write_text("bad payload path\n", encoding="utf-8")
            digest_with_na = compute_tree_digest(tmp_repo)
            rpt_na = ws / "report_na.json"
            rpt_na.write_text(json.dumps({**base_report, "tree_digest": digest_with_na}), encoding="utf-8")
            ok_na, errs_na = archive_check.verify_gate_report(
                rpt_na,
                expected_digest=digest_with_na,
                require_committed=True,
                expected_head="abc1234",
                repo_root=tmp_repo,
            )
            self.assertFalse(ok_na)
            self.assertTrue(any("non-ASCII" in e for e in errs_na), errs_na)
            non_ascii_tpl.unlink()

            # 13e. SKILL.md mismatch rejected by verify_gate_report
            plugin_skill = tmp_repo / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md"
            plugin_skill.write_text(plugin_skill.read_text(encoding="utf-8") + "\n# drift\n", encoding="utf-8")
            ok_sk, errs_sk = archive_check.verify_gate_report(
                rpt_path,
                expected_digest=digest,
                require_committed=True,
                expected_head="abc1234",
                repo_root=tmp_repo,
            )
            self.assertFalse(ok_sk)
            self.assertTrue(any("SKILL.md mismatch" in e for e in errs_sk), errs_sk)

            # 13f. Chinese user workspace / input PPTX path is NOT rejected by run_dir_for / resolve_contained_path
            cn_ws = ws / "中文工作区" / "客户汇报"
            cn_ws.mkdir(parents=True)
            cn_pptx = cn_ws / "季度总结.pptx"
            cn_pptx.write_bytes(Path(built_src := (PROJECT_ROOT / "templates" / "corp-default" / "clean_template.pptx")).read_bytes())
            self.assertTrue(built_src.is_file())
            cn_rdir = run_dir_for(cn_ws, "run_cn_ok")
            self.assertTrue(cn_rdir.parent.is_dir())
            resolved_cn = resolve_contained_path(cn_pptx, [cn_ws])
            self.assertEqual(resolved_cn.name, "季度总结.pptx")
            validate_pptx_archive(resolved_cn)
            init_cn = init_run(cn_ws, "run_cn_ok", fact_gate="legacy_exempt")
            self.assertTrue(init_cn["ok"])

    @staticmethod
    def _passing_gates() -> dict[str, str]:
        return {f"G{i}": "PASS" for i in range(1, 7)}

    @staticmethod
    def _passing_passes() -> dict[str, str]:
        return {
            "pass_1_headline_readthrough": "PASS",
            "pass_2_title_masked_penetration": "PASS",
            "pass_3_data_tie_out_audit": "PASS",
            "pass_4_three_sec_squint_grayscale": "PASS",
            "pass_5_pdf_flip_6zone_stability": "PASS",
        }

    @staticmethod
    def _snapshot_tree(root_dir: Path) -> dict[str, tuple[int, str]]:
        snap: dict[str, tuple[int, str]] = {}
        for p in sorted(root_dir.rglob("*")):
            if p.is_file():
                rel = str(p.relative_to(root_dir))
                st = p.stat()
                snap[rel] = (st.st_mtime_ns, _sha256_file(p))
        return snap

    @contextmanager
    def _pillow_renderer(self, backend_id: str = "pillow_mock") -> Iterator[str]:
        class _PillowSlideRenderer:
            def __init__(self, bid: str) -> None:
                self.backend_id = bid
                self.fidelity_tier = "mock_pillow"

            def probe(self) -> dict[str, Any] | None:
                return {"backend_id": self.backend_id, "fidelity_tier": self.fidelity_tier}

            def render(
                self,
                pptx_path: Path,
                work_dir: Path,
                dpi: int = 150,
                timeout_sec: int = 120,
            ) -> list[Path]:
                work_dir.mkdir(parents=True, exist_ok=True)
                for stale in work_dir.glob("slide-*.png"):
                    stale.unlink(missing_ok=True)
                prs = Presentation(str(pptx_path))
                out_paths: list[Path] = []
                def _collect_texts(shapes: Any) -> list[str]:
                    collected: list[str] = []
                    for shape in shapes:
                        if getattr(shape, "has_text_frame", False):
                            collected.append(shape.text_frame.text)
                        if hasattr(shape, "shapes"):
                            collected.extend(_collect_texts(shape.shapes))
                    return collected

                for idx, slide in enumerate(prs.slides, start=1):
                    texts = _collect_texts(slide.shapes)
                    digest = hashlib.sha256("\n".join(texts).encode("utf-8")).hexdigest()
                    img = Image.new("RGB", (640, 360), (255, 255, 255))
                    draw = ImageDraw.Draw(img)
                    r = int(digest[0:2], 16)
                    g = int(digest[2:4], 16)
                    b = int(digest[4:6], 16)
                    draw.rectangle([24, 24, 616, 96], fill=(r, g, b))
                    draw.rectangle([24, 120, 616, 336], outline=(26, 32, 44), width=3)
                    draw.text((40, 48), f"S{idx}:{digest[:16]}", fill=(255, 255, 255))
                    out_p = work_dir / f"slide-{idx}.png"
                    img.save(out_p, format="PNG")
                    out_paths.append(out_p)
                return out_paths

        renderer = _PillowSlideRenderer(backend_id)
        self.assertIsInstance(renderer, RendererBackend)
        register_renderer(renderer)
        try:
            yield backend_id
        finally:
            _RENDERER_REGISTRY.pop(backend_id, None)

    def test_14_render_preview_required_timeout_cjk_and_diff(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            cjk_ws = ws / "中文工作区" / "项目报告"
            cjk_ws.mkdir(parents=True)

            # T-01a: Without renderer: --run-id --required writes UNVERIFIED and raises/exits RENDERER_UNAVAILABLE;
            # standalone --pptx without --required/--run-id returns SKIPPED_NO_RENDERER.
            rdir, _, svg2 = self._setup_two_slide_run(cjk_ws, "run_render_cjk", confirm=True)
            built = build_pptx(cjk_ws, "run_render_cjk")
            run_qa_gate(cjk_ws, "run_render_cjk")
            export_pptx = Path(built["output_pptx"])

            with mock.patch("ppt_expert_engine.render_preview.resolve_renderer", return_value=None):
                with self.assertRaises(EngineError) as ctx_req:
                    render_pptx_preview(None, cjk_ws, run_id="run_render_cjk", required=True)
                self.assertEqual(ctx_req.exception.code, "RENDERER_UNAVAILABLE")

            unverified_ptr = json.loads((rdir / "render_report.json").read_text(encoding="utf-8"))
            self.assertEqual(unverified_ptr["status"], "UNVERIFIED")
            self.assertFalse(unverified_ptr["delivery_eligible"])
            self.assertFalse(unverified_ptr["visual_verified"])
            unverified_archived = list((rdir / ".review" / "renders").glob("*_unverified/render_report.json"))
            self.assertGreaterEqual(len(unverified_archived), 1)
            self.assertEqual(
                json.loads(unverified_archived[0].read_text(encoding="utf-8"))["status"],
                "UNVERIFIED",
            )

            # CLI --required --backend missing_backend also fails closed with exit 2 and RENDERER_UNAVAILABLE
            p_cli_unavail = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "ppt_expert_engine.cli",
                    "--host-workspace",
                    str(cjk_ws),
                    "render-preview",
                    "--workspace",
                    str(cjk_ws),
                    "--run-id",
                    "run_render_cjk",
                    "--required",
                    "--backend",
                    "nonexistent_backend",
                ],
                cwd=PROJECT_ROOT,
                capture_output=True,
                text=True,
            )
            self.assertEqual(p_cli_unavail.returncode, 2)
            cli_unavail_json = json.loads(p_cli_unavail.stdout)
            self.assertFalse(cli_unavail_json["ok"])
            self.assertEqual(cli_unavail_json["error_code"], "RENDERER_UNAVAILABLE")

            # Standalone --pptx without --required/--run-id returns SKIPPED_NO_RENDERER
            cjk_standalone_pptx = cjk_ws / "季度汇报.pptx"
            shutil.copy2(export_pptx, cjk_standalone_pptx)
            with mock.patch("ppt_expert_engine.render_preview.resolve_renderer", return_value=None):
                standalone_skip = render_pptx_preview(cjk_standalone_pptx, cjk_ws)
            self.assertTrue(standalone_skip["ok"])
            self.assertEqual(standalone_skip["status"], "SKIPPED_NO_RENDERER")
            self.assertFalse(standalone_skip["delivery_eligible"])

            # T-01b: Process-group timeout kill on LibreOfficeRenderer
            fake_proc = mock.MagicMock()
            fake_proc.pid = 42424
            fake_proc.communicate.side_effect = [
                subprocess.TimeoutExpired(cmd="soffice", timeout=1),
                ("", ""),
            ]
            lo_renderer = LibreOfficeRenderer()
            with (
                mock.patch.object(
                    lo_renderer,
                    "probe",
                    return_value={"backend_id": "libreoffice", "fidelity_tier": "open_office", "soffice": "soffice", "pdftoppm": "pdftoppm"},
                ),
                mock.patch("ppt_expert_engine.render_preview.subprocess.Popen", return_value=fake_proc) as m_popen,
                mock.patch("ppt_expert_engine.render_preview.os.killpg") as m_killpg,
            ):
                with self.assertRaises(EngineError) as ctx_timeout:
                    lo_renderer.render(cjk_standalone_pptx, ws / "lo_timeout_out", timeout_sec=1)
                self.assertEqual(ctx_timeout.exception.code, "RENDER_PREVIEW_FAILED")
                self.assertIn("timed out", ctx_timeout.exception.message)
                self.assertTrue(m_popen.call_args.kwargs.get("start_new_session"))
                m_killpg.assert_called_once_with(42424, signal.SIGKILL)

            # T-02a: LibreOfficeRenderer CJK path ASCII copy, stale PNG cleanup, and slide-10 numeric ordering
            lo_work = ws / "lo_cjk_work"
            lo_work.mkdir(parents=True)
            stale_png = lo_work / "slide-999.png"
            stale_png.write_bytes(b"stale")
            observed_cmds: list[list[str]] = []

            def _fake_run_with_timeout(cmd: list[str], *, timeout_sec: int, label: str) -> subprocess.CompletedProcess[str]:
                observed_cmds.append(cmd)
                if "soffice" in cmd[0]:
                    # Source PPTX copied to pure ASCII temp path before soffice runs
                    self.assertTrue(cmd[-1].isascii(), f"Expected ASCII temp pptx path, got {cmd[-1]}")
                    self.assertTrue(Path(cmd[-1]).is_file())
                    out_dir = Path(cmd[cmd.index("--outdir") + 1])
                    (out_dir / "deck.pdf").write_bytes(b"%PDF-1.4\n%fake timestamp 2026-12-16\n")
                else:
                    # Emit 10 slides including slide-10.png to verify numeric sorting; stale-999 must already be removed
                    self.assertFalse(stale_png.exists())
                    for i in range(1, 11):
                        im = Image.new("RGB", (160, 90), (255, 255, 255))
                        im.save(lo_work / f"slide-{i}.png", format="PNG")
                return subprocess.CompletedProcess(cmd, 0, "", "")

            with (
                mock.patch.object(
                    lo_renderer,
                    "probe",
                    return_value={"backend_id": "libreoffice", "fidelity_tier": "open_office", "soffice": "soffice", "pdftoppm": "pdftoppm"},
                ),
                mock.patch("ppt_expert_engine.render_preview._run_with_timeout", side_effect=_fake_run_with_timeout),
            ):
                lo_pngs = lo_renderer.render(cjk_standalone_pptx, lo_work)
            self.assertEqual([p.name for p in lo_pngs], [f"slide-{i}.png" for i in range(1, 11)])
            self.assertEqual(len(observed_cmds), 2)

            # T-02b: Deterministic Pillow RendererBackend, immutable archive, stable render_sha256,
            # page_count / dimensions / blank_suspect / paginated contact sheet / diff_render_pages
            with self._pillow_renderer("pillow_mock"):
                r1 = render_pptx_preview(
                    None,
                    cjk_ws,
                    run_id="run_render_cjk",
                    required=True,
                    contact_sheet=True,
                    backend="pillow_mock",
                )
                r2 = render_pptx_preview(
                    None,
                    cjk_ws,
                    run_id="run_render_cjk",
                    required=True,
                    contact_sheet=True,
                    backend="pillow_mock",
                )
                self.assertEqual(r1["status"], "RENDERED")
                self.assertTrue(r1["visual_verified"])
                self.assertTrue(r1["delivery_eligible"])
                self.assertEqual(r1["render_sha256"], r2["render_sha256"])
                self.assertNotEqual(r1["render_id"], r2["render_id"])
                self.assertTrue((Path(r1["output_dir"]) / "render_report.json").is_file())
                self.assertTrue((Path(r2["output_dir"]) / "render_report.json").is_file())
                self.assertEqual(len(r1["contact_sheets"]), 1)
                self.assertTrue(Path(r1["contact_sheets"][0]["path"]).name == "contact-sheet.png")
                self.assertTrue(all(p["blank_suspect"] is False for p in r1["pages"]))

                # check_page_count & check_dimensions_and_aspect & advisory blank_suspect
                png_list = [Path(p["path"]) for p in r1["pages"]]
                self.assertTrue(check_page_count(png_list, 2)["ok"])
                with self.assertRaises(EngineError) as ctx_cnt:
                    check_page_count(png_list, 3)
                self.assertEqual(ctx_cnt.exception.code, "RENDER_PAGE_COUNT_MISMATCH")

                dim_ok = check_dimensions_and_aspect(png_list, expected_aspect=16.0 / 9.0)
                self.assertEqual(len(dim_ok), 2)
                blank_png = ws / "blank_advisory.png"
                Image.new("RGB", (640, 360), (255, 255, 255)).save(blank_png, format="PNG")
                dim_blank = check_dimensions_and_aspect([blank_png], expected_aspect=16.0 / 9.0)
                self.assertTrue(dim_blank[0]["blank_suspect"])

                wrong_aspect_png = ws / "square_bad.png"
                Image.new("RGB", (400, 400), (255, 255, 255)).save(wrong_aspect_png, format="PNG")
                with self.assertRaises(EngineError) as ctx_asp:
                    check_dimensions_and_aspect([wrong_aspect_png], expected_aspect=16.0 / 9.0)
                self.assertEqual(ctx_asp.exception.code, "RENDER_ASPECT_MISMATCH")

                # Paginated contact sheet (17 slides -> 2 sheets: 16 + 1)
                many_pngs: list[Path] = []
                many_dir = ws / "many_slides"
                many_dir.mkdir(parents=True)
                for idx in range(1, 18):
                    p = many_dir / f"slide-{idx}.png"
                    Image.new("RGB", (320, 180), (idx * 10, 80, 140)).save(p, format="PNG")
                    many_pngs.append(p)
                sheets = build_contact_sheet(many_pngs, ws / "sheets_out")
                self.assertEqual(len(sheets), 2)
                self.assertEqual(Path(sheets[0]["path"]).name, "contact-sheet-01.png")
                self.assertEqual(len(sheets[0]["page_ids"]), 16)
                self.assertEqual(Path(sheets[1]["path"]).name, "contact-sheet-02.png")
                self.assertEqual(len(sheets[1]["page_ids"]), 1)

                # Modify 1 slide (p02), rebuild + QA + re-render -> diff_render_pages detects changed vs unchanged
                svg2_updated = cjk_ws / "src_p02_updated.svg"
                svg2_updated.write_text(_valid_shape_svg(title="Slide Two: Visual Diff Changed"), encoding="utf-8")
                compile_slide(cjk_ws, "run_render_cjk", "p02", svg2_updated)
                build_pptx(cjk_ws, "run_render_cjk")
                run_qa_gate(cjk_ws, "run_render_cjk")
                r3 = render_pptx_preview(
                    None,
                    cjk_ws,
                    run_id="run_render_cjk",
                    required=True,
                    contact_sheet=True,
                    backend="pillow_mock",
                )
                diff = diff_render_pages(r2, r3)
                self.assertEqual(diff["changed_pages"], ["p02"])
                self.assertEqual(diff["unchanged_pages"], ["p01"])
                self.assertEqual(diff["added_pages"], [])
                self.assertEqual(diff["removed_pages"], [])

    def test_15_strict_review_evidence_carry_forward_and_oscillation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            rdir, _, _ = self._setup_two_slide_run(ws, "run_strict_rev", confirm=True)
            built = build_pptx(ws, "run_strict_rev")
            run_qa_gate(ws, "run_strict_rev")

            with self._pillow_renderer("pillow_mock"):
                rend0 = render_pptx_preview(
                    None,
                    ws,
                    run_id="run_strict_rev",
                    required=True,
                    contact_sheet=True,
                    backend="pillow_mock",
                )
                p_shas = {p["page_id"]: p["png_sha256"] for p in rend0["pages"]}
                p01_sha = p_shas["p01"]
                p02_sha = p_shas["p02"]

                # T-03a: Strict rejections (zero-write to review_report.json and .review/reviews/)
                bad_cases = [
                    (
                        "wrong_page_png_hash",
                        {
                            "is_isolated": True,
                            "overall_verdict": "NEEDS_PATCH",
                            "fatal_gates": self._passing_gates(),
                            "five_passes": self._passing_passes(),
                            "findings": [
                                {
                                    "page_id": "p01",
                                    "category": "layout",
                                    "severity": "high",
                                    "issue": "Wrong hash cited.",
                                    "decision": "accept",
                                    "reason": "Testing strict page hash binding.",
                                    "evidence": {"png_sha256": p02_sha},
                                }
                            ],
                        },
                    ),
                    (
                        "contact_sheet_for_G1",
                        {
                            "is_isolated": True,
                            "overall_verdict": "NEEDS_PATCH",
                            "fatal_gates": self._passing_gates(),
                            "five_passes": self._passing_passes(),
                            "findings": [
                                {
                                    "page_id": "p01",
                                    "category": "fact",
                                    "severity": "high",
                                    "fatal_gate": "G1",
                                    "issue": "Cited contact sheet for G1.",
                                    "decision": "accept",
                                    "reason": "Should be rejected.",
                                    "evidence": {"file": "contact-sheet.png", "png_sha256": p01_sha},
                                }
                            ],
                        },
                    ),
                    (
                        "contact_sheet_for_resolved",
                        {
                            "is_isolated": True,
                            "overall_verdict": "PASS",
                            "fatal_gates": self._passing_gates(),
                            "five_passes": self._passing_passes(),
                            "findings": [
                                {
                                    "page_id": "p01",
                                    "category": "layout",
                                    "severity": "medium",
                                    "issue": "Resolved via contact sheet.",
                                    "decision": "accept",
                                    "status": "resolved",
                                    "reason": "Should be rejected.",
                                    "evidence": f"contact-sheet.png {p01_sha}",
                                }
                            ],
                        },
                    ),
                    (
                        "g1_unknown_with_pass",
                        {
                            "is_isolated": True,
                            "overall_verdict": "PASS",
                            "fatal_gates": {**self._passing_gates(), "G1": "UNKNOWN"},
                            "five_passes": self._passing_passes(),
                            "findings": [],
                        },
                    ),
                ]
                for label, bad_payload in bad_cases:
                    with self.subTest(case=label):
                        with self.assertRaises(EngineError) as ctx_bad:
                            save_review_report(ws, "run_strict_rev", bad_payload, strict=True)
                        self.assertEqual(ctx_bad.exception.code, "INVALID_REVIEW_REPORT")
                        self.assertFalse((rdir / "review_report.json").exists())
                        self.assertEqual(load_review_history(rdir), [])

                # T-03b: Non-isolated strict PASS caps at READY_FOR_HUMAN
                non_iso_res = save_review_report(
                    ws,
                    "run_strict_rev",
                    {
                        "is_isolated": False,
                        "overall_verdict": "PASS",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "page_id": "deck",
                                "category": "logic",
                                "severity": "low",
                                "issue": "Deck flow check.",
                                "decision": "reject",
                                "status": "rejected",
                                "reason": "Confirmed intentional ordering.",
                                "evidence": {"png_sha256": p01_sha},
                            }
                        ],
                    },
                    strict=True,
                )
                self.assertTrue(non_iso_res["ok"])
                self.assertEqual(non_iso_res["max_decision"], "READY_FOR_HUMAN")
                self.assertEqual(
                    json.loads((rdir / "review_report.json").read_text(encoding="utf-8"))["review_cap"],
                    "READY_FOR_HUMAN",
                )

                # T-04a: Coverage carry_forward requires prior review history & prev_png_sha256;
                # quantitative_or_takeaway_changed triggers G1/G4 re-check.
                init_run(ws, "run_cov_fresh", fact_gate="legacy_exempt")
                save_plan(
                    ws,
                    "run_cov_fresh",
                    {
                        "plan_schema_version": "1.0",
                        "title": "Cov Fresh",
                        "out_of_scope": ["Legacy"],
                        "slides": [{"slide_id": "p01", "seq": 1, "title": "S1"}],
                    },
                )
                confirm_plan(ws, "run_cov_fresh")
                f_svg = ws / "cov_p01.svg"
                f_svg.write_text(_valid_shape_svg(), encoding="utf-8")
                compile_slide(ws, "run_cov_fresh", "p01", f_svg)
                build_pptx(ws, "run_cov_fresh")
                run_qa_gate(ws, "run_cov_fresh")
                rend_fresh = render_pptx_preview(None, ws, run_id="run_cov_fresh", required=True, backend="pillow_mock")
                fresh_p01_sha = rend_fresh["pages"][0]["png_sha256"]

                with self.assertRaises(EngineError) as ctx_no_hist:
                    save_review_report(
                        ws,
                        "run_cov_fresh",
                        {
                            "is_isolated": True,
                            "overall_verdict": "PASS",
                            "fatal_gates": self._passing_gates(),
                            "five_passes": self._passing_passes(),
                            "coverage": {
                                "reviewed_pages": [],
                                "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": fresh_p01_sha}],
                            },
                            "findings": [],
                        },
                        strict=True,
                    )
                self.assertEqual(ctx_no_hist.exception.code, "INVALID_REVIEW_REPORT")

                with self.assertRaises(EngineError) as ctx_quant_g4:
                    save_review_report(
                        ws,
                        "run_cov_fresh",
                        {
                            "is_isolated": True,
                            "overall_verdict": "NEEDS_PATCH",
                            "fatal_gates": {**self._passing_gates(), "G4": "UNKNOWN"},
                            "five_passes": self._passing_passes(),
                            "coverage": {"reviewed_pages": ["p01"], "quantitative_or_takeaway_changed": True},
                            "findings": [],
                        },
                        strict=True,
                    )
                self.assertEqual(ctx_quant_g4.exception.code, "INVALID_REVIEW_REPORT")

                # T-04b: Round 0 (archived round_001/002) unresolved high finding auto-carries forward
                # into partial Round 1 re-review without triggering oscillation_detected,
                # whereas reopened finding with recurring finding_fingerprint triggers oscillation_detected=True.
                rdir_osc, _, _ = self._setup_two_slide_run(ws, "run_osc_carry", confirm=True)
                build_pptx(ws, "run_osc_carry")
                run_qa_gate(ws, "run_osc_carry")
                rend_r0 = render_pptx_preview(None, ws, run_id="run_osc_carry", required=True, backend="pillow_mock")
                r0_shas = {p["page_id"]: p["png_sha256"] for p in rend_r0["pages"]}

                save_review_report(
                    ws,
                    "run_osc_carry",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_high_p01",
                                "finding_fingerprint": "fp_p01_high",
                                "page_id": "p01",
                                "category": "fact",
                                "severity": "high",
                                "issue": "Q4 subtotal missing footnote.",
                                "decision": "accept",
                                "reason": "Needs footnote alignment.",
                                "evidence": {"png_sha256": r0_shas["p01"]},
                            },
                            {
                                "finding_id": "f_high_p02",
                                "finding_fingerprint": "fp_p02_layout",
                                "page_id": "p02",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Card header overlaps border.",
                                "decision": "accept",
                                "reason": "Fix p02 spacing.",
                                "evidence": {"png_sha256": r0_shas["p02"]},
                            },
                        ],
                    },
                    strict=True,
                )

                # Patch p02 using f_high_p02 and re-render
                p02_fix = ws / "osc_p02_fix.svg"
                p02_fix.write_text(_valid_shape_svg(title="Slide Two: Fixed Spacing"), encoding="utf-8")
                apply_review_patch(
                    ws,
                    "run_osc_carry",
                    [{"slide_id": "p02", "svg_path": str(p02_fix)}],
                    mode="svg_patch",
                    finding_ids=["f_high_p02"],
                    base_export_sha256=rend_r0["export_sha256"],
                    origin="finding_bound",
                )
                rend_r1 = render_pptx_preview(None, ws, run_id="run_osc_carry", required=True, backend="pillow_mock")
                r1_shas = {p["page_id"]: p["png_sha256"] for p in rend_r1["pages"]}

                # Missing prev_png_sha256 in carried_forward_pages rejected
                with self.assertRaises(EngineError) as ctx_cf_hash:
                    save_review_report(
                        ws,
                        "run_osc_carry",
                        {
                            "is_isolated": True,
                            "overall_verdict": "NEEDS_PATCH",
                            "fatal_gates": self._passing_gates(),
                            "five_passes": self._passing_passes(),
                            "coverage": {
                                "reviewed_pages": ["p02"],
                                "carried_forward_pages": [{"page_id": "p01"}],
                            },
                            "findings": [],
                        },
                        strict=True,
                    )
                self.assertEqual(ctx_cf_hash.exception.code, "INVALID_REVIEW_REPORT")

                # Partial re-review only resolves f_high_p02 and omits f_high_p01 -> f_high_p01 auto-carries forward
                # and oscillation_detected stays False!
                r1_saved = save_review_report(
                    ws,
                    "run_osc_carry",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "coverage": {
                            "reviewed_pages": ["p02"],
                            "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": r0_shas["p01"]}],
                            "quantitative_or_takeaway_changed": True,
                        },
                        "findings": [
                            {
                                "finding_id": "f_high_p02",
                                "finding_fingerprint": "fp_p02_layout",
                                "page_id": "p02",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Card header overlaps border.",
                                "decision": "accept",
                                "status": "resolved",
                                "reason": "Verified fixed in p02 render.",
                                "evidence": {"png_sha256": r1_shas["p02"]},
                            }
                        ],
                    },
                    strict=True,
                )
                self.assertEqual(r1_saved["carried_forward_count"], 1)
                self.assertFalse(r1_saved["oscillation_detected"])
                r1_doc = json.loads((rdir_osc / "review_report.json").read_text(encoding="utf-8"))
                carried = [f for f in r1_doc["findings"] if f.get("finding_id") == "f_high_p01"]
                self.assertEqual(len(carried), 1)
                self.assertTrue(carried[0].get("carried_forward"))
                self.assertEqual(carried[0]["status"], "accepted")

                # Reopening previously resolved fingerprint fp_p02_layout triggers oscillation_detected == True
                r2_saved = save_review_report(
                    ws,
                    "run_osc_carry",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_high_p02_reopen",
                                "finding_fingerprint": "fp_p02_layout",
                                "page_id": "p02",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Card header overlaps border again.",
                                "decision": "accept",
                                "status": "regressed",
                                "reason": "Regressed across rounds.",
                                "evidence": {"png_sha256": r1_shas["p02"]},
                            }
                        ],
                    },
                    strict=True,
                )
                self.assertTrue(r2_saved["oscillation_detected"])
                self.assertEqual(len(load_review_history(rdir_osc)), 3)

    def test_16_readonly_delivery_gate_matrix_and_zero_write(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            rdir, _, _ = self._setup_two_slide_run(ws, "run_deliv_gate", confirm=True)
            built = build_pptx(ws, "run_deliv_gate")
            run_qa_gate(ws, "run_deliv_gate")

            def _assert_gate_zero_write(
                expected_decision: str,
                expected_milestone: str,
                *,
                also_cli: bool = False,
            ) -> dict[str, Any]:
                before = self._snapshot_tree(rdir)
                before_stage = load_run_state(rdir)["stage"]
                res = evaluate_delivery_gate(ws, "run_deliv_gate")
                self.assertEqual(res["delivery_decision"], expected_decision)
                self.assertEqual(res["evidence_milestone"], expected_milestone)
                self.assertEqual(res["ok"], expected_decision == "PASS")
                self.assertEqual(load_run_state(rdir)["stage"], before_stage)
                self.assertEqual(self._snapshot_tree(rdir), before)
                if also_cli:
                    proc = subprocess.run(
                        [
                            sys.executable,
                            "-m",
                            "ppt_expert_engine.cli",
                            "--host-workspace",
                            str(ws),
                            "delivery-gate",
                            "--workspace",
                            str(ws),
                            "--run-id",
                            "run_deliv_gate",
                        ],
                        cwd=PROJECT_ROOT,
                        capture_output=True,
                        text=True,
                    )
                    self.assertEqual(proc.returncode, 0, msg=proc.stderr)
                    cli_res = json.loads(proc.stdout)
                    self.assertEqual(cli_res["delivery_decision"], expected_decision)
                    self.assertEqual(cli_res["evidence_milestone"], expected_milestone)
                    self.assertEqual(self._snapshot_tree(rdir), before)
                return res

            # (a1) No render -> UNVERIFIED / QA_READY
            _assert_gate_zero_write("UNVERIFIED", "QA_READY", also_cli=True)

            with self._pillow_renderer("pillow_mock"):
                rend0 = render_pptx_preview(None, ws, run_id="run_deliv_gate", required=True, backend="pillow_mock")
                p01_sha = rend0["pages"][0]["png_sha256"]

                # (a2) v1 non-bound review -> UNVERIFIED / RENDERED
                save_review_report(
                    ws,
                    "run_deliv_gate",
                    {
                        "is_isolated": True,
                        "findings": [
                            {
                                "page_id": "p01",
                                "category": "layout",
                                "issue": "Minor note.",
                                "decision": "reject",
                                "reason": "Acceptable.",
                            }
                        ],
                    },
                    strict=False,
                )
                _assert_gate_zero_write("UNVERIFIED", "RENDERED")

                # (b) is_isolated=False -> READY_FOR_HUMAN / REVIEW_PASS
                save_review_report(
                    ws,
                    "run_deliv_gate",
                    {
                        "is_isolated": False,
                        "overall_verdict": "PASS",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [],
                    },
                    strict=True,
                )
                _assert_gate_zero_write("READY_FOR_HUMAN", "REVIEW_PASS")

                # (d1) Unresolved high/accept with rework_round < 2 -> NEEDS_PATCH / RENDERED
                save_review_report(
                    ws,
                    "run_deliv_gate",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_dg_high",
                                "finding_fingerprint": "fp_dg_high",
                                "page_id": "p01",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Fix p01 title margin.",
                                "decision": "accept",
                                "reason": "Actionable.",
                                "evidence": {"png_sha256": p01_sha},
                            }
                        ],
                    },
                    strict=True,
                )
                dg_np = _assert_gate_zero_write("NEEDS_PATCH", "RENDERED")
                self.assertIn("f_dg_high", dg_np["blocking_finding_ids"])

                # (c) Patch applied without re-render -> stale render_report -> UNVERIFIED / QA_READY
                p01_r1 = ws / "dg_p01_r1.svg"
                p01_r1.write_text(_valid_shape_svg(title="Slide One: Patched Round 1"), encoding="utf-8")
                apply_review_patch(
                    ws,
                    "run_deliv_gate",
                    [{"slide_id": "p01", "svg_path": str(p01_r1)}],
                    mode="svg_patch",
                    finding_ids=["f_dg_high"],
                    base_export_sha256=built["export_sha256"],
                    origin="finding_bound",
                )
                _assert_gate_zero_write("UNVERIFIED", "QA_READY")

                # Re-render after patch #1
                rend1 = render_pptx_preview(None, ws, run_id="run_deliv_gate", required=True, backend="pillow_mock")
                p01_r1_sha = rend1["pages"][0]["png_sha256"]

                # (d2) needs_user finding -> NEEDS_HUMAN / RENDERED
                save_review_report(
                    ws,
                    "run_deliv_gate",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_HUMAN",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_dg_user",
                                "page_id": "p01",
                                "category": "fact",
                                "severity": "high",
                                "issue": "Confirm external metric definition.",
                                "decision": "needs_user",
                                "reason": "Requires business owner.",
                                "evidence": {"png_sha256": p01_r1_sha},
                            }
                        ],
                    },
                    strict=True,
                )
                _assert_gate_zero_write("NEEDS_HUMAN", "RENDERED")

                # (d3) oscillation_detected -> NEEDS_HUMAN / RENDERED (reopen fp_dg_high after marking resolved)
                save_review_report(
                    ws,
                    "run_deliv_gate",
                    {
                        "is_isolated": True,
                        "overall_verdict": "PASS",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_dg_high",
                                "finding_fingerprint": "fp_dg_high",
                                "page_id": "p01",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Fix p01 title margin.",
                                "decision": "accept",
                                "status": "resolved",
                                "reason": "Resolved.",
                                "evidence": {"png_sha256": p01_r1_sha},
                            },
                            {
                                "finding_id": "f_dg_user",
                                "page_id": "p01",
                                "category": "fact",
                                "severity": "high",
                                "issue": "Confirm external metric definition.",
                                "decision": "needs_user",
                                "status": "waived",
                                "reason": "Confirmed by owner.",
                                "evidence": {"png_sha256": p01_r1_sha},
                            },
                        ],
                    },
                    strict=True,
                )
                # (e) Clean isolated strict PASS -> DELIVERABLE / PASS (also via CLI)
                _assert_gate_zero_write("PASS", "DELIVERABLE", also_cli=True)

                # Reopen resolved fingerprint -> oscillation_detected -> NEEDS_HUMAN
                save_review_report(
                    ws,
                    "run_deliv_gate",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_dg_osc",
                                "finding_fingerprint": "fp_dg_high",
                                "page_id": "p01",
                                "category": "layout",
                                "severity": "medium",
                                "issue": "Title margin regressed.",
                                "decision": "accept",
                                "status": "regressed",
                                "reason": "Oscillating.",
                                "evidence": {"png_sha256": p01_r1_sha},
                            }
                        ],
                    },
                    strict=True,
                )
                _assert_gate_zero_write("NEEDS_HUMAN", "RENDERED")

                # (d4) Separate run at rework_round == 2 with unresolved high/accept -> NEEDS_HUMAN
                self._setup_two_slide_run(ws, "run_deliv_cap", confirm=True)
                build_pptx(ws, "run_deliv_cap")
                for rnd in (1, 2):
                    psvg = ws / f"cap_p02_{rnd}.svg"
                    psvg.write_text(_valid_shape_svg(title=f"Cap Round {rnd}"), encoding="utf-8")
                    apply_review_patch(ws, "run_deliv_cap", [{"slide_id": "p02", "svg_path": str(psvg)}], mode="svg_patch")
                rend_cap = render_pptx_preview(None, ws, run_id="run_deliv_cap", required=True, backend="pillow_mock")
                save_review_report(
                    ws,
                    "run_deliv_cap",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_cap_high",
                                "page_id": "p02",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Still flawed at cap.",
                                "decision": "accept",
                                "reason": "Needs human.",
                                "evidence": {"png_sha256": rend_cap["pages"][1]["png_sha256"]},
                            }
                        ],
                    },
                    strict=True,
                )
                rdir_cap = run_dir_for(ws, "run_deliv_cap", create=False)
                before_cap = self._snapshot_tree(rdir_cap)
                dg_cap = evaluate_delivery_gate(ws, "run_deliv_cap")
                self.assertEqual(dg_cap["delivery_decision"], "NEEDS_HUMAN")
                self.assertEqual(dg_cap["evidence_milestone"], "RENDERED")
                self.assertEqual(self._snapshot_tree(rdir_cap), before_cap)

    def test_17_finding_bound_patch_rejections_and_dual_lane_rollforward_rollback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            with self._pillow_renderer("pillow_mock"):
                # T-06: Finding-bound rejections (zero side effects) + user_requested enforcement
                rdir, _, _ = self._setup_two_slide_run(ws, "run_patch_bind", confirm=True)
                built = build_pptx(ws, "run_patch_bind")
                run_qa_gate(ws, "run_patch_bind")
                rend = render_pptx_preview(None, ws, run_id="run_patch_bind", required=True, backend="pillow_mock")
                p_shas = {p["page_id"]: p["png_sha256"] for p in rend["pages"]}
                exp_sha = built["export_sha256"]

                save_review_report(
                    ws,
                    "run_patch_bind",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "findings": [
                            {
                                "finding_id": "f_acc_p01",
                                "page_id": "p01",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Fix p01.",
                                "decision": "accept",
                                "reason": "Accept.",
                                "evidence": {"png_sha256": p_shas["p01"]},
                            },
                            {
                                "finding_id": "f_rej_p02",
                                "page_id": "p02",
                                "category": "layout",
                                "severity": "high",
                                "issue": "Reject p02.",
                                "decision": "reject",
                                "reason": "Intentional.",
                                "evidence": {"png_sha256": p_shas["p02"]},
                            },
                            {
                                "finding_id": "f_deck",
                                "page_id": "deck",
                                "category": "logic",
                                "severity": "high",
                                "issue": "Deck narrative order.",
                                "decision": "accept",
                                "reason": "Requires replan.",
                                "evidence": {"png_sha256": p_shas["p01"]},
                            },
                            {
                                "finding_id": "f_scope_dw",
                                "page_id": "p01",
                                "scope": "deck_wide",
                                "category": "logic",
                                "severity": "high",
                                "issue": "Deck-wide template issue.",
                                "decision": "accept",
                                "reason": "Requires replan.",
                                "evidence": {"png_sha256": p_shas["p01"]},
                            },
                            {
                                "finding_id": "f_soft_1",
                                "page_id": "p01",
                                "category": "language",
                                "severity": "medium",
                                "issue": "Polish 1.",
                                "decision": "accept",
                                "reason": "Soft 1.",
                                "evidence": {"png_sha256": p_shas["p01"]},
                            },
                            {
                                "finding_id": "f_soft_2",
                                "page_id": "p01",
                                "category": "language",
                                "severity": "low",
                                "issue": "Polish 2.",
                                "decision": "accept",
                                "reason": "Soft 2.",
                                "evidence": {"png_sha256": p_shas["p01"]},
                            },
                            {
                                "finding_id": "f_soft_3",
                                "page_id": "p01",
                                "category": "language",
                                "severity": "medium",
                                "issue": "Polish 3.",
                                "decision": "accept",
                                "reason": "Soft 3.",
                                "evidence": {"png_sha256": p_shas["p01"]},
                            },
                        ],
                    },
                    strict=True,
                )

                cand_p01 = ws / "bind_p01.svg"
                cand_p01.write_text(_valid_shape_svg(title="Slide One: Candidate"), encoding="utf-8")
                cand_p02 = ws / "bind_p02.svg"
                cand_p02.write_text(_valid_shape_svg(title="Slide Two: Candidate"), encoding="utf-8")

                snap_before_rejections = self._snapshot_tree(rdir)
                rejection_cases = [
                    ("rejected_finding", [{"slide_id": "p02", "svg_path": str(cand_p02)}], ["f_rej_p02"], exp_sha, "finding_bound", "INVALID_PATCH_REQUEST"),
                    ("page_mismatch", [{"slide_id": "p02", "svg_path": str(cand_p02)}], ["f_acc_p01"], exp_sha, "finding_bound", "INVALID_PATCH_REQUEST"),
                    ("soft_cap_exceeded", [{"slide_id": "p01", "svg_path": str(cand_p01)}], ["f_soft_1", "f_soft_2", "f_soft_3"], exp_sha, "finding_bound", "SOFT_FINDING_CAP_EXCEEDED"),
                    ("deck_page_id", [{"slide_id": "p01", "svg_path": str(cand_p01)}], ["f_deck"], exp_sha, "finding_bound", "DECK_WIDE_REQUIRES_REPLAN"),
                    ("deck_wide_scope", [{"slide_id": "p01", "svg_path": str(cand_p01)}], ["f_scope_dw"], exp_sha, "finding_bound", "DECK_WIDE_REQUIRES_REPLAN"),
                    ("stale_export_hash", [{"slide_id": "p01", "svg_path": str(cand_p01)}], ["f_acc_p01"], "0" * 64, "finding_bound", "STALE_EXPORT_HASH"),
                    ("user_requested_stale_hash", [{"slide_id": "p01", "svg_path": str(cand_p01)}], None, "0" * 64, "user_requested", "STALE_EXPORT_HASH"),
                ]
                for label, patches, fids, bsha, orig, expected_code in rejection_cases:
                    with self.subTest(case=label):
                        with self.assertRaises(EngineError) as ctx_rej:
                            apply_review_patch(
                                ws,
                                "run_patch_bind",
                                patches,
                                mode="svg_patch",
                                finding_ids=fids,
                                base_export_sha256=bsha,
                                origin=orig,
                            )
                        self.assertEqual(ctx_rej.exception.code, expected_code)
                        self.assertEqual(self._snapshot_tree(rdir), snap_before_rejections)

                # Stale review_report.json (mismatched render_sha256) rejected with STALE_REVIEW_REPORT
                rr_path = rdir / "review_report.json"
                orig_rr_txt = rr_path.read_text(encoding="utf-8")
                stale_rr = json.loads(orig_rr_txt)
                stale_rr["render_sha256"] = "f" * 64
                rr_path.write_text(json.dumps(stale_rr), encoding="utf-8")
                with self.assertRaises(EngineError) as ctx_stale_rr:
                    apply_review_patch(
                        ws,
                        "run_patch_bind",
                        [{"slide_id": "p01", "svg_path": str(cand_p01)}],
                        mode="svg_patch",
                        finding_ids=["f_acc_p01"],
                        base_export_sha256=exp_sha,
                        origin="finding_bound",
                    )
                self.assertEqual(ctx_stale_rr.exception.code, "STALE_REVIEW_REPORT")
                rr_path.write_text(orig_rr_txt, encoding="utf-8")

                # origin="user_requested" succeeds with valid base_export_sha256 and enforces rework cap
                ur1 = apply_review_patch(
                    ws,
                    "run_patch_bind",
                    [{"slide_id": "p01", "svg_path": str(cand_p01)}],
                    mode="svg_patch",
                    base_export_sha256=exp_sha,
                    origin="user_requested",
                )
                self.assertTrue(ur1["ok"])
                self.assertEqual(ur1["rework_round"], 1)
                ur2 = apply_review_patch(
                    ws,
                    "run_patch_bind",
                    [{"slide_id": "p02", "svg_path": str(cand_p02)}],
                    mode="svg_patch",
                    base_export_sha256=ur1["export_sha256"],
                    origin="user_requested",
                )
                self.assertTrue(ur2["ok"])
                self.assertEqual(ur2["rework_round"], 2)
                with self.assertRaises(EngineError) as ctx_ur_cap:
                    apply_review_patch(
                        ws,
                        "run_patch_bind",
                        [{"slide_id": "p01", "svg_path": str(cand_p01)}],
                        mode="svg_patch",
                        base_export_sha256=ur2["export_sha256"],
                        origin="user_requested",
                    )
                self.assertEqual(ctx_ur_cap.exception.code, "REWORK_CAP_EXCEEDED")

                # T-07a: svg_patch stack-top roll-forward rollback at rework_round == 2
                rdir_svg, _, _ = self._setup_two_slide_run(ws, "run_rb_svg", confirm=True)
                built_svg = build_pptx(ws, "run_rb_svg")
                run_qa_gate(ws, "run_rb_svg")

                svg_r1_f = ws / "rb_svg_r1.svg"
                svg_r1_f.write_text(_valid_shape_svg(title="SVG Patch Round 1"), encoding="utf-8")
                res_svg_1 = apply_review_patch(
                    ws,
                    "run_rb_svg",
                    [{"slide_id": "p02", "svg_path": str(svg_r1_f)}],
                    caller_op_id="op-rb-svg-1",
                    mode="svg_patch",
                )
                p02_sha_after_r1 = _sha256_file(rdir_svg / "pages" / "p02" / "slide.svg")
                exp_sha_after_r1 = res_svg_1["export_sha256"]

                svg_r2_f = ws / "rb_svg_r2.svg"
                svg_r2_f.write_text(_valid_shape_svg(title="SVG Patch Round 2"), encoding="utf-8")
                res_svg_2 = apply_review_patch(
                    ws,
                    "run_rb_svg",
                    [{"slide_id": "p02", "svg_path": str(svg_r2_f)}],
                    caller_op_id="op-rb-svg-2",
                    mode="svg_patch",
                )
                self.assertEqual(res_svg_2["rework_round"], 2)

                rb_svg = rollback_review_patch(ws, "run_rb_svg", patch_id=res_svg_2["patch_id"])
                self.assertTrue(rb_svg["ok"])
                self.assertEqual(rb_svg["revision"], res_svg_2["revision"] + 1)
                self.assertEqual(rb_svg["rework_round"], 2)
                self.assertEqual(rb_svg["authoritative_mode"], "svg_authored")
                self.assertEqual(rb_svg["export_sha256"], exp_sha_after_r1)
                self.assertTrue(rb_svg["qa_passed"])
                self.assertEqual(_sha256_file(rdir_svg / "pages" / "p02" / "slide.svg"), p02_sha_after_r1)
                self.assertEqual(_sha256_file(Path(rb_svg["export_pptx"])), exp_sha_after_r1)
                state_after_rb_svg = load_run_state(rdir_svg)
                self.assertEqual(state_after_rb_svg["rework_round"], 2)
                self.assertIn("apply-review-patch:op-rb-svg-1", state_after_rb_svg["op_receipts"])
                self.assertIn("apply-review-patch:op-rb-svg-2", state_after_rb_svg["op_receipts"])

                # Duplicate rollback & non-stack-top patch_id fail with STALE_PATCH_SNAPSHOT
                for bad_pid in (res_svg_2["patch_id"], res_svg_1["patch_id"]):
                    with self.assertRaises(EngineError) as ctx_dup:
                        rollback_review_patch(ws, "run_rb_svg", patch_id=bad_pid)
                    self.assertEqual(ctx_dup.exception.code, "STALE_PATCH_SNAPSHOT")

                # Hitting cap -> stage == "needs_human" blocks rollback with REWORK_CAP_EXCEEDED
                with self.assertRaises(EngineError) as ctx_hit_cap:
                    apply_review_patch(
                        ws,
                        "run_rb_svg",
                        [{"slide_id": "p02", "svg_path": str(svg_r2_f)}],
                        mode="svg_patch",
                    )
                self.assertEqual(ctx_hit_cap.exception.code, "REWORK_CAP_EXCEEDED")
                with self.assertRaises(EngineError) as ctx_rb_nh:
                    rollback_review_patch(ws, "run_rb_svg")
                self.assertEqual(ctx_rb_nh.exception.code, "REWORK_CAP_EXCEEDED")

                # T-07b: roundtrip_patch stack-top roll-forward rollback (at rework_round == 2 and restoring svg_authored)
                rdir_rt, _, _ = self._setup_two_slide_run(ws, "run_rb_rt", confirm=True)
                built_rt = build_pptx(ws, "run_rb_rt")
                orig_rt_exp_sha = built_rt["export_sha256"]
                unpacked_1 = unpack_roundtrip(ws, "run_rb_rt", source_pptx=built_rt["output_pptx"])
                rt_s2_txt = Path(unpacked_1["slides"][1]).read_text(encoding="utf-8")
                rt_p1_svg = ws / "rb_rt_r1.svg"
                rt_p1_svg.write_text(rt_s2_txt.replace("Slide Two: Detail", "Slide Two: V2"), encoding="utf-8")
                res_rt_1 = apply_review_patch(
                    ws,
                    "run_rb_rt",
                    [{"slide_number": 2, "svg_path": str(rt_p1_svg)}],
                    caller_op_id="op-rb-rt-1",
                    mode="roundtrip_patch",
                    source_pptx=built_rt["output_pptx"],
                )
                self.assertEqual(res_rt_1["authoritative_mode"] if "authoritative_mode" in res_rt_1 else load_run_state(rdir_rt)["authoritative_mode"], "pptx_roundtrip")

                unpacked_2 = unpack_roundtrip(ws, "run_rb_rt", source_pptx=res_rt_1["output_pptx"])
                rt_s2_txt_2 = Path(unpacked_2["slides"][1]).read_text(encoding="utf-8")
                rt_p2_svg = ws / "rb_rt_r2.svg"
                rt_p2_svg.write_text(rt_s2_txt_2.replace("Slide Two: V2", "Slide Two: R2"), encoding="utf-8")
                res_rt_2 = apply_review_patch(
                    ws,
                    "run_rb_rt",
                    [{"slide_number": 2, "svg_path": str(rt_p2_svg)}],
                    caller_op_id="op-rb-rt-2",
                    mode="roundtrip_patch",
                    source_pptx=res_rt_1["output_pptx"],
                )
                self.assertEqual(res_rt_2["rework_round"], 2)

                # Rollback round 2 via CLI rollback-review-patch -> restores round 1 pptx_roundtrip export & qa_passed=True
                p_cli_rb = subprocess.run(
                    [
                        sys.executable,
                        "-m",
                        "ppt_expert_engine.cli",
                        "--host-workspace",
                        str(ws),
                        "rollback-review-patch",
                        "--workspace",
                        str(ws),
                        "--run-id",
                        "run_rb_rt",
                        "--patch-id",
                        res_rt_2["patch_id"],
                    ],
                    cwd=PROJECT_ROOT,
                    capture_output=True,
                    text=True,
                )
                self.assertEqual(p_cli_rb.returncode, 0, msg=p_cli_rb.stderr)
                cli_rb_json = json.loads(p_cli_rb.stdout)
                self.assertTrue(cli_rb_json["ok"])
                self.assertEqual(cli_rb_json["revision"], res_rt_2["revision"] + 1)
                self.assertEqual(cli_rb_json["rework_round"], 2)
                self.assertEqual(cli_rb_json["authoritative_mode"], "pptx_roundtrip")
                self.assertEqual(cli_rb_json["export_sha256"], res_rt_1["export_sha256"])
                self.assertTrue(cli_rb_json["qa_passed"])
                state_rt_after = load_run_state(rdir_rt)
                self.assertIn("apply-review-patch:op-rb-rt-1", state_rt_after["op_receipts"])
                self.assertIn("apply-review-patch:op-rb-rt-2", state_rt_after["op_receipts"])

                # Subsequent build_pptx advances revision -> stale rollback rejected with STALE_PATCH_SNAPSHOT
                build_pptx(ws, "run_rb_rt")
                with self.assertRaises(EngineError) as ctx_post_build_rb:
                    rollback_review_patch(ws, "run_rb_rt")
                self.assertEqual(ctx_post_build_rb.exception.code, "STALE_PATCH_SNAPSHOT")

                # Also verify single roundtrip_patch rollback restores authoritative_mode back to svg_authored
                rdir_rt_orig, _, _ = self._setup_two_slide_run(ws, "run_rb_rt_orig", confirm=True)
                built_orig = build_pptx(ws, "run_rb_rt_orig")
                unp_orig = unpack_roundtrip(ws, "run_rb_rt_orig", source_pptx=built_orig["output_pptx"])
                rt_orig_patch = ws / "rb_rt_orig.svg"
                rt_orig_patch.write_text(
                    Path(unp_orig["slides"][1]).read_text(encoding="utf-8").replace("Slide Two: Detail", "Slide Two: V2"),
                    encoding="utf-8",
                )
                res_orig_rt = apply_review_patch(
                    ws,
                    "run_rb_rt_orig",
                    [{"slide_number": 2, "svg_path": str(rt_orig_patch)}],
                    caller_op_id="op-rt-orig-1",
                    mode="roundtrip_patch",
                    source_pptx=built_orig["output_pptx"],
                )
                self.assertEqual(load_run_state(rdir_rt_orig)["authoritative_mode"], "pptx_roundtrip")
                rb_orig = rollback_review_patch(ws, "run_rb_rt_orig", patch_id=res_orig_rt["patch_id"])
                self.assertEqual(rb_orig["authoritative_mode"], "svg_authored")
                self.assertEqual(rb_orig["export_sha256"], built_orig["export_sha256"])
                self.assertTrue(rb_orig["qa_passed"])
                self.assertEqual(rb_orig["rework_round"], 1)
                self.assertNotIn("active_roundtrip_dir", load_run_state(rdir_rt_orig))

    def test_19_astra_round1_blind_review_fixes(self) -> None:
        from unittest.mock import patch as mock_patch
        from ppt_expert_engine.review import CARRY_FORWARD_STATUSES

        with tempfile.TemporaryDirectory() as tmp, self._pillow_renderer("pillow_mock"):
            ws = Path(tmp)

            # P1-4 constant check
            self.assertIn("regressed", CARRY_FORWARD_STATUSES)

            # P2-7: render_pptx_preview with run_id + output_dir ALWAYS writes immutable archive under .review/renders/<render_id>/
            rdir, _, _ = self._setup_two_slide_run(ws, "run_r1_fixes", confirm=True)
            built = build_pptx(ws, "run_r1_fixes")
            run_qa_gate(ws, "run_r1_fixes")
            custom_out = ws / "custom_render_out"
            rend_a = render_pptx_preview(
                None,
                ws,
                output_dir=custom_out,
                run_id="run_r1_fixes",
                required=True,
                backend="pillow_mock",
            )
            rend_b = render_pptx_preview(
                None,
                ws,
                output_dir=custom_out,
                run_id="run_r1_fixes",
                required=True,
                backend="pillow_mock",
            )
            self.assertNotEqual(rend_a["render_id"], rend_b["render_id"])
            self.assertIn(".review/renders/", rend_a["output_dir"])
            self.assertIn(".review/renders/", rend_b["output_dir"])
            self.assertTrue((rdir / ".review" / "renders" / rend_a["render_id"] / "render_report.json").is_file())
            self.assertTrue((rdir / ".review" / "renders" / rend_b["render_id"] / "render_report.json").is_file())
            self.assertTrue((custom_out / "render_report.json").is_file())

            # P2-7 (Round 2): output_dir pointing inside .review/renders is rejected with INVALID_PATH
            with self.assertRaises(EngineError) as ctx_bad_out:
                render_pptx_preview(
                    None,
                    ws,
                    output_dir=rdir / ".review" / "renders" / rend_a["render_id"],
                    run_id="run_r1_fixes",
                    required=True,
                    backend="pillow_mock",
                )
            self.assertEqual(ctx_bad_out.exception.code, "INVALID_PATH")

            shas = {p["page_id"]: p["png_sha256"] for p in rend_b["pages"]}

            # P1-1: CLI delivery-gate rejects --allow-non-isolated
            p_bad_flag = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "ppt_expert_engine.cli",
                    "--host-workspace",
                    str(ws),
                    "delivery-gate",
                    "--workspace",
                    str(ws),
                    "--run-id",
                    "run_r1_fixes",
                    "--allow-non-isolated",
                ],
                cwd=PROJECT_ROOT,
                capture_output=True,
                text=True,
            )
            self.assertNotEqual(p_bad_flag.returncode, 0)

            # P1-1 (Round 2): is_isolated=False ALWAYS caps at READY_FOR_HUMAN even if require_isolated=False
            save_review_report(
                ws,
                "run_r1_fixes",
                {
                    "is_isolated": False,
                    "overall_verdict": "PASS",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {"reviewed_pages": ["p01", "p02"]},
                    "findings": [],
                },
                strict=True,
            )
            dg_non_iso = evaluate_delivery_gate(ws, "run_r1_fixes", require_isolated=False)
            self.assertEqual(dg_non_iso["delivery_decision"], "READY_FOR_HUMAN")
            self.assertEqual(dg_non_iso["evidence_milestone"], "REVIEW_PASS")

            # P1-2: evaluate_delivery_gate verifies actual .pptx on disk against build_manifest["export_sha256"]
            save_review_report(
                ws,
                "run_r1_fixes",
                {
                    "is_isolated": True,
                    "overall_verdict": "PASS",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {"reviewed_pages": ["p01", "p02"]},
                    "findings": [],
                },
                strict=True,
            )
            self.assertEqual(evaluate_delivery_gate(ws, "run_r1_fixes")["delivery_decision"], "PASS")
            exp_path = Path(built["output_pptx"])
            orig_exp_bytes = exp_path.read_bytes()
            exp_path.write_bytes(orig_exp_bytes + b"tampered")
            dg_tamper = evaluate_delivery_gate(ws, "run_r1_fixes")
            self.assertEqual(dg_tamper["delivery_decision"], "UNVERIFIED")
            self.assertEqual(dg_tamper["evidence_milestone"], "BUILD_READY")
            exp_path.unlink()
            dg_missing = evaluate_delivery_gate(ws, "run_r1_fixes")
            self.assertEqual(dg_missing["delivery_decision"], "UNVERIFIED")
            exp_path.write_bytes(orig_exp_bytes)

            # P1-4: Receipt-based oscillation detection on accepted finding + regressed carry-forward
            save_review_report(
                ws,
                "run_r1_fixes",
                {
                    "is_isolated": True,
                    "overall_verdict": "NEEDS_PATCH",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {"reviewed_pages": ["p01", "p02"]},
                    "findings": [
                        {
                            "finding_id": "f_acc_p02",
                            "finding_fingerprint": "fp_acc_p02",
                            "page_id": "p02",
                            "category": "layout",
                            "severity": "high",
                            "issue": "Overlap on p02.",
                            "decision": "accept",
                            "reason": "Fix p02.",
                            "evidence": {"png_sha256": shas["p02"]},
                        },
                        {
                            "finding_id": "f_unpatched_p02",
                            "finding_fingerprint": "fp_unpatched_p02",
                            "page_id": "p02",
                            "category": "visual_hierarchy",
                            "severity": "medium",
                            "issue": "Font size on p02.",
                            "decision": "accept",
                            "reason": "Fix font later.",
                            "evidence": {"png_sha256": shas["p02"]},
                        },
                    ],
                },
                strict=True,
            )
            p02_fix = ws / "r1_fix_p02.svg"
            p02_fix.write_text(_valid_shape_svg(title="Slide Two: Patched"), encoding="utf-8")
            patched = apply_review_patch(
                ws,
                "run_r1_fixes",
                [{"slide_id": "p02", "svg_path": str(p02_fix)}],
                mode="svg_patch",
                finding_ids=["f_acc_p02"],
                base_export_sha256=built["export_sha256"],
                origin="finding_bound",
            )
            rend_after_patch = render_pptx_preview(
                None, ws, run_id="run_r1_fixes", required=True, backend="pillow_mock"
            )
            shas_after = {p["page_id"]: p["png_sha256"] for p in rend_after_patch["pages"]}

            # P1-3: carried_forward_pages rejects mismatch against current or prior png_sha256
            with self.assertRaises(EngineError) as ctx_cf_bad:
                save_review_report(
                    ws,
                    "run_r1_fixes",
                    {
                        "is_isolated": True,
                        "overall_verdict": "NEEDS_PATCH",
                        "fatal_gates": self._passing_gates(),
                        "five_passes": self._passing_passes(),
                        "coverage": {
                            "reviewed_pages": ["p02"],
                            "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": "0" * 64}],
                        },
                        "findings": [],
                    },
                    strict=True,
                )
            self.assertEqual(ctx_cf_bad.exception.code, "INVALID_REVIEW_REPORT")

            # P1-4 (Round 2): unpatched finding on same page p02 (f_unpatched_p02) is NOT falsely marked oscillating
            no_osc_rep = save_review_report(
                ws,
                "run_r1_fixes",
                {
                    "is_isolated": True,
                    "overall_verdict": "NEEDS_PATCH",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {
                        "reviewed_pages": ["p02"],
                        "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": shas["p01"]}],
                    },
                    "findings": [
                        {
                            "finding_id": "f_unpatched_p02_recheck",
                            "finding_fingerprint": "fp_unpatched_p02",
                            "page_id": "p02",
                            "category": "visual_hierarchy",
                            "severity": "medium",
                            "issue": "Font size on p02.",
                            "decision": "accept",
                            "status": "open",
                            "reason": "Still open, never patched.",
                            "evidence": {"png_sha256": shas_after["p02"]},
                        }
                    ],
                },
                strict=True,
            )
            self.assertFalse(no_osc_rep["oscillation_detected"])
            no_osc_doc = json.loads((rdir / "review_report.json").read_text(encoding="utf-8"))
            self.assertEqual(no_osc_doc["findings"][0]["status"], "open")

            # Reopening fp_acc_p02 without prior status=="resolved" still triggers oscillation via receipt.json -> regressed
            osc_rep = save_review_report(
                ws,
                "run_r1_fixes",
                {
                    "is_isolated": True,
                    "overall_verdict": "NEEDS_PATCH",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {
                        "reviewed_pages": ["p02"],
                        "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": shas["p01"]}],
                    },
                    "findings": [
                        {
                            "finding_id": "f_acc_p02_reopen",
                            "finding_fingerprint": "fp_acc_p02",
                            "page_id": "p02",
                            "category": "layout",
                            "severity": "high",
                            "issue": "Overlap recurred on p02.",
                            "decision": "accept",
                            "status": "open",
                            "reason": "Still overlapping.",
                            "evidence": {"png_sha256": shas_after["p02"]},
                        }
                    ],
                },
                strict=True,
            )
            self.assertTrue(osc_rep["oscillation_detected"])
            osc_doc = json.loads((rdir / "review_report.json").read_text(encoding="utf-8"))
            self.assertEqual(osc_doc["findings"][0]["status"], "regressed")

            # P1-4: regressed finding carries forward when omitted in next round
            cf_reg_rep = save_review_report(
                ws,
                "run_r1_fixes",
                {
                    "is_isolated": True,
                    "overall_verdict": "NEEDS_PATCH",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {
                        "reviewed_pages": ["p02"],
                        "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": shas["p01"]}],
                    },
                    "findings": [],
                },
                strict=True,
            )
            self.assertEqual(cf_reg_rep["carried_forward_count"], 2)

            # P1-5: roundtrip_patch with explicit source_pptx and mismatched base_export_sha256 fails STALE_EXPORT_HASH
            rdir_rt, _, _ = self._setup_two_slide_run(ws, "run_r1_rt", confirm=True)
            built_rt = build_pptx(ws, "run_r1_rt")
            run_qa_gate(ws, "run_r1_rt")
            rend_rt = render_pptx_preview(
                None, ws, run_id="run_r1_rt", required=True, backend="pillow_mock"
            )
            rt_shas = {p["page_id"]: p["png_sha256"] for p in rend_rt["pages"]}
            save_review_report(
                ws,
                "run_r1_rt",
                {
                    "is_isolated": True,
                    "overall_verdict": "NEEDS_PATCH",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {"reviewed_pages": ["p01", "p02"]},
                    "findings": [
                        {
                            "finding_id": "f_rt_p02",
                            "finding_fingerprint": "fp_rt_p02",
                            "page_id": "p02",
                            "category": "layout",
                            "severity": "high",
                            "issue": "RT layout issue on p02.",
                            "decision": "accept",
                            "reason": "Fix via roundtrip.",
                            "evidence": {"png_sha256": rt_shas["p02"]},
                        }
                    ],
                },
                strict=True,
            )
            unp_rt = unpack_roundtrip(ws, "run_r1_rt", source_pptx=built_rt["output_pptx"])
            rt_svg = ws / "r1_rt_p02.svg"
            rt_svg.write_text(
                Path(unp_rt["slides"][1]).read_text(encoding="utf-8").replace("Slide Two: Detail", "Slide Two: RT"),
                encoding="utf-8",
            )
            with self.assertRaises(EngineError) as ctx_stale_rt:
                apply_review_patch(
                    ws,
                    "run_r1_rt",
                    [{"slide_number": 2, "svg_path": str(rt_svg)}],
                    mode="roundtrip_patch",
                    source_pptx=built_rt["output_pptx"],
                    base_export_sha256="f" * 64,
                    origin="user_requested",
                )
            self.assertEqual(ctx_stale_rt.exception.code, "STALE_EXPORT_HASH")

            # P1-5 (Round 2): finding_bound + explicit stale source_pptx WITHOUT base_export_sha256 fails STALE_EXPORT_HASH
            with self.assertRaises(EngineError) as ctx_stale_fb:
                apply_review_patch(
                    ws,
                    "run_r1_rt",
                    [{"slide_number": 2, "svg_path": str(rt_svg)}],
                    mode="roundtrip_patch",
                    source_pptx=built["output_pptx"],
                    finding_ids=["f_rt_p02"],
                    origin="finding_bound",
                )
            self.assertEqual(ctx_stale_fb.exception.code, "STALE_EXPORT_HASH")

            # P2-6: svg_patch and roundtrip_patch restore all backed-up files if final commit fails
            pre_bm = (rdir_rt / "build_manifest.json").read_text(encoding="utf-8")
            pre_state = (rdir_rt / "run_state.json").read_text(encoding="utf-8")
            with mock_patch("ppt_expert_engine.patcher._record_idempotency", side_effect=RuntimeError("simulated commit failure")):
                with self.assertRaises(RuntimeError):
                    apply_review_patch(
                        ws,
                        "run_r1_rt",
                        [{"slide_number": 2, "svg_path": str(rt_svg)}],
                        mode="roundtrip_patch",
                        source_pptx=built_rt["output_pptx"],
                        base_export_sha256=built_rt["export_sha256"],
                        origin="user_requested",
                    )
            self.assertEqual((rdir_rt / "build_manifest.json").read_text(encoding="utf-8"), pre_bm)
            self.assertEqual((rdir_rt / "run_state.json").read_text(encoding="utf-8"), pre_state)
            self.assertFalse((rdir_rt / "review_patch_request.json").exists())
            self.assertFalse((rdir_rt / "exports" / "run_r1_rt_patched_r1.pptx").exists())

            svg_p02_fix = ws / "r1_svg_p02_fail.svg"
            svg_p02_fix.write_text(_valid_shape_svg(title="Slide Two: Rollback"), encoding="utf-8")
            pre_svg_p02 = (rdir_rt / "pages" / "p02" / "slide.svg").read_text(encoding="utf-8")
            with mock_patch("ppt_expert_engine.patcher._record_idempotency", side_effect=RuntimeError("simulated svg commit failure")):
                with self.assertRaises(RuntimeError):
                    apply_review_patch(
                        ws,
                        "run_r1_rt",
                        [{"slide_id": "p02", "svg_path": str(svg_p02_fix)}],
                        mode="svg_patch",
                        base_export_sha256=built_rt["export_sha256"],
                        origin="user_requested",
                    )
            self.assertEqual((rdir_rt / "pages" / "p02" / "slide.svg").read_text(encoding="utf-8"), pre_svg_p02)
            self.assertEqual((rdir_rt / "build_manifest.json").read_text(encoding="utf-8"), pre_bm)
            self.assertEqual((rdir_rt / "run_state.json").read_text(encoding="utf-8"), pre_state)
            self.assertFalse((rdir_rt / "review_patch_request.json").exists())

            # P2-6 (Round 2): persistent write failure on run_state.json during restore still restores build_manifest.json & qa_report.json
            from ppt_expert_engine.security import atomic_write_text as _real_atomic_write_text

            pre_qa_rt = (rdir_rt / "qa_report.json").read_text(encoding="utf-8")

            def _fail_run_state_write(path: Path, text: str) -> None:
                if Path(path).resolve() == (rdir_rt / "run_state.json").resolve():
                    raise OSError("simulated run_state.json write failure")
                _real_atomic_write_text(path, text)

            with (
                mock_patch("ppt_expert_engine.patcher._record_idempotency", side_effect=RuntimeError("simulated commit failure")),
                mock_patch("ppt_expert_engine.patcher.atomic_write_text", side_effect=_fail_run_state_write),
            ):
                with self.assertRaises(OSError):
                    apply_review_patch(
                        ws,
                        "run_r1_rt",
                        [{"slide_number": 2, "svg_path": str(rt_svg)}],
                        mode="roundtrip_patch",
                        source_pptx=built_rt["output_pptx"],
                        base_export_sha256=built_rt["export_sha256"],
                        origin="user_requested",
                    )
            self.assertEqual((rdir_rt / "build_manifest.json").read_text(encoding="utf-8"), pre_bm)
            self.assertEqual((rdir_rt / "qa_report.json").read_text(encoding="utf-8"), pre_qa_rt)
            self.assertFalse((rdir_rt / "exports" / "run_r1_rt_patched_r1.pptx").exists())
            self.assertEqual(list((rdir_rt / ".review" / "patches").glob("*")), [])

            # P1-4 (Round 2): roundtrip_patch WITHOUT finding_ids (patched_slides=["slide_02.svg"]) still triggers oscillation on p02
            apply_review_patch(
                ws,
                "run_r1_rt",
                [{"slide_number": 2, "svg_path": str(rt_svg)}],
                mode="roundtrip_patch",
                source_pptx=built_rt["output_pptx"],
                base_export_sha256=built_rt["export_sha256"],
                origin="user_requested",
            )
            rend_rt_after = render_pptx_preview(
                None, ws, run_id="run_r1_rt", required=True, backend="pillow_mock"
            )
            rt_shas_after = {p["page_id"]: p["png_sha256"] for p in rend_rt_after["pages"]}
            osc_rt_rep = save_review_report(
                ws,
                "run_r1_rt",
                {
                    "is_isolated": True,
                    "overall_verdict": "NEEDS_PATCH",
                    "fatal_gates": self._passing_gates(),
                    "five_passes": self._passing_passes(),
                    "coverage": {
                        "reviewed_pages": ["p02"],
                        "carried_forward_pages": [{"page_id": "p01", "prev_png_sha256": rt_shas["p01"]}],
                    },
                    "findings": [
                        {
                            "finding_id": "f_rt_p02_reopen",
                            "finding_fingerprint": "fp_rt_p02",
                            "page_id": "p02",
                            "category": "layout",
                            "severity": "high",
                            "issue": "RT layout issue recurred on p02.",
                            "decision": "accept",
                            "status": "open",
                            "reason": "Still broken after unlinked roundtrip patch.",
                            "evidence": {"png_sha256": rt_shas_after["p02"]},
                        }
                    ],
                },
                strict=True,
            )
            self.assertTrue(osc_rt_rep["oscillation_detected"])
            osc_rt_doc = json.loads((rdir_rt / "review_report.json").read_text(encoding="utf-8"))
            self.assertEqual(osc_rt_doc["findings"][0]["status"], "regressed")

    def test_20_v4_phase1_brief_and_carrier_fidelity(self) -> None:
        """AC-26 & AC-27: v2.0 storyline brief enforcement, SPEC_CONFLICT, free-form SVG & carrier fidelity."""
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            run_id = "run_v4_p1"
            rdir = init_run(ws, run_id, template_alias="corp-default", theme_id="corp-navy", preset_id="consulting-async", fact_gate="legacy_exempt")["run_dir"]
            rdir_path = Path(rdir)
            contract = json.loads((rdir_path / "design_contract.json").read_text(encoding="utf-8"))

            base_slide = {
                "slide_id": "p01",
                "seq": 1,
                "title": "Operating Model Transformation",
                "pattern_id": "P12_roadmap",
                "core_message": "Three-wave operating model cutover completes in Q4.",
                "audience_move": "Approve Wave 1 staffing and budget release.",
                "relationships": "sequential 3-phase execution timeline",
                "composition": "horizontal 3-stage chevron flow with milestone callouts",
                "visual_carrier": "flow",
            }

            # AC-26a: save_plan (default v2.0) rejects missing/whitespace required fields, invalid pattern_id, duplicate/non-contiguous seq
            invalid_v2_cases = [
                ("missing_core_message", {k: v for k, v in base_slide.items() if k != "core_message"}),
                ("whitespace_core_message", {**base_slide, "core_message": "   \t "}),
                ("missing_composition", {k: v for k, v in base_slide.items() if k != "composition"}),
                ("whitespace_composition", {**base_slide, "composition": "   "}),
                ("missing_visual_carrier", {k: v for k, v in base_slide.items() if k != "visual_carrier"}),
                ("whitespace_visual_carrier", {**base_slide, "visual_carrier": "\n"}),
                ("invalid_pattern_id", {**base_slide, "pattern_id": "P99_nonexistent"}),
            ]
            for label, bad_slide in invalid_v2_cases:
                with self.subTest(case=label):
                    with self.assertRaises(EngineError) as ctx:
                        save_plan(
                            ws,
                            run_id,
                            {
                                "title": "Bad V2 Plan",
                                "out_of_scope": ["Raw appendices"],
                                "slides": [bad_slide],
                            },
                        )
                    self.assertEqual(ctx.exception.code, "INVALID_PLAN")

            for label, seqs in [("duplicate_seq", [1, 1]), ("non_contiguous_seq", [1, 3])]:
                with self.subTest(case=label):
                    with self.assertRaises(EngineError) as ctx:
                        save_plan(
                            ws,
                            run_id,
                            {
                                "title": "Bad Seq Plan",
                                "out_of_scope": ["Raw appendices"],
                                "slides": [
                                    {**base_slide, "slide_id": "p01", "seq": seqs[0]},
                                    {**base_slide, "slide_id": "p02", "seq": seqs[1]},
                                ],
                            },
                        )
                    self.assertEqual(ctx.exception.code, "INVALID_PLAN")

            # AC-26b: valid v2.0 plan with flow + native chart slides succeeds and get_slide_brief returns brief
            chart_slide = {
                "slide_id": "p02",
                "seq": 2,
                "title": "Quarterly Revenue Reached 84M USD",
                "pattern_id": "P03_chart_insight",
                "core_message": "Q4 revenue grew 18% YoY to 84M USD driven by enterprise.",
                "audience_move": "Confirm enterprise expansion target for FY27.",
                "relationships": "quarterly YoY revenue trend comparison",
                "composition": "asymmetric 65/35 native column chart left and insight callouts right",
                "visual_carrier": "chart",
                "fact_ids": ["rev_q4"],
                "evidence_refs": [
                    {
                        "fact_id": "rev_q4",
                        "value": 84,
                        "unit": "M USD",
                        "period": "FY26 Q4",
                        "source_ref": "ledger_q4.csv#L12",
                    }
                ],
            }
            saved_v2 = save_plan(
                ws,
                run_id,
                {
                    "title": "V4 Phase 1 Deck",
                    "out_of_scope": ["Unverified forecasts"],
                    "slides": [base_slide, chart_slide],
                },
            )
            self.assertTrue(saved_v2["ok"])
            confirm_plan(ws, run_id)

            brief_res = get_slide_brief(ws, run_id, "p01")
            self.assertTrue(brief_res["ok"])
            self.assertEqual(brief_res["plan_schema_version"], "2.0")
            self.assertEqual(brief_res["brief"]["core_message"], base_slide["core_message"])
            self.assertEqual(brief_res["brief"]["composition"], base_slide["composition"])
            self.assertEqual(brief_res["brief"]["visual_carrier"], "flow")
            self.assertEqual(brief_res["brief"]["pattern_id"], "P12_roadmap")

            # AC-26c: compile_slide with conflicting spec_data raises SPEC_CONFLICT
            freeform_flow_svg = ws / "freeform_flow.svg"
            freeform_flow_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <defs>
    <filter id="card_shadow" x="-10%" y="-10%" width="120%" height="120%">
      <feDropShadow dx="0" dy="2" stdDeviation="3" flood-color="#0F172A" flood-opacity="0.12"/>
    </filter>
  </defs>
  <rect x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <text x="80" y="100" font-size="30" font-weight="bold" fill="#1A202C">Operating Model Transformation</text>
  <path d="M 120 420 L 620 420 L 650 470 L 620 520 L 120 520 Z" fill="#1B4B8A" filter="url(#card_shadow)" />
  <text x="160" y="560" font-size="20" fill="#1A202C">Wave 1: Core Setup</text>
</svg>
""",
                encoding="utf-8",
            )
            for conflict_spec in [
                {"slide_id": "p02"},
                {"pattern_id": "P01_cover_scope_nav"},
                {"visual_carrier": "chart"},
                {"core_message": "Different message"},
                {"audience_move": "Different move"},
                {"relationships": "Different relationships"},
                {"composition": "Different composition"},
            ]:
                with self.subTest(conflict_spec=conflict_spec):
                    with self.assertRaises(EngineError) as ctx_spec:
                        compile_slide(ws, run_id, "p01", freeform_flow_svg, spec_data=conflict_spec)
                    self.assertEqual(ctx_spec.exception.code, "SPEC_CONFLICT")

            # P09_current_vs_target requires evidence_refs; qualitative P11_process_service_blueprint does not
            with self.assertRaises(EngineError) as ctx_p09:
                validate_storyline_plan(
                    {
                        "title": "P09 Missing Evidence",
                        "out_of_scope": ["N/A"],
                        "slides": [
                            {
                                **base_slide,
                                "pattern_id": "P09_current_vs_target",
                                "visual_carrier": "flow",
                            }
                        ],
                    }
                )
            self.assertEqual(ctx_p09.exception.code, "INVALID_PLAN")
            p11_ok = validate_storyline_plan(
                {
                    "title": "P11 Qualitative Flow",
                    "out_of_scope": ["N/A"],
                    "slides": [
                        {
                            **base_slide,
                            "pattern_id": "P11_process_service_blueprint",
                            "visual_carrier": "flow",
                        }
                    ],
                }
            )
            self.assertEqual(len(p11_ok), 1)

            # AC-27a: Default lint_pre_svgs passes free-form mbb-consulting SVG (no zone_* rects, whitelisted feDropShadow, data <path>)
            compile_slide(ws, run_id, "p01", freeform_flow_svg)
            p01_svg_path = rdir_path / "pages" / "p01" / "slide.svg"
            pre_freeform = lint_pre_svgs([p01_svg_path], contract, run_vendor_checker=False)
            self.assertTrue(pre_freeform["ok"], f"Expected free-form SVG to pass, got: {pre_freeform['findings']}")

            # AC-27b: visual_carrier="flow" with >=2 foreground card <rect>s and no data/flow primitives fails with CARRIER_DEGRADATION_CARDS
            degraded_cards_svg = ws / "degraded_cards.svg"
            degraded_cards_svg.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <text x="80" y="100" font-size="30" font-weight="bold" fill="#1A202C">Operating Model Transformation</text>
  <rect x="100" y="240" width="520" height="320" rx="8" fill="#F4F6F9" stroke="#CBD5E1" />
  <text x="130" y="300" font-size="20" fill="#1A202C">Card One</text>
  <rect x="680" y="240" width="520" height="320" rx="8" fill="#F4F6F9" stroke="#CBD5E1" />
  <text x="710" y="300" font-size="20" fill="#1A202C">Card Two</text>
</svg>
""",
                encoding="utf-8",
            )
            compile_slide(ws, run_id, "p01", degraded_cards_svg)
            pre_degraded = lint_pre_svgs([p01_svg_path], contract, run_vendor_checker=False)
            self.assertFalse(pre_degraded["ok"])
            self.assertIn("CARRIER_DEGRADATION_CARDS", {f["rule_id"] for f in pre_degraded["findings"]})

            # AC-27b2: 4 card <rect>s + 1 or 4 decorative <line> dividers on visual_carrier="chart" still triggers CARRIER_DEGRADATION_CARDS
            p02_svg_path = rdir_path / "pages" / "p02" / "slide.svg"
            for line_cnt in (1, 4):
                dividers = "\n".join(
                    f'  <line x1="120" y1="{280 + idx * 140}" x2="1760" y2="{280 + idx * 140}" stroke="#CBD5E1" stroke-width="1" />'
                    for idx in range(line_cnt)
                )
                chart_cards_svg = ws / f"chart_cards_{line_cnt}.svg"
                chart_cards_svg.write_text(
                    f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <rect x="0" y="0" width="1920" height="1080" fill="#FFFFFF" />
  <text x="80" y="100" font-size="30" font-weight="bold" fill="#1A202C">Quarterly Revenue Reached 84M USD</text>
  <rect x="100" y="240" width="380" height="240" rx="8" fill="#F4F6F9" stroke="#CBD5E1" />
  <text x="120" y="290" font-size="20" fill="#1A202C">Q1 Card</text>
  <rect x="520" y="240" width="380" height="240" rx="8" fill="#F4F6F9" stroke="#CBD5E1" />
  <text x="540" y="290" font-size="20" fill="#1A202C">Q2 Card</text>
  <rect x="940" y="240" width="380" height="240" rx="8" fill="#F4F6F9" stroke="#CBD5E1" />
  <text x="960" y="290" font-size="20" fill="#1A202C">Q3 Card</text>
  <rect x="1360" y="240" width="380" height="240" rx="8" fill="#F4F6F9" stroke="#CBD5E1" />
  <text x="1380" y="290" font-size="20" fill="#1A202C">Q4 Card</text>
{dividers}
</svg>
""",
                    encoding="utf-8",
                )
                compile_slide(ws, run_id, "p02", chart_cards_svg)
                pre_chart_cards = lint_pre_svgs([p02_svg_path], contract, run_vendor_checker=False)
                self.assertFalse(pre_chart_cards["ok"])
                self.assertIn("CARRIER_DEGRADATION_CARDS", {f["rule_id"] for f in pre_chart_cards["findings"]})

            # AC-27b3: build_pptx on staging/svg_output/01_p01.svg also enforces CARRIER_DEGRADATION_CARDS
            with self.assertRaises(EngineError) as ctx_build_cards:
                build_pptx(ws, run_id)
            self.assertEqual(ctx_build_cards.exception.code, "PRE_GATE_FAILED")
            self.assertIn(
                "CARRIER_DEGRADATION_CARDS",
                {f["rule_id"] for f in (ctx_build_cards.exception.detail or {}).get("findings", [])},
            )

            # AC-27c: Legitimate native bar chart SVG passes for visual_carrier="chart"
            native_chart_svg = ws / "native_chart_p02.svg"
            native_chart_svg.write_text(_valid_native_chart_svg(), encoding="utf-8")
            compile_slide(ws, run_id, "p02", native_chart_svg)
            pre_chart = lint_pre_svgs([p02_svg_path], contract, run_vendor_checker=False)
            self.assertTrue(pre_chart["ok"], f"Expected native chart SVG to pass, got: {pre_chart['findings']}")

            # AC-27d: legacy_6zone=True on contract still enforces zones_6
            compile_slide(ws, run_id, "p01", freeform_flow_svg)
            legacy_contract = {**contract, "legacy_6zone": True}
            pre_legacy = lint_pre_svgs([p01_svg_path], legacy_contract, run_vendor_checker=False)
            self.assertFalse(pre_legacy["ok"])
            self.assertIn("ZONE_6_MISSING", {f["rule_id"] for f in pre_legacy["findings"]})

    def test_21_v4_phase2_structured_build_and_flat_fallback(self) -> None:
        """AC-30 + M2: Real PPTX distillation -> structured build_pptx, flat fallback on v1 template, macro fail-closed."""
        from io import BytesIO
        from pptx.util import Inches

        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            tdir = ws / "isolated_templates"
            data_root = ws / "data_root"
            tdir = data_root / "templates"
            tdir.mkdir(parents=True, exist_ok=True)
            src_corp = PROJECT_ROOT / "templates" / "corp-default"
            if src_corp.is_dir():
                shutil.copytree(src_corp, tdir / "corp-default")
            src_reg = PROJECT_ROOT / "templates" / "template_registry.yaml"
            if src_reg.is_file():
                shutil.copy2(src_reg, tdir / "template_registry.yaml")

            with mock.patch.dict(
                os.environ,
                {
                    "PPT_EXPERT_DATA_ROOT": str(data_root),
                    "PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1",
                    "PPT_EXPERT_SKIP_HEALTH_RENDER": "1",
                },
            ):
                # 1. Build a real 16:9 PPTX with a client logo, brand bar & footer directly on slide_masters[0]
                from pptx.dml.color import RGBColor
                from pptx.enum.shapes import MSO_SHAPE
                from pptx.shapes.shapetree import SlideShapes

                logo_buf = BytesIO()
                Image.new("RGBA", (120, 40), (27, 75, 138, 255)).save(logo_buf, format="PNG")
                logo_buf.seek(0)

                prs = Presentation()
                prs.slide_width = Inches(13.333)
                prs.slide_height = Inches(7.5)
                master_shapes = SlideShapes(prs.slide_masters[0].shapes._spTree, prs.slide_masters[0])
                master_shapes.add_picture(logo_buf, Inches(0.5), Inches(0.3), width=Inches(1.2))
                brand_bar = master_shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(13.333), Inches(0.15)
                )
                brand_bar.fill.solid()
                brand_bar.fill.fore_color.rgb = RGBColor(0x1B, 0x4B, 0x8A)
                brand_bar.line.fill.background()
                footer_tb = master_shapes.add_textbox(Inches(9.0), Inches(7.0), Inches(3.8), Inches(0.35))
                footer_tb.text_frame.text = "ACME Confidential"
                footer_tb.text_frame.paragraphs[0].font.size = Inches(0.18)
                prs.slides.add_slide(prs.slide_layouts[0])
                src_pptx = ws / "client_master.pptx"
                prs.save(str(src_pptx))

                distill_res = distill_template(src_pptx, alias="client-structured", allowed_roots=[ws])
                self.assertTrue(distill_res["ok"])
                _rep = json.loads((tdir / "client-structured" / "distill_report.json").read_text(encoding="utf-8"))
                _acks = [
                    str(w["code"]).strip()
                    for w in (_rep.get("warnings") or [])
                    if isinstance(w, dict) and str(w.get("code") or "").strip()
                ]
                confirm_template("client-structured", "testtok1", ack_codes=_acks)

                # 2. Macro PPTX (vbaProject.bin) fails with UNSUPPORTED_MACRO_FORMAT and leaves registry unchanged
                reg_before = (tdir / "template_registry.yaml").read_bytes()
                macro_pptx = ws / "malicious_macro.pptx"
                with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(macro_pptx, "w") as zout:
                    for item in zin.infolist():
                        zout.writestr(item, zin.read(item.filename))
                    zout.writestr("ppt/vbaProject.bin", b"FAKEVBA")
                with self.assertRaises(EngineError) as ctx_macro:
                    distill_template(macro_pptx, alias="macro-tpl", allowed_roots=[ws])
                self.assertEqual(ctx_macro.exception.code, "UNSUPPORTED_MACRO_FORMAT")
                self.assertEqual((tdir / "template_registry.yaml").read_bytes(), reg_before)

                # 3. Structured E2E: freeze_contract(template-native) -> init_run -> save_plan(v2.0) -> confirm_plan -> compile_slide -> build_pptx -> qa_gate
                contract_res = freeze_contract(
                    "client-structured",
                    theme_id="template-native",
                    preset_id="consulting-async",
                    output_path=ws / "contract_structured.json",
                    workspace_root=ws,
                )
                self.assertTrue(contract_res["ok"])

                run_id = "run_structured"
                init_run(
                    ws,
                    run_id,
                    template_alias="client-structured",
                    theme_id="template-native",
                    preset_id="consulting-async",
                    fact_gate="legacy_exempt",
                )
                plan_v2 = {
                    "title": "Structured Client Deck",
                    "out_of_scope": ["Unverified estimates"],
                    "slides": [
                        {
                            "slide_id": "p01",
                            "seq": 1,
                            "pattern_id": "P03_chart_insight",
                            "title": "Quarterly Revenue Index",
                            "core_message": "Q4 revenue grew 18% YoY driven by enterprise.",
                            "audience_move": "Approve enterprise expansion.",
                            "relationships": "quarterly YoY revenue comparison",
                            "composition": "native column chart left and insight callout right",
                            "visual_carrier": "chart",
                            "fact_ids": ["w1"],
                            "evidence_refs": [
                                {
                                    "fact_id": "w1",
                                    "value": 100,
                                    "unit": "days",
                                    "period": "Q1",
                                    "source_ref": "plan.csv#L2",
                                }
                            ],
                        }
                    ],
                }
                save_plan(ws, run_id, plan_v2)
                confirm_plan(ws, run_id)

                flow_svg = ws / "p01_chart.svg"
                flow_svg.write_text(
                    _valid_native_chart_svg().replace('"quarterly_revenue"', '"native_chart_slot"'),
                    encoding="utf-8",
                )
                compile_slide(ws, run_id, "p01", flow_svg)

                build_res = build_pptx(ws, run_id)
                self.assertTrue(build_res["ok"])
                self.assertEqual(build_res["pptx_structure_mode"], "structured")
                self.assertIsNone(build_res["fallback_reason"])

                rdir_struct = run_dir_for(ws, run_id)
                bm_struct = json.loads((rdir_struct / "build_manifest.json").read_text(encoding="utf-8"))
                self.assertEqual(bm_struct["pptx_structure_mode"], "structured")
                self.assertIsNone(bm_struct["fallback_reason"])

                from pptx.enum.shapes import MSO_SHAPE_TYPE

                compiled_prs = Presentation(build_res["output_pptx"])
                self.assertEqual(len(compiled_prs.slides), 1)
                self.assertGreaterEqual(len(compiled_prs.slide_masters), 1)
                master0_shapes = list(compiled_prs.slide_masters[0].shapes)
                self.assertTrue(
                    any(getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE for sh in master0_shapes),
                    f"Expected client master logo picture on slide_masters[0], got: {[sh.name for sh in master0_shapes]}",
                )
                self.assertTrue(
                    any("ACME Confidential" in (getattr(sh, "text", "") or "") for sh in master0_shapes),
                    f"Expected client master footer text on slide_masters[0], got: {[getattr(sh, 'text', '') for sh in master0_shapes]}",
                )
                self.assertTrue(
                    any(
                        not getattr(sh, "is_placeholder", False)
                        and getattr(sh, "shape_type", None) in {MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM}
                        for sh in master0_shapes
                    ),
                    f"Expected client master geometric shape on slide_masters[0], got: {[(sh.name, getattr(sh, 'shape_type', None)) for sh in master0_shapes]}",
                )
                self.assertGreaterEqual(len(compiled_prs.slides[0].shapes), 1)

                qa_res = run_qa_gate(ws, run_id)
                self.assertTrue(qa_res["ok"], f"QA gate failed: {qa_res}")

                run_state_struct = get_run_state(ws, run_id)
                self.assertEqual(run_state_struct["pptx_structure_mode"], "structured")
                self.assertIsNone(run_state_struct["fallback_reason"])

                # 4. Flat fallback on v1 template (corp-default lacks design_spec.md & spec_lock.md)
                run_flat = "run_flat_fallback"
                init_run(
                    ws,
                    run_flat,
                    template_alias="corp-default",
                    theme_id="corp-navy",
                    preset_id="consulting-async",
                    fact_gate="legacy_exempt",
                )
                save_plan(ws, run_flat, plan_v2)
                confirm_plan(ws, run_flat)
                compile_slide(ws, run_flat, "p01", flow_svg)
                build_flat = build_pptx(ws, run_flat)
                self.assertTrue(build_flat["ok"])
                self.assertEqual(build_flat["pptx_structure_mode"], "flat")
                self.assertEqual(build_flat["fallback_reason"], "missing_structured_template_specs")

                rdir_flat = run_dir_for(ws, run_flat)
                bm_flat = json.loads((rdir_flat / "build_manifest.json").read_text(encoding="utf-8"))
                self.assertEqual(bm_flat["pptx_structure_mode"], "flat")
                self.assertEqual(bm_flat["fallback_reason"], "missing_structured_template_specs")

                run_state_flat = get_run_state(ws, run_flat)
                self.assertEqual(run_state_flat["pptx_structure_mode"], "flat")
                self.assertEqual(run_state_flat["fallback_reason"], "missing_structured_template_specs")


if __name__ == "__main__":
    unittest.main()
