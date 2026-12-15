"""Adversarial & E2E QA tests covering items 1-7 of ppt-expert-dsh-plugin-and-qa/tasks.md."""

from __future__ import annotations

import hashlib
import json
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from pptx import Presentation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = PROJECT_ROOT / "scripts"
for p in (PROJECT_ROOT, SCRIPTS_DIR):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))

import archive_check  # noqa: E402
from ppt_expert_engine.compiler import build_pptx  # noqa: E402
from ppt_expert_engine.errors import EngineError  # noqa: E402
from ppt_expert_engine.patcher import apply_review_patch  # noqa: E402
from ppt_expert_engine.qa_lint import lint_post_pptx, lint_pre_svgs, run_qa_gate  # noqa: E402
from ppt_expert_engine.vendor import run_ppt_master_script  # noqa: E402
from ppt_expert_engine.workflow import (  # noqa: E402
    compile_slide,
    confirm_plan,
    init_run,
    load_run_state,
    run_dir_for,
    save_plan,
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
        init_run(ws, run_id, template_alias="corp-default", theme_id="corp-navy", preset_id="consulting-async")
        save_plan(
            ws,
            run_id,
            {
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
            init_run(ws, "run_empty_oos")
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
            init_run(ws, run_id)
            rdir = run_dir_for(ws, run_id)

            plan_payload = {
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
            init_run(ws, "run_pre_lint")
            rdir = run_dir_for(ws, "run_pre_lint")
            contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))

            bad_svg_path = ws / "violations.svg"
            bad_svg_path.write_text(
                """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"
     font-family="Arial, Microsoft YaHei, sans-serif">
  <defs>
    <filter id="blur_effect"><feGaussianBlur stdDeviation="2"/></filter>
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

            res = lint_pre_svgs([bad_svg_path], contract, run_vendor_checker=False)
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
            init_run(ws, "run_pre_block", template_alias="corp-default")
            save_plan(
                ws,
                "run_pre_block",
                {"out_of_scope": ["Legacy"], "slides": [{"slide_id": "p01", "seq": 1, "title": "Bad Slide", "pattern_id": "P02_exec_summary"}]},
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

            # Failed patch restores .review/backup/ and leaves rework_round at 1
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
                "runId": "gate-test",
                "generatedAt": "2026-12-15T00:00:00Z",
                "head": "0000000",
                "treeDigest": digest,
                "complete": True,
                "status": "PASS",
                "scenarios": {f"AC-{i:02d}": "PASS" for i in range(1, 16)},
            }
            rpt_path = ws / "report.json"
            rpt_path.write_text(json.dumps(valid_report), encoding="utf-8")
            ok, errs = archive_check.verify_gate_report(rpt_path, expected_digest=digest)
            self.assertTrue(ok, f"Expected valid gate report to pass: {errs}")

            bad_variants = [
                {**valid_report, "complete": False},
                {**valid_report, "status": "FAIL"},
                {**valid_report, "schema": "openspec-gate-report-v0"},
                {**valid_report, "scenarios": {k: v for k, v in valid_report["scenarios"].items() if k != "AC-12"}},
            ]
            for idx, variant in enumerate(bad_variants):
                vpath = ws / f"bad_report_{idx}.json"
                vpath.write_text(json.dumps(variant), encoding="utf-8")
                v_ok, _ = archive_check.verify_gate_report(vpath, expected_digest=digest)
                self.assertFalse(v_ok, f"Variant #{idx} should have been rejected")

            drift_ok, _ = archive_check.verify_gate_report(rpt_path, expected_digest="0" * 64)
            self.assertFalse(drift_ok, "treeDigest drift should be rejected")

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
            init_run(ws, "e2e_track_b", template_alias="corp-default", theme_id="corp-navy", preset_id="consulting-async")
            save_plan(
                ws,
                "e2e_track_b",
                {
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


if __name__ == "__main__":
    unittest.main()
