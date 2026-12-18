"""V6 M2 E2E 4-Layer Hard Binding Tests: AC-49 (Negatives + Full Legal Positive E2E) & V5/Vendor Regression."""

from __future__ import annotations

import copy
import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from ppt_expert_engine.compiler import build_pptx, verify_shell_binding
from ppt_expert_engine.contracts import freeze_contract
from ppt_expert_engine.delivery import evaluate_delivery_gate
from ppt_expert_engine.distill_pipeline import run_v6_pipeline
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.preset_loader import load_review_rules
from ppt_expert_engine.qa_lint import run_qa_gate
from ppt_expert_engine.review import save_review_report
from ppt_expert_engine.security import canonical_sha256, file_sha256
from ppt_expert_engine.template_assets import build_manifest, verify_bundle
from ppt_expert_engine.template_registry import confirm_v6_template
from ppt_expert_engine.theme_derivation import confirm_derived_theme, derive_theme
from ppt_expert_engine.vendor import verify_vendor_integrity
from ppt_expert_engine.workflow import (
    compile_slide,
    confirm_plan,
    get_slide_brief,
    init_run,
    save_plan,
)


def _valid_theme(theme_id: str = "e2e-blue") -> dict:
    return {
        "theme_id": theme_id,
        "display_name": "E2E Blue",
        "color_slots": {
            "bg": "#FFFFFF",
            "surface": "#F8FAFC",
            "text_primary": "#0F172A",
            "text_muted": "#334155",
            "accent": "#1D4ED8",
            "ibcs_pos": "#1E3A8A",
            "ibcs_neg": "#DC2626",
            "ibcs_neutral": "#64748B",
            "series": ["#0F172A", "#1D4ED8", "#64748B"],
        },
        "budget_ratio": {"bg_neutral": 80, "neutral": 15, "accent": 5},
        "dual_encoding": {
            "ibcs_pos_symbol": "+",
            "ibcs_neg_symbol": "-",
            "series_patterns_or_markers": True,
        },
    }


def _dummy_renderer(pptx_path: Path, out_dir: Path) -> list[Path]:
    prs = Presentation(str(pptx_path))
    out_dir.mkdir(parents=True, exist_ok=True)
    paths: list[Path] = []
    for idx in range(max(1, len(prs.slides))):
        p = out_dir / f"slide_{idx + 1:03d}.png"
        Image.new("RGB", (640, 360), (242, 245, 250)).save(str(p), format="PNG")
        paths.append(p)
    return paths


def _make_v6_source_pptx(out_path: Path) -> None:
    """Create a 3-slide PPTX with named master, chart slide, and grouped-shape slide."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.slide_masters[0].name = "AcmeCorporateMaster"

    # Slide 1: title + bullets (Track A)
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Executive Summary"
    s1.placeholders[1].text = "Key strategic priorities for FY26."

    # Slide 2: native chart (Track A)
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Revenue Growth"
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2", "Q3", "Q4"]
    cd.add_series("Actual", (100, 120, 145, 170))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(5), Inches(3.5), cd)

    # Slide 3: grouped diagram (triggers Track B in distill_tracks if grouped)
    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "Architecture Diagram"
    grp = s3.shapes.add_group_shape()
    grp.shapes.add_shape(1, Inches(1), Inches(2), Inches(2), Inches(1))
    grp.shapes.add_shape(1, Inches(4), Inches(2), Inches(2), Inches(1))

    prs.save(str(out_path))


def _chart_slide_svg(title: str) -> str:
    chart_meta = json.dumps({
        "name": "rev_chart",
        "chart_type": "column",
        "categories": ["Q1", "Q2", "Q3"],
        "series": [{"name": "Revenue", "values": [100, 125, 150]}],
    })
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720" width="1280" height="720" font-family="Arial, Microsoft YaHei, sans-serif">
  <rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>
  <text x="64" y="68" font-size="28" font-weight="700" fill="#0F172A">{title}</text>
  <text x="64" y="102" font-size="16" fill="#334155">Verified quarterly revenue trajectory</text>
  <g id="rev_chart" data-pptx-replace-with="chart" data-pptx-bounds="80,140,1100,460">
    <metadata type="application/json">{chart_meta}</metadata>
    <rect x="80" y="140" width="1100" height="460" fill="#F8FAFC" stroke="#CBD5E1"/>
    <rect x="160" y="340" width="140" height="200" fill="#047857"/>
    <rect x="420" y="290" width="140" height="250" fill="#047857"/>
    <rect x="680" y="240" width="140" height="300" fill="#047857"/>
    <text x="210" y="570" font-size="14" fill="#334155">Q1</text>
    <text x="470" y="570" font-size="14" fill="#334155">Q2</text>
    <text x="730" y="570" font-size="14" fill="#334155">Q3</text>
  </g>
  <text x="64" y="686" font-size="12" fill="#334155">Source: Corporate Finance</text>
</svg>
"""


def _valid_plan(eid: str, vid: str) -> dict:
    return {
        "plan_schema_version": "2.0",
        "title": "FY26 Executive Review",
        "out_of_scope": ["Regional headcount details"],
        "slides": [
            {
                "slide_id": "s01",
                "seq": 1,
                "title": "Revenue Growth",
                "pattern_id": "P03_chart_insight",
                "core_message": "Revenue expanded 50% across Q1-Q3.",
                "audience_move": "Approve Q4 expansion budget",
                "relationships": "Q1 to Q3 upward trajectory",
                "composition": "Full-width chart with takeaway header",
                "visual_carrier": "chart",
                "expression_id": eid,
                "variant_id": vid,
                "evidence_refs": [
                    {
                        "fact_id": "f_rev_q3",
                        "source_ref": "Q3 Ledger",
                        "period": "FY26Q3",
                        "unit": "USD_M",
                        "value": 150.0,
                    }
                ],
            }
        ],
    }


class TestV6M2E2EBinding(unittest.TestCase):
    def _setup_confirmed_v6_template(self, tmp: Path, data_root: Path, alias: str = "acme_e2e") -> dict:
        src_pptx = tmp / "v6_source.pptx"
        _make_v6_source_pptx(src_pptx)
        res = run_v6_pipeline(
            src_pptx,
            alias,
            entry="standard",
            analysis_only=False,
            theme_data=_valid_theme("e2e-base"),
            renderer=_dummy_renderer,
            check_vendor=False,
            allowed_roots=[tmp],
        )
        confirm_v6_template(
            alias,
            res["revision"],
            os.environ["PPT_EXPERT_TEST_REVIEW_TOKEN"],
            ack_codes=res["gate"].get("required_ack_codes") or [],
        )
        return res

    def test_ac49_4_layer_negatives_and_full_positive_e2e(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            ws = tmp / "workspace"
            ws.mkdir(parents=True, exist_ok=True)

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_e2e_49",
            }
            with patch.dict(os.environ, env):
                self._setup_confirmed_v6_template(tmp, data_root, "acme_e2e")
                tdir = data_root / "templates" / "acme_e2e"
                tm = json.loads((tdir / "track_manifest.json").read_text(encoding="utf-8"))
                track_a_variants = [v for v in tm["variants"] if v["track"] == "A"]
                self.assertTrue(len(track_a_variants) >= 2, f"Expected >=2 Track A variants, got {tm['variants']}")
                v1 = track_a_variants[0]
                v2 = track_a_variants[1]
                eid1, vid1 = v1["expression_id"], v1["variant_id"]
                eid2, vid2 = v2["expression_id"], v2["variant_id"]

                # Derive and confirm a new theme
                derived = _valid_theme("e2e-emerald")
                derived["color_slots"]["accent"] = "#047857"
                derive_theme("acme_e2e", "emerald", derived)
                confirm_derived_theme("acme_e2e", "emerald", "tok_e2e_49")

                # Freeze contract + Layer 1 init-run
                fc = freeze_contract("acme_e2e", theme_id="emerald", workspace_root=ws)
                self.assertEqual(fc["template_version"], "v6")
                ir = init_run(ws, "run_e2e_pos", template_alias="acme_e2e", theme_id="emerald", fact_gate="legacy_exempt")
                self.assertEqual(ir["template_version"], "v6")
                rdir = Path(ir["run_dir"])
                self.assertTrue((rdir / "template_assets_manifest.json").is_file())

                # --- Layer 2 Negatives ---
                # 1. Missing expression_id / variant_id -> INVALID_EXPRESSION_BINDING
                bad_missing = _valid_plan(eid1, vid1)
                del bad_missing["slides"][0]["variant_id"]
                with self.assertRaises(EngineError) as ctx_miss:
                    save_plan(ws, "run_e2e_pos", bad_missing)
                self.assertEqual(ctx_miss.exception.code, "INVALID_EXPRESSION_BINDING")

                # 2. Cross-group variant_id -> INVALID_EXPRESSION_BINDING
                if eid1 != eid2:
                    bad_cross = _valid_plan(eid1, vid2)
                    with self.assertRaises(EngineError) as ctx_cross:
                        save_plan(ws, "run_e2e_pos", bad_cross)
                    self.assertEqual(ctx_cross.exception.code, "INVALID_EXPRESSION_BINDING")

                # 3. Overriding locked semantic constraints / hard_taboos -> SEMANTIC_BINDING_CONFLICT
                bad_sem = _valid_plan(eid1, vid1)
                bad_sem["slides"][0]["allow_3d_charts"] = True
                with self.assertRaises(EngineError) as ctx_sem:
                    save_plan(ws, "run_e2e_pos", bad_sem)
                self.assertEqual(ctx_sem.exception.code, "SEMANTIC_BINDING_CONFLICT")

                bad_bullets = _valid_plan(eid1, vid1)
                bad_bullets["slides"][0]["max_bullets"] = 999
                with self.assertRaises(EngineError) as ctx_bul:
                    save_plan(ws, "run_e2e_pos", bad_bullets)
                self.assertEqual(ctx_bul.exception.code, "SEMANTIC_BINDING_CONFLICT")

                # --- Layer 2 Positive: save-plan injects layout_usage_guide & design_language_card ---
                sp_res = save_plan(ws, "run_e2e_pos", _valid_plan(eid1, vid1))
                self.assertTrue(sp_res["ok"])
                brief = get_slide_brief(ws, "run_e2e_pos", "s01")
                self.assertIn("layout_usage_guide", brief)
                self.assertIn("design_language_card", brief)
                self.assertIn("no_3d_charts", brief["design_language_card"]["hard_taboos"])
                confirm_plan(ws, "run_e2e_pos")

                # --- Layer 3 Negative: Track B variant -> REFERENCE_ONLY_VARIANT ---
                svg_file = ws / "slide_chart.svg"
                svg_file.write_text(_chart_slide_svg("FY26 Revenue Growth"), encoding="utf-8")

                tm_path = tdir / "track_manifest.json"
                tm_orig = tm_path.read_text(encoding="utf-8")
                tm_mod = copy.deepcopy(tm)
                for item in tm_mod["variants"]:
                    if item["variant_id"] == vid2:
                        item["track"] = "B"
                        item["reference_only"] = True
                        item["editability_verified"] = False
                tm_path.write_text(json.dumps(tm_mod), encoding="utf-8")

                ir_tb = init_run(ws, "run_track_b", template_alias="acme_e2e", theme_id="emerald", fact_gate="legacy_exempt")
                save_plan(ws, "run_track_b", _valid_plan(eid2, vid2))
                confirm_plan(ws, "run_track_b")
                with self.assertRaises(EngineError) as ctx_tb:
                    compile_slide(ws, "run_track_b", "s01", svg_file)
                self.assertEqual(ctx_tb.exception.code, "REFERENCE_ONLY_VARIANT")

                # Restore track_manifest.json
                tm_path.write_text(tm_orig, encoding="utf-8")

                # --- Layer 1/3 Negative: Tamper asset bundle -> TEMPLATE_ASSET_DRIFT ---
                extra_svg = tdir / "representative_pages" / "tamper_extra.svg"
                extra_svg.parent.mkdir(parents=True, exist_ok=True)
                extra_svg.write_text("<svg/>", encoding="utf-8")
                with self.assertRaises(EngineError) as ctx_drift:
                    compile_slide(ws, "run_e2e_pos", "s01", svg_file)
                self.assertEqual(ctx_drift.exception.code, "TEMPLATE_ASSET_DRIFT")
                extra_svg.unlink()

                # --- Layer 3 Positive: compile-slide + build-pptx ---
                cs_res = compile_slide(ws, "run_e2e_pos", "s01", svg_file)
                self.assertTrue(cs_res["ok"])
                bp_res = build_pptx(ws, "run_e2e_pos")
                self.assertTrue(bp_res["ok"])
                self.assertTrue(bp_res["shell_bound"])
                self.assertEqual(bp_res["native_counts"]["charts"], 1)

                out_pptx = Path(bp_res["output_pptx"])
                out_prs = Presentation(str(out_pptx))
                self.assertEqual(len(out_prs.slides), 1)
                self.assertIn("AcmeCorporateMaster", [m.name for m in out_prs.slide_masters])
                self.assertTrue(any(sh.has_chart for sh in out_prs.slides[0].shapes))

                # --- Layer 3 Negative: un-inherited PPTX -> SHELL_BINDING_FAILED ---
                orphan_pptx = tmp / "orphan.pptx"
                oprs = Presentation()
                oprs.slides.add_slide(oprs.slide_layouts[6])
                oprs.save(str(orphan_pptx))
                with self.assertRaises(EngineError) as ctx_sh:
                    verify_shell_binding(orphan_pptx, tdir / "clean_template.pptx")
                self.assertEqual(ctx_sh.exception.code, "SHELL_BINDING_FAILED")

                # --- Layer 4: QA Gate + Render Evidence + Strict Review ---
                qa_res = run_qa_gate(ws, "run_e2e_pos")
                self.assertTrue(qa_res["ok"])

                png_dir = rdir / ".review" / "renders" / "rev_001"
                png_dir.mkdir(parents=True, exist_ok=True)
                p1_png = png_dir / "s01.png"
                Image.new("RGB", (640, 360), (245, 248, 252)).save(str(p1_png), format="PNG")
                p1_sha = file_sha256(p1_png)
                render_rep = {
                    "schema_version": "1.0",
                    "run_id": "run_e2e_pos",
                    "revision": json.loads((rdir / "run_state.json").read_text(encoding="utf-8"))["revision"],
                    "export_sha256": bp_res["export_sha256"],
                    "status": "RENDERED",
                    "delivery_eligible": True,
                    "pages": [{"page_id": "s01", "png_path": str(p1_png), "png_sha256": p1_sha}],
                }
                render_rep["render_sha256"] = canonical_sha256({k: v for k, v in render_rep.items() if k != "render_sha256"})
                (rdir / "render_report.json").write_text(json.dumps(render_rep), encoding="utf-8")

                rules = load_review_rules()["review_rules"]
                all_gates = {g["id"]: "PASS" for g in rules["fatal_gates"]}
                all_passes = {p["id"]: "PASS" for p in rules["five_passes"]}
                contract_doc = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))
                dlc_sha = canonical_sha256(contract_doc["design_language_card"])

                # Layer 4 Negative: stale design_language_card_sha256 -> INVALID_REVIEW_REPORT
                stale_review = {
                    "schema_version": "2.0",
                    "is_isolated": True,
                    "export_sha256": bp_res["export_sha256"],
                    "render_sha256": render_rep["render_sha256"],
                    "design_language_card_sha256": "0" * 64,
                    "overall_verdict": "PASS",
                    "fatal_gates": all_gates,
                    "five_passes": all_passes,
                    "findings": [],
                }
                with self.assertRaises(EngineError) as ctx_rev:
                    save_review_report(ws, "run_e2e_pos", stale_review, strict=True)
                self.assertEqual(ctx_rev.exception.code, "INVALID_REVIEW_REPORT")

                # Layer 4 Positive: valid strict review -> PASS & DELIVERABLE
                valid_review = {
                    "schema_version": "2.0",
                    "is_isolated": True,
                    "export_sha256": bp_res["export_sha256"],
                    "render_sha256": render_rep["render_sha256"],
                    "design_language_card_sha256": dlc_sha,
                    "s3_sha256": contract_doc["s3_sha256"],
                    "design_language_compliance": {"compliant": True, "status": "PASS"},
                    "page_png_hashes": {"s01": p1_sha},
                    "overall_verdict": "PASS",
                    "fatal_gates": all_gates,
                    "five_passes": all_passes,
                    "findings": [],
                }

                # Layer 4 Negative (P1-4 / AC-49): omitting required V6 fields -> INVALID_REVIEW_REPORT
                for omitted_field in (
                    "design_language_card_sha256",
                    "s3_sha256",
                    "design_language_compliance",
                    "page_png_hashes",
                ):
                    incomplete_review = dict(valid_review)
                    incomplete_review.pop(omitted_field, None)
                    with self.assertRaises(EngineError, msg=f"Omitting {omitted_field} must fail") as ctx_omit:
                        save_review_report(ws, "run_e2e_pos", incomplete_review, strict=True)
                    self.assertEqual(ctx_omit.exception.code, "INVALID_REVIEW_REPORT")

                sr_res = save_review_report(ws, "run_e2e_pos", valid_review, strict=True)
                self.assertTrue(sr_res["ok"])
                dg = evaluate_delivery_gate(ws, "run_e2e_pos", require_isolated=True)
                self.assertEqual(dg["delivery_decision"], "PASS")

    def test_v5_corp_default_regression_and_vendor_untouched(self) -> None:
        verify_vendor_integrity()
        with tempfile.TemporaryDirectory() as td:
            ws = Path(td)
            fc = freeze_contract("corp-default", workspace_root=ws)
            self.assertNotIn("template_version", fc)
            ir = init_run(ws, "v5_reg_run", template_alias="corp-default", fact_gate="legacy_exempt")
            self.assertNotIn("template_version", ir)
            sp = save_plan(
                ws,
                "v5_reg_run",
                {
                    "plan_schema_version": "1.0",
                    "out_of_scope": ["Appendix"],
                    "slides": [{"slide_id": "s01", "title": "V5 Cover"}],
                },
            )
            self.assertTrue(sp["ok"])


if __name__ == "__main__":
    unittest.main()
