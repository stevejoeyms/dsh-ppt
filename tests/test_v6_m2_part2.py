from __future__ import annotations

import copy
import io
import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine.attestation import strip_review_tokens
from ppt_expert_engine.distill_pipeline import rerun_stage, run_v6_pipeline
from ppt_expert_engine.distill_preview import evaluate_v6_gate
from ppt_expert_engine.distill_trials import run_trials
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.security import file_sha256
from ppt_expert_engine.template_registry import (
    confirm_v6_template,
    get_template_readiness,
    load_registry,
)
from ppt_expert_engine.theme_derivation import (
    assert_derived_theme_confirmed,
    confirm_derived_theme,
    derive_theme,
)
from ppt_expert_engine.theme_validator import evaluate_theme_rules, validate_theme_config


def _valid_theme(theme_id: str = "acme-blue") -> dict:
    return {
        "theme_id": theme_id,
        "display_name": "Acme Blue",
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


def _make_source_pptx(out_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Executive Summary Q4"
    s1.placeholders[1].text = "Revenue grew 18% YoY across core enterprise accounts."
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Regional Breakdown"
    s2.placeholders[1].text = "APAC and EMEA expanded operating margin by 210 bps."
    prs.save(str(out_path))


def _dummy_renderer(pptx_path: Path, out_dir: Path) -> list[Path]:
    prs = Presentation(str(pptx_path))
    out_dir.mkdir(parents=True, exist_ok=True)
    paths: list[Path] = []
    for idx in range(max(1, len(prs.slides))):
        p = out_dir / f"slide_{idx + 1:03d}.png"
        Image.new("RGB", (640, 360), (240, 244, 248)).save(str(p), format="PNG")
        paths.append(p)
    return paths


class TestV6M2Part2(unittest.TestCase):
    def test_t23_theme_validator_raw_precision_and_locks(self) -> None:
        # 1. Raw-precision WCAG body text: #767776 on #FFFFFF has CR ~4.496 (< 4.5), #767676 has CR ~4.542 (>= 4.5)
        t_fail = _valid_theme("wcag-body-fail")
        t_fail["color_slots"]["surface"] = "#FFFFFF"
        t_fail["color_slots"]["text_muted"] = "#767776"
        with self.assertRaises(EngineError) as ctx:
            evaluate_theme_rules(t_fail)
        self.assertEqual(ctx.exception.code, "THEME_VALIDATION_FAILED")

        t_pass = _valid_theme("wcag-body-pass")
        t_pass["color_slots"]["surface"] = "#FFFFFF"
        t_pass["color_slots"]["text_muted"] = "#767676"
        res_pass = evaluate_theme_rules(t_pass)
        self.assertTrue(res_pass["passed"])

        # 2. Raw-precision WCAG large/graphic: #959595 on #FFFFFF has CR ~2.995 (< 3.0), #949494 has CR ~3.034 (>= 3.0)
        t_acc_fail = _valid_theme("wcag-acc-fail")
        t_acc_fail["color_slots"]["accent"] = "#959595"
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_acc_fail)

        t_acc_pass = _valid_theme("wcag-acc-pass")
        t_acc_pass["color_slots"]["accent"] = "#949494"
        self.assertTrue(evaluate_theme_rules(t_acc_pass)["passed"])

        # 3. Raw-precision BT.709 delta: (0,0,0) vs (56,0,0) => 11.9056 < 12; (57,0,0) => 12.1182 >= 12
        t_bt_fail = _valid_theme("bt-fail")
        t_bt_fail["color_slots"]["ibcs_pos"] = "#000000"
        t_bt_fail["color_slots"]["ibcs_neg"] = "#380000"  # 56
        t_bt_fail["dual_encoding"] = {"series_patterns_or_markers": True}
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_bt_fail)

        t_bt_pass = copy.deepcopy(t_bt_fail)
        t_bt_pass["color_slots"]["ibcs_neg"] = "#390000"  # 57
        self.assertTrue(evaluate_theme_rules(t_bt_pass)["passed"])

        # 4. NaN, malformed budget_ratio, non-bool series_patterns_or_markers, logo_rgb_locks
        t_nan = _valid_theme("nan-theme")
        t_nan["budget_ratio"]["accent"] = float("nan")
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_nan)

        t_str_bool = _valid_theme("str-bool")
        t_str_bool["dual_encoding"]["series_patterns_or_markers"] = "false"
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_str_bool)

        t_lock = _valid_theme("lock-test")
        with self.assertRaises(EngineError):
            validate_theme_config(t_lock, logo_rgb_locks={"accent": "#000000"})

        # 5. V6 9-slot schema & diagnostic mode
        v6_theme = {
            "theme_id": "v6-nine",
            "color_slots": {
                "primary": "#0F172A",
                "secondary": "#334155",
                "accent": "#1D4ED8",
                "bg_neutral": "#FFFFFF",
                "neutral": "#F8FAFC",
                "text_primary": "#0F172A",
                "text_muted": "#334155",
                "ibcs_pos": "#1E3A8A",
                "ibcs_neg": "#DC2626",
            },
            "budget_ratio": {"bg_neutral": 80, "neutral": 15, "accent": 5},
            "dual_encoding": {"series_patterns_or_markers": True},
        }
        self.assertTrue(evaluate_theme_rules(v6_theme)["passed"])
        diag = evaluate_theme_rules(t_fail, diagnostic=True)
        self.assertFalse(diag["passed"])
        self.assertTrue(len(diag["violations"]) > 0)

    def test_t23_run_trials_3_tiers_and_failures(self) -> None:
        theme = _valid_theme()
        modes = [{"expression_id": "exp_1"}, {"expression_id": "exp_2"}]
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / "trials"
            res = run_trials(modes, None, theme, out_dir)
            self.assertTrue(res["passed"])
            self.assertEqual(res["trial_render_count"], 6)
            self.assertEqual(len(res["trial_results"]), 6)

            # Crowded overflow -> TRIAL_LAYOUT_FAILED
            with self.assertRaises(EngineError) as ctx_ov:
                run_trials(
                    modes,
                    None,
                    theme,
                    out_dir,
                    layout_overrides={"exp_1": {"crowded": {"overflow": True}}},
                )
            self.assertEqual(ctx_ov.exception.code, "TRIAL_LAYOUT_FAILED")

            # Font floor breach -> TRIAL_LAYOUT_FAILED
            with self.assertRaises(EngineError) as ctx_fl:
                run_trials(
                    modes,
                    None,
                    theme,
                    out_dir,
                    layout_overrides={"exp_1": {"crowded": {"font_size_pt": 7.5}}},
                )
            self.assertEqual(ctx_fl.exception.code, "TRIAL_LAYOUT_FAILED")

            # Broken renderer -> TRIAL_RENDER_FAILED
            def bad_renderer(_p: Path, _d: Path) -> list[Path]:
                return []

            with self.assertRaises(EngineError) as ctx_ren:
                run_trials(modes, None, theme, out_dir, renderer=bad_renderer)
            self.assertEqual(ctx_ren.exception.code, "TRIAL_RENDER_FAILED")

    def test_t24_v6_pipeline_promotion_rollback_and_partial_rerun(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "corp_src.pptx"
            _make_source_pptx(src_pptx)

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_v6_1234",
            }
            with patch.dict(os.environ, env):
                res1 = run_v6_pipeline(
                    src_pptx,
                    "acme_v6",
                    entry="standard",
                    analysis_only=False,
                    theme_data=_valid_theme("acme-v6"),
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                self.assertTrue(res1["ok"])
                self.assertEqual(res1["revision"], "r_001")
                self.assertNotIn("review_token", json.dumps(res1))
                self.assertTrue(Path(res1["preview_pptx"]).is_file())
                self.assertTrue(Path(res1["health_image"]).is_file())

                # Verify preview_by_mode.pptx has NO ANALYSIS ONLY banner
                prev_prs = Presentation(res1["preview_pptx"])
                prev_texts = [
                    sh.text
                    for s in prev_prs.slides
                    for sh in s.shapes
                    if getattr(sh, "has_text_frame", False)
                ]
                self.assertFalse(any("ANALYSIS ONLY" in t for t in prev_texts))

                # Evaluate R/Y/G gate variants
                red_gate = evaluate_v6_gate(
                    {"coverage_ratio": 1.0, "expression_modes": [], "selected_variants": []},
                    {"sweep_passed": False, "clean_template_slide_count": 0},
                    {"passed": True},
                )
                self.assertEqual(red_gate["status"], "red")
                self.assertEqual(red_gate["error_code"], "TEMPLATE_RED_FLAGS")

                yellow_gate = evaluate_v6_gate(
                    {
                        "coverage_ratio": 1.0,
                        "expression_modes": [{"expression_id": "e1"}],
                        "selected_variants": [{"expression_id": "e1"}],
                        "warnings": [{"code": "VARIANT_SCARCITY", "message": "low"}],
                    },
                    {"sweep_passed": True, "clean_template_slide_count": 0},
                    {"passed": True},
                    track_manifest={"track_b_count": 1},
                )
                self.assertEqual(yellow_gate["status"], "yellow")
                self.assertEqual(yellow_gate["required_ack_codes"], ["TRACK_B", "VARIANT_SCARCITY"])

                # Confirm with wrong token -> INVALID_REVIEW_TOKEN
                with self.assertRaises(EngineError) as ctx_tok:
                    confirm_v6_template("acme_v6", "r_001", "wrong_tok")
                self.assertEqual(ctx_tok.exception.code, "INVALID_REVIEW_TOKEN")

                # Confirm r_001 -> production_ready
                req_acks = res1["gate"].get("required_ack_codes") or []
                conf1 = confirm_v6_template("acme_v6", "r_001", "tok_v6_1234", ack_codes=req_acks)
                self.assertEqual(conf1["production_state"], "production_ready")
                self.assertEqual(conf1["active_revision"], "r_001")
                prod_clean_sha = conf1["clean_template_sha256"]

                # Partial rerun R-COLOR: preserves s0..s4_cleaning & clean_template.pptx sha
                job_id = res1["job_id"]
                s4_before = file_sha256(Path(res1["job_dir"]) / "checkpoints" / "s4_cleaning.json")
                alt_theme = _valid_theme("acme-v6-dark")
                alt_theme["color_slots"]["accent"] = "#047857"
                rerun_res = rerun_stage(
                    "acme_v6",
                    job_id,
                    "R-COLOR",
                    theme_data=alt_theme,
                    allowed_roots=[tmp],
                )
                self.assertEqual(rerun_res["revision"], "r_002")
                self.assertEqual(rerun_res["executed_stages"], ["s5_theme_check", "s6_preview"])
                s4_after = file_sha256(Path(res1["job_dir"]) / "checkpoints" / "s4_cleaning.json")
                self.assertEqual(s4_before, s4_after)

                # Stale base revision -> REVISION_CONFLICT
                with self.assertRaises(EngineError) as ctx_rev:
                    confirm_v6_template(
                        "acme_v6",
                        "r_002",
                        "tok_v6_1234",
                        ack_codes=rerun_res["gate"].get("required_ack_codes") or [],
                        expected_base_revision="r_000",
                    )
                self.assertEqual(ctx_rev.exception.code, "REVISION_CONFLICT")

                # Failed --force promotion rolls back cleanly with zero change to r_001
                with self.assertRaises(EngineError):
                    confirm_v6_template(
                        "acme_v6",
                        "r_002",
                        "tok_v6_1234",
                        ack_codes=rerun_res["gate"].get("required_ack_codes") or [],
                        expected_base_revision="r_001",
                        force=True,
                        _fail_after_swap_for_test=True,
                    )
                reg = load_registry()
                self.assertEqual(reg["templates"]["acme_v6"]["active_revision"], "r_001")
                self.assertEqual(
                    file_sha256(Path(conf1["template_dir"]) / "clean_template.pptx"),
                    prod_clean_sha,
                )

                # Promote r_002 cleanly
                conf2 = confirm_v6_template(
                    "acme_v6",
                    "r_002",
                    "tok_v6_1234",
                    ack_codes=rerun_res["gate"].get("required_ack_codes") or [],
                    expected_base_revision="r_001",
                )
                self.assertEqual(conf2["active_revision"], "r_002")

    def test_t24_theme_derivation_t1_to_t3(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "corp_src.pptx"
            _make_source_pptx(src_pptx)

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_theme_99",
            }
            with patch.dict(os.environ, env):
                # Unconfirmed template -> TEMPLATE_NOT_CONFIRMED
                with self.assertRaises(EngineError) as ctx_unconf:
                    derive_theme("acme_td", "ocean", _valid_theme("ocean"))
                self.assertEqual(ctx_unconf.exception.code, "UNKNOWN_TEMPLATE_ALIAS")

                res = run_v6_pipeline(
                    src_pptx,
                    "acme_td",
                    entry="standard",
                    analysis_only=False,
                    theme_data=_valid_theme("base-theme"),
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                confirm_v6_template(
                    "acme_td",
                    res["revision"],
                    "tok_theme_99",
                    ack_codes=res["gate"].get("required_ack_codes") or [],
                )

                # Unchanged theme -> THEME_UNCHANGED
                with self.assertRaises(EngineError) as ctx_unch:
                    derive_theme("acme_td", "same", _valid_theme("base-theme"))
                self.assertEqual(ctx_unch.exception.code, "THEME_UNCHANGED")

                # Geometry drift -> THEME_GEOMETRY_DRIFT
                new_theme = _valid_theme("ocean")
                new_theme["color_slots"]["accent"] = "#0F766E"
                with self.assertRaises(EngineError) as ctx_drift:
                    derive_theme(
                        "acme_td",
                        "ocean",
                        new_theme,
                        _simulate_geometry_drift_for_test=True,
                    )
                self.assertEqual(ctx_drift.exception.code, "THEME_GEOMETRY_DRIFT")

                # Valid derivation -> 0 scans, 0 recluster, 0 llm, tokens_hash & geometry_hash preserved
                deriv = derive_theme("acme_td", "ocean", new_theme)
                self.assertEqual(deriv["source_scan_count"], 0)
                self.assertEqual(deriv["recluster_count"], 0)
                self.assertEqual(deriv["llm_call_count"], 0)
                self.assertEqual(deriv["tokens_hash"], res["tokens_hash"])
                self.assertEqual(deriv["geometry_hash"], res["geometry_hash"])
                self.assertNotEqual(deriv["effective_theme_hash"], res["tokens_hash"])
                self.assertFalse(deriv["confirmed"])

                # Before confirmation -> THEME_NOT_CONFIRMED
                with self.assertRaises(EngineError) as ctx_tnc:
                    assert_derived_theme_confirmed("acme_td", "ocean")
                self.assertEqual(ctx_tnc.exception.code, "THEME_NOT_CONFIRMED")

                # Confirm derived theme -> confirmed & selectable
                conf_t = confirm_derived_theme("acme_td", "ocean", "tok_theme_99")
                self.assertTrue(conf_t["confirmed"])
                self.assertTrue(conf_t["selectable"])
                confirmed_doc = assert_derived_theme_confirmed("acme_td", "ocean")
                self.assertEqual(confirmed_doc["status"], "confirmed")


if __name__ == "__main__":
    unittest.main()
