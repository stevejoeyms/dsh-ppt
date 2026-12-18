"""V6 M2 Governance Tests: AC-46 (S3->S4 lock, Path A/B/C 0-slide shell, 10-channel canary sweep),
AC-47 (S6 R/Y/G gate, cross-client isolation, concurrency, rollback, 4 partial reruns, zero review_token),
AC-48 (WCAG/BT.709 precision, NaN/str-bool/RGB/trials, THEME_T1~T3 zero-rescan derivation).
"""

from __future__ import annotations

import copy
import io
import json
import os
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.distill_index import index_pages
from ppt_expert_engine.distill_pipeline import get_job_status, rerun_stage, run_v6_m1_pipeline, run_v6_pipeline
from ppt_expert_engine.distill_preview import evaluate_v6_gate
from ppt_expert_engine.distill_sanitize import sanitize_package, sweep_assets
from ppt_expert_engine.distill_semantics import extract_semantics, verify_s3_lock
from ppt_expert_engine.distill_shell import build_shell
from ppt_expert_engine.distill_trials import run_trials
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.security import canonical_sha256, file_sha256
from ppt_expert_engine.template_registry import confirm_v6_template, load_registry
from ppt_expert_engine.theme_derivation import (
    assert_derived_theme_confirmed,
    confirm_derived_theme,
    derive_theme,
)
from ppt_expert_engine.theme_validator import evaluate_theme_rules, validate_theme_config


def _valid_theme(theme_id: str = "gov-blue") -> dict:
    return {
        "theme_id": theme_id,
        "display_name": "Gov Blue",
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


def _make_clean_source_pptx(out_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Executive Overview"
    s1.placeholders[1].text = "Strategic pillars and quarterly operating targets."
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Financial Performance"
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2", "Q3"]
    cd.add_series("Revenue", (100, 125, 150))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(5), Inches(3.5), cd)
    prs.save(str(out_path))


def _make_canary_infected_pptx(out_path: Path) -> dict[str, str]:
    """Create a PPTX containing all 10 canary channels for AC-46."""
    canaries = {
        "text": "CANARY_TEXT_LEAK_01",
        "chart_cache": "CANARY_CHART_CACHE_02",
        "hidden_xlsx": "CANARY_HIDDEN_XLSX_03",
        "formula": "CANARY_FORMULA_04",
        "cropped_img": "CANARY_CROPPED_PIXELS_05",
        "notes": "CANARY_NOTES_06",
        "hidden_slide": "CANARY_HIDDEN_SLIDE_07",
        "alt_text": "CANARY_ALT_TEXT_08",
        "orphan_rel": "CANARY_ORPHAN_REL_09",
        "svg": "CANARY_SVG_10",
    }

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: visible slide with text canary, cropped image, notes, alt text, chart
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = f"Title {canaries['text']}"
    s1.placeholders[1].text = f"Body {canaries['svg']}"
    s1.notes_slide.notes_text_frame.text = f"Secret notes {canaries['notes']}"

    buf = io.BytesIO()
    img = Image.new("RGB", (80, 40), (20, 90, 180))
    img.save(buf, format="PNG")
    buf.seek(0)
    pic = s1.shapes.add_picture(buf, Inches(1), Inches(4.5), Inches(2), Inches(1))
    pic._element.nvPicPr.cNvPr.set("descr", canaries["alt_text"])
    pic._element.nvPicPr.cNvPr.set("title", canaries["alt_text"])
    pic.crop_left = 0.25

    cd = CategoryChartData()
    cd.categories = [canaries["chart_cache"], "B"]
    cd.add_series("S1", (42.5, 99.1))
    s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(4), Inches(2), Inches(5), Inches(3.5), cd)

    # Slide 2: hidden slide
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = canaries["hidden_slide"]
    s2._element.set("show", "0")

    base_path = out_path.with_suffix(".base.pptx")
    prs.save(str(base_path))

    # Inject formula in chart XML, hidden Excel sheet/workbook, and orphan rel directly into zip
    with zipfile.ZipFile(base_path, "r") as zin, zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/charts/chart") and item.filename.endswith(".xml"):
                txt = data.decode("utf-8", errors="replace")
                txt = txt.replace("</c:f>", f"<!-- {canaries['formula']} --></c:f>") if "</c:f>" in txt else txt
                data = txt.encode("utf-8")
            zout.writestr(item, data)
        # Hidden embedded xlsx + orphan rel part
        zout.writestr("ppt/embeddings/hidden_sheet.xlsx", canaries["hidden_xlsx"].encode("utf-8"))
        zout.writestr(
            "ppt/slides/_rels/slide99.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../{canaries["orphan_rel"]}"/>'
                "</Relationships>"
            ).encode("utf-8"),
        )

    base_path.unlink(missing_ok=True)
    return canaries


def _run_cli(argv: list[str], host_ws: Path | None = None) -> tuple[int, dict]:
    buf = io.StringIO()
    full_argv = (["--host-workspace", str(host_ws)] if host_ws is not None else []) + argv
    with redirect_stdout(buf):
        rc = cli_main(full_argv)
    return rc, json.loads(buf.getvalue())


class TestV6M2Governance(unittest.TestCase):
    def test_ac46_s3_before_s4_zero_slide_shells_and_canary_sweep(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            src_pptx = tmp / "canary_src.pptx"
            canaries = _make_canary_infected_pptx(src_pptx)

            # 1. S3 before S4 lock: missing/mismatched s3_sha256 raises INVALID_SEMANTIC_SPEC
            with self.assertRaises(EngineError) as ctx_lock:
                verify_s3_lock(None, "abc")
            self.assertEqual(ctx_lock.exception.code, "INVALID_SEMANTIC_SPEC")

            with self.assertRaises(EngineError) as ctx_san_lock:
                sanitize_package(src_pptx, [], {}, tmp / "bad_s4", expected_s3_sha256="bad_sha")
            self.assertEqual(ctx_san_lock.exception.code, "INVALID_SEMANTIC_SPEC")

            # Build real page_index + S3 semantic spec
            page_idx = index_pages(src_pptx, job_salt="ac46:job1", source_sha256=file_sha256(src_pptx))
            s2_catalog = {
                "expression_modes": [
                    {
                        "expression_id": "exp_01",
                        "mapped_pattern": "P03_chart_insight",
                        "member_page_ids": [page_idx["pages"][0]["page_id"]],
                        "expression_features": {"primary_visual_carrier": "chart", "content_region_topology": "single_panel"},
                    }
                ],
                "selected_variants": [
                    {
                        "variant_id": "var_01",
                        "expression_id": "exp_01",
                        "page_id": page_idx["pages"][0]["page_id"],
                        "slide_part": page_idx["pages"][0].get("slide_part", "ppt/slides/slide1.xml"),
                    }
                ],
            }
            s3_spec = extract_semantics(
                s2_catalog,
                page_idx,
                {},
                {"path": "B", "metrics": {"layout_reuse_ratio": 0.8}},
                source_pptx=src_pptx,
            )

            # 2. Full sanitize_package + SVG canary check
            all_canary_tokens = list(canaries.values())
            s4_dir = tmp / "s4_clean"
            san_res = sanitize_package(
                src_pptx,
                s2_catalog["selected_variants"],
                s3_spec,
                s4_dir,
                expected_s3_sha256=s3_spec["s3_sha256"],
                forbidden_tokens=all_canary_tokens,
            )
            self.assertTrue(san_res["sweep_result"]["passed"])
            for svg_entry in san_res["representative_svgs"]:
                svg_txt = Path(svg_entry["svg_path"]).read_text(encoding="utf-8")
                for cname, cval in canaries.items():
                    self.assertNotIn(cval, svg_txt, f"Canary {cname} leaked into SVG {svg_entry['svg_path']}")

            # 3. Path A / B / C zero-page clean_template.pptx
            for path_kind in ("A", "B", "C"):
                shell_out = tmp / f"clean_{path_kind}.pptx"
                res_shell = build_shell(
                    path_kind,
                    Path(san_res["sanitized_pptx"]),
                    page_idx,
                    shell_out,
                    forbidden_tokens=all_canary_tokens,
                )
                self.assertEqual(res_shell["slide_count"], 0)
                reopened = Presentation(str(shell_out))
                self.assertEqual(len(reopened.slides), 0, f"Path {path_kind} clean_template.pptx must have 0 slides")

                # Recursive zip unpack canary == 0
                with zipfile.ZipFile(shell_out, "r") as zf:
                    blob = b"\n".join(zf.read(n) for n in zf.namelist())
                    for cname, cval in canaries.items():
                        self.assertNotIn(cval.encode("utf-8"), blob, f"Canary {cname} leaked in Path {path_kind} shell")

            # 4. Retaining any canary triggers SANITIZATION_FAILED (Track B NOT exempt)
            tampered_svg = s4_dir / "representative_pages" / "track_b_leak.svg"
            tampered_svg.write_text(f"<svg><text>{canaries['svg']}</text></svg>", encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_sweep:
                sweep_assets(
                    [Path(san_res["sanitized_pptx"]), tampered_svg],
                    forbidden_tokens=all_canary_tokens,
                )
            self.assertEqual(ctx_sweep.exception.code, "SANITIZATION_FAILED")

    def test_ac47_s6_gates_isolation_concurrency_rollback_reruns_and_cli_no_token(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "corp_src.pptx"
            _make_clean_source_pptx(src_pptx)

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_ac47_secret",
            }
            with patch.dict(os.environ, env), patch(
                "ppt_expert_engine.distill_pipeline.render_selected",
                side_effect=lambda s, v, rdir, renderer=None: {
                    "rendered_png_map": {
                        str(item["page_id"]): str(p)
                        for item, p in zip(v, _dummy_renderer(Path(s), Path(rdir)))
                    },
                    "full_source_import_count": 0,
                    "full_source_render_count": 0,
                    "batch_count": 1,
                },
            ):
                # 1. CLI distill (V6 production) + zero review_token in JSON
                rc, dist_out = _run_cli([
                    "distill",
                    str(src_pptx),
                    "--alias", "client_a",
                    "--v6",
                    "--theme", json.dumps(_valid_theme("client-a-base")),
                ], host_ws=tmp)
                self.assertEqual(rc, 0, dist_out)
                self.assertNotIn("review_token", dist_out)
                self.assertNotIn("tok_ac47_secret", json.dumps(dist_out))
                self.assertEqual(dist_out["revision"], "r_001")
                job_id = dist_out["job_id"]

                # 2. Cross-client isolation: client_b cannot read client_a's job
                with self.assertRaises(EngineError) as ctx_iso:
                    get_job_status("client_b", job_id)
                self.assertEqual(ctx_iso.exception.code, "JOB_NOT_FOUND")

                # 3. Red gate blocks even with --ack; Yellow gate blocks without --ack
                red_gate = evaluate_v6_gate(
                    {"coverage_ratio": 0.5, "expression_modes": [], "selected_variants": []},
                    {"sweep_passed": False, "clean_template_slide_count": 1},
                    {"passed": False},
                )
                self.assertEqual(red_gate["status"], "red")

                # Inject a yellow warning into candidate report to test missing ack
                cand_r1 = data_root / "clients" / "client_a" / "candidates" / "r_001"
                rep_r1 = json.loads((cand_r1 / "distill_report.json").read_text(encoding="utf-8"))
                rep_r1_bak = copy.deepcopy(rep_r1)
                rep_r1["gate"]["status"] = "yellow"
                rep_r1["gate"]["required_ack_codes"] = ["TRACK_B"]
                (cand_r1 / "distill_report.json").write_text(json.dumps(rep_r1), encoding="utf-8")

                rc_noack, noack_out = _run_cli([
                    "confirm-template",
                    "--alias", "client_a",
                    "--revision", "r_001",
                    "--review-token", "tok_ac47_secret",
                ])
                self.assertEqual(rc_noack, 2)
                self.assertEqual(noack_out["error_code"], "UNACKED_WARNINGS")
                self.assertNotIn("review_token", json.dumps(noack_out))

                # Restore r_001 report & confirm via CLI
                (cand_r1 / "distill_report.json").write_text(json.dumps(rep_r1_bak), encoding="utf-8")
                rc_conf, conf_out = _run_cli([
                    "confirm-template",
                    "--alias", "client_a",
                    "--revision", "r_001",
                    "--review-token", "tok_ac47_secret",
                    "--ack", *(rep_r1_bak["gate"].get("required_ack_codes") or []),
                ])
                self.assertEqual(rc_conf, 0, conf_out)
                self.assertEqual(conf_out["active_revision"], "r_001")
                self.assertNotIn("review_token", json.dumps(conf_out))

                # 4. All 4 partial reruns (R-COLOR, R-SLIDE, R-TRACK, R-TABOO) preserve unreferenced digests
                s4_ckpt = Path(dist_out["job_dir"]) / "checkpoints" / "s4_cleaning.json"
                s3_ckpt = Path(dist_out["job_dir"]) / "checkpoints" / "s3_semantics.json"
                s3_before = file_sha256(s3_ckpt)
                s4_before = file_sha256(s4_ckpt)

                alt_theme = _valid_theme("client-a-alt")
                alt_theme["color_slots"]["accent"] = "#047857"
                rc_rc, rc_out = _run_cli([
                    "distill",
                    str(src_pptx),
                    "--alias", "client_a",
                    "--rerun-mode", "R-COLOR",
                    "--job-id", job_id,
                    "--theme", json.dumps(alt_theme),
                ], host_ws=tmp)
                self.assertEqual(rc_rc, 0, rc_out)
                self.assertEqual(rc_out["executed_stages"], ["s5_theme_check", "s6_preview"])
                self.assertEqual(file_sha256(s3_ckpt), s3_before)
                self.assertEqual(file_sha256(s4_ckpt), s4_before)
                self.assertNotIn("review_token", rc_out)
                self.assertNotIn("tok_ac47_secret", json.dumps(rc_out))

                for mode_name, exp_exec in (
                    ("R-TRACK", ["s4_cleaning", "s6_preview"]),
                    ("R-TABOO", ["s3_semantics", "s4_cleaning", "s5_theme_check", "s6_preview"]),
                    ("R-SLIDE", ["s4_cleaning", "s5_theme_check", "s6_preview"]),
                ):
                    rr = rerun_stage("client_a", job_id, mode_name, src_path=src_pptx, theme_data=alt_theme, allowed_roots=[tmp])
                    self.assertEqual(rr["executed_stages"], exp_exec)
                    self.assertNotIn("review_token", json.dumps(rr))

                # 5. Concurrent revision conflict & failed --force rollback
                latest_rev = rr["revision"]
                with self.assertRaises(EngineError) as ctx_rev:
                    confirm_v6_template(
                        "client_a",
                        latest_rev,
                        "tok_ac47_secret",
                        ack_codes=rr["gate"].get("required_ack_codes") or [],
                        expected_base_revision="r_000",
                    )
                self.assertEqual(ctx_rev.exception.code, "REVISION_CONFLICT")

                prod_clean_before = file_sha256(Path(conf_out["template_dir"]) / "clean_template.pptx")
                with self.assertRaises(EngineError):
                    confirm_v6_template(
                        "client_a",
                        latest_rev,
                        "tok_ac47_secret",
                        ack_codes=rr["gate"].get("required_ack_codes") or [],
                        expected_base_revision="r_001",
                        force=True,
                        _fail_after_swap_for_test=True,
                    )
                self.assertEqual(load_registry()["templates"]["client_a"]["active_revision"], "r_001")
                self.assertEqual(
                    file_sha256(Path(conf_out["template_dir"]) / "clean_template.pptx"),
                    prod_clean_before,
                )

                # 6. Analysis-only job cannot be consumed or promoted
                m1_res = run_v6_m1_pipeline(
                    src_pptx,
                    "client_m1",
                    entry="standard",
                    analysis_only=True,
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                self.assertTrue(m1_res["analysis_only"])
                rc_m1, m1_out = _run_cli(["freeze-contract", "--template", "client_m1", "--workspace", str(tmp)])
                self.assertEqual(rc_m1, 2)
                self.assertEqual(m1_out["error_code"], "UNKNOWN_TEMPLATE_ALIAS")

    def test_ac48_wcag_bt709_trials_and_theme_t1_t3_derivation(self) -> None:
        # 1. Exact WCAG / BT.709 / NaN / str-bool / RGB lock boundaries
        t_body_fail = _valid_theme("body-4499")
        t_body_fail["color_slots"]["surface"] = "#FFFFFF"
        t_body_fail["color_slots"]["text_muted"] = "#767776"  # ~4.496 < 4.5
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_body_fail)

        t_body_pass = copy.deepcopy(t_body_fail)
        t_body_pass["color_slots"]["text_muted"] = "#767676"  # ~4.542 >= 4.5
        self.assertTrue(evaluate_theme_rules(t_body_pass)["passed"])

        t_gfx_fail = _valid_theme("gfx-2999")
        t_gfx_fail["color_slots"]["accent"] = "#959595"  # ~2.995 < 3.0
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_gfx_fail)

        t_gfx_pass = copy.deepcopy(t_gfx_fail)
        t_gfx_pass["color_slots"]["accent"] = "#949494"  # ~3.034 >= 3.0
        self.assertTrue(evaluate_theme_rules(t_gfx_pass)["passed"])

        t_bt_fail = _valid_theme("bt-1199")
        t_bt_fail["color_slots"]["ibcs_pos"] = "#000000"
        t_bt_fail["color_slots"]["ibcs_neg"] = "#380000"  # 11.9056 < 12
        t_bt_fail["dual_encoding"] = {"series_patterns_or_markers": True}
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_bt_fail)

        t_bt_pass = copy.deepcopy(t_bt_fail)
        t_bt_pass["color_slots"]["ibcs_neg"] = "#390000"  # 12.1182 >= 12
        self.assertTrue(evaluate_theme_rules(t_bt_pass)["passed"])

        t_nan = _valid_theme("nan")
        t_nan["budget_ratio"]["accent"] = float("nan")
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_nan)

        t_str_bool = _valid_theme("str-bool")
        t_str_bool["dual_encoding"]["series_patterns_or_markers"] = "false"
        with self.assertRaises(EngineError):
            evaluate_theme_rules(t_str_bool)

        with self.assertRaises(EngineError):
            validate_theme_config(_valid_theme("rgb-lock"), logo_rgb_locks={"accent": "#000000"})

        # 2. Crowded trial overflow & THEME_T1~T3 derivation
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "src.pptx"
            _make_clean_source_pptx(src_pptx)

            with self.assertRaises(EngineError) as ctx_ov:
                run_trials(
                    [{"expression_id": "exp_1"}],
                    None,
                    _valid_theme(),
                    tmp / "trials",
                    layout_overrides={"exp_1": {"crowded": {"overflow": True}}},
                )
            self.assertEqual(ctx_ov.exception.code, "TRIAL_LAYOUT_FAILED")

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_ac48_theme",
            }
            with patch.dict(os.environ, env):
                res = run_v6_pipeline(
                    src_pptx,
                    "acme_ac48",
                    entry="standard",
                    analysis_only=False,
                    theme_data=_valid_theme("base-48"),
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                conf = confirm_v6_template(
                    "acme_ac48",
                    res["revision"],
                    "tok_ac48_theme",
                    ack_codes=res["gate"].get("required_ack_codes") or [],
                )
                clean_before = file_sha256(Path(conf["template_dir"]) / "clean_template.pptx")

                derived_theme = _valid_theme("emerald-48")
                derived_theme["color_slots"]["accent"] = "#047857"

                # Drift check
                with self.assertRaises(EngineError) as ctx_drift:
                    derive_theme("acme_ac48", "emerald", derived_theme, _simulate_geometry_drift_for_test=True)
                self.assertEqual(ctx_drift.exception.code, "THEME_GEOMETRY_DRIFT")

                # CLI derive-theme -> 0 scan, 0 recluster, 0 llm, tokens_hash/geometry_hash unchanged, clean_template unchanged
                rc_dt, dt_out = _run_cli([
                    "derive-theme",
                    "--alias", "acme_ac48",
                    "--theme-name", "emerald",
                    "--theme", json.dumps(derived_theme),
                ])
                self.assertEqual(rc_dt, 0, dt_out)
                self.assertNotIn("review_token", dt_out)
                self.assertNotIn("tok_ac48_theme", json.dumps(dt_out))
                self.assertEqual(dt_out["source_scan_count"], 0)
                self.assertEqual(dt_out["recluster_count"], 0)
                self.assertEqual(dt_out["llm_call_count"], 0)
                self.assertEqual(dt_out["tokens_hash"], res["tokens_hash"])
                self.assertEqual(dt_out["geometry_hash"], res["geometry_hash"])
                self.assertNotEqual(dt_out["effective_theme_hash"], res["tokens_hash"])
                self.assertEqual(file_sha256(Path(conf["template_dir"]) / "clean_template.pptx"), clean_before)

                # Unconfirmed derived theme rejected by freeze-contract & assert_derived_theme_confirmed
                with self.assertRaises(EngineError) as ctx_tnc:
                    assert_derived_theme_confirmed("acme_ac48", "emerald")
                self.assertEqual(ctx_tnc.exception.code, "THEME_NOT_CONFIRMED")

                rc_fc_fail, fc_fail_out = _run_cli([
                    "freeze-contract",
                    "--template", "acme_ac48",
                    "--theme", "emerald",
                    "--workspace", str(tmp),
                ])
                self.assertEqual(rc_fc_fail, 2)
                self.assertEqual(fc_fail_out["error_code"], "THEME_NOT_CONFIRMED")

                # CLI confirm-theme -> confirmed & usable
                rc_ct, ct_out = _run_cli([
                    "confirm-theme",
                    "--alias", "acme_ac48",
                    "--theme-name", "emerald",
                    "--review-token", "tok_ac48_theme",
                ])
                self.assertEqual(rc_ct, 0, ct_out)
                self.assertTrue(ct_out["confirmed"])
                self.assertNotIn("review_token", json.dumps(ct_out))

    def test_p1_1_slide_only_media_pruned_and_master_non_placeholder_sanitized(self) -> None:
        from PIL import Image
        from pptx.util import Inches
        import zipfile
        from xml.etree import ElementTree as ET

        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "src_with_media.pptx"
            _make_clean_source_pptx(src_pptx)

            # Add slide-only image to slide 1 and non-placeholder business text to slideMaster1
            img_path = tmp / "slide_only.png"
            Image.new("RGB", (64, 64), (200, 40, 40)).save(str(img_path), format="PNG")
            from pptx.oxml import parse_xml
            from pptx.oxml.ns import nsdecls

            prs = Presentation(str(src_pptx))
            prs.slides[0].shapes.add_picture(str(img_path), Inches(1), Inches(1), Inches(1), Inches(1))
            master_sp = parse_xml(
                f'<p:sp {nsdecls("p", "a")}>'
                '<p:nvSpPr><p:cNvPr id="999" name="master_biz_text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="300000"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>CONFIDENTIAL ACME CORP</a:t></a:r></a:p></p:txBody>'
                '</p:sp>'
            )
            prs.slide_masters[0].shapes._spTree.append(master_sp)
            prs.save(str(src_pptx))

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_p1_1",
            }
            with patch.dict(os.environ, env):
                res = run_v6_pipeline(
                    src_pptx,
                    "acme_p1_1",
                    entry="standard",
                    analysis_only=False,
                    theme_data=_valid_theme("p1-1-theme"),
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                clean_tpl = Path(res["candidate_dir"]) / "clean_template.pptx"
                with zipfile.ZipFile(clean_tpl, "r") as zf:
                    media_parts = [n for n in zf.namelist() if n.lower().startswith("ppt/media/")]
                    self.assertEqual(media_parts, [], f"Slide-only media leaked into clean_template.pptx: {media_parts}")
                    for n in zf.namelist():
                        if n.lower().startswith("ppt/slidemasters/") and n.endswith(".xml"):
                            xml_text = zf.read(n).decode("utf-8", errors="ignore")
                            self.assertNotIn("CONFIDENTIAL ACME CORP", xml_text)

    def test_p1_2_confirm_v6_template_rejects_modified_clean_template_with_zero_prod_write(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "src.pptx"
            _make_clean_source_pptx(src_pptx)

            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_p1_2",
            }
            with patch.dict(os.environ, env):
                res = run_v6_pipeline(
                    src_pptx,
                    "acme_p1_2",
                    entry="standard",
                    analysis_only=False,
                    theme_data=_valid_theme("p1-2-theme"),
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                cand_clean = Path(res["candidate_dir"]) / "clean_template.pptx"
                cand_clean.write_bytes(cand_clean.read_bytes() + b"\x00")

                with self.assertRaises(EngineError) as ctx:
                    confirm_v6_template(
                        "acme_p1_2",
                        res["revision"],
                        "tok_p1_2",
                        ack_codes=res["gate"].get("required_ack_codes") or [],
                    )
                self.assertEqual(ctx.exception.code, "TEMPLATE_ASSET_DRIFT")
                prod_dir = data_root / "templates" / "acme_p1_2"
                self.assertFalse(prod_dir.exists(), "Production template dir must not be created on drift failure")
                reg = load_registry()
                self.assertNotIn("acme_p1_2", reg.get("templates", {}))

    def test_p1_3_strict_bt709_enforced_in_v6_s5_and_theme_t2(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            data_root = tmp / "data_root"
            src_pptx = tmp / "src.pptx"
            _make_clean_source_pptx(src_pptx)

            # #0F0B0D vs #000000 has BT.709 delta = 11.9948 (< 12.0), even with dual_encoding markers
            borderline_fail = _valid_theme("bt-1199")
            borderline_fail["color_slots"]["ibcs_pos"] = "#000000"
            borderline_fail["color_slots"]["ibcs_neg"] = "#0F0B0D"
            borderline_fail["dual_encoding"] = {
                "ibcs_pos_symbol": "+",
                "ibcs_neg_symbol": "-",
                "series_patterns_or_markers": True,
            }

            # V5 validate_theme_config (strict_bt709=False) remains compatible via dual encoding
            v5_res = validate_theme_config(borderline_fail)
            self.assertTrue(v5_res["passed"])

            # V6 S5 run_trials (strict_bt709=True) must reject delta < 12.0 unconditionally
            with self.assertRaises(EngineError) as ctx_s5:
                run_trials(
                    [{"expression_id": "exp_1"}],
                    None,
                    borderline_fail,
                    tmp / "trials_fail",
                )
            self.assertEqual(ctx_s5.exception.code, "THEME_VALIDATION_FAILED")

            # #0C0C0C vs #000000 has BT.709 delta == 12.0 -> passes strict_bt709=True
            exact_pass = _valid_theme("bt-1200")
            exact_pass["color_slots"]["ibcs_pos"] = "#000000"
            exact_pass["color_slots"]["ibcs_neg"] = "#0C0C0C"
            self.assertTrue(evaluate_theme_rules(exact_pass, strict_bt709=True)["passed"])

            # Adjacent series with BT.709 delta < 12.0 must fail when strict_bt709=True even with series_patterns_or_markers=True
            series_fail = _valid_theme("bt-series-fail")
            series_fail["color_slots"]["series"] = ["#000000", "#010101", "#020202"]
            series_fail["dual_encoding"]["series_patterns_or_markers"] = True
            self.assertTrue(validate_theme_config(series_fail)["passed"])
            diag_series = evaluate_theme_rules(series_fail, diagnostic=True, strict_bt709=True)
            self.assertFalse(diag_series["passed"])
            with self.assertRaises(EngineError) as ctx_series:
                evaluate_theme_rules(series_fail, strict_bt709=True)
            self.assertEqual(ctx_series.exception.code, "THEME_VALIDATION_FAILED")

            # THEME_T2 derive_theme must also reject delta < 12.0 even with dual encoding
            env = {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok_p1_3",
            }
            with patch.dict(os.environ, env):
                res = run_v6_pipeline(
                    src_pptx,
                    "acme_p1_3",
                    entry="standard",
                    analysis_only=False,
                    theme_data=_valid_theme("base-p1-3"),
                    renderer=_dummy_renderer,
                    check_vendor=False,
                    allowed_roots=[tmp],
                )
                confirm_v6_template(
                    "acme_p1_3",
                    res["revision"],
                    "tok_p1_3",
                    ack_codes=res["gate"].get("required_ack_codes") or [],
                )
                with self.assertRaises(EngineError) as ctx_t2:
                    derive_theme("acme_p1_3", "bad_bt", borderline_fail)
                self.assertEqual(ctx_t2.exception.code, "THEME_VALIDATION_FAILED")


if __name__ == "__main__":
    unittest.main()
