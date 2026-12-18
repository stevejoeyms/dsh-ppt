"""V5 adversarial & boundary tests for runtime paths, preflight, 0-token distill fidelity, and template confirmation gate (AC-33, AC-34, AC-35)."""

from __future__ import annotations

import contextlib
import io
import json
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import yaml
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from ppt_expert_engine.attestation import token_sha256
from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.contracts import freeze_contract
from ppt_expert_engine.distill import distill_template
from ppt_expert_engine.distill_geometry import (
    MAX_SOURCE_BYTES,
    catalog_layouts_and_families,
    check_source_budget,
    select_representative_pages,
)
from ppt_expert_engine.distill_style import analyze_template_style, check_native_wcag
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.preflight import run_preflight
from ppt_expert_engine.runtime_paths import check_path_budget, get_staging_root
from ppt_expert_engine.template_registry import (
    confirm_template,
    get_template_readiness,
    load_registry,
    reject_template,
    resolve_template_location,
)
from ppt_expert_engine.workflow import init_run


def _make_16_9_pptx(path: Path, slide_count: int = 1, custom_font: str | None = None) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    for idx in range(slide_count):
        layout = prs.slide_layouts[idx % min(2, len(prs.slide_layouts))]
        slide = prs.slides.add_slide(layout)
        if slide.shapes.title is not None:
            slide.shapes.title.text = f"Slide {idx + 1}"
            if custom_font and slide.shapes.title.text_frame.paragraphs:
                slide.shapes.title.text_frame.paragraphs[0].font.name = custom_font
        box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(2.0), Inches(3.0), Inches(1.2))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor(0x1B, 0x4B, 0x8A)
    prs.save(str(path))
    return path


class TestV5RuntimeAndDistill(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.ws = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _isolated_templates(self) -> Path:
        tdir = self.ws / "templates"
        tdir.mkdir(parents=True, exist_ok=True)
        src_corp = PROJECT_ROOT / "templates" / "corp-default"
        if src_corp.is_dir():
            shutil.copytree(src_corp, tdir / "corp-default")
        src_reg = PROJECT_ROOT / "templates" / "template_registry.yaml"
        if src_reg.is_file():
            shutil.copy2(src_reg, tdir / "template_registry.yaml")
        return tdir

    # ------------------------------------------------------------------
    # AC-33: Runtime paths, staging cross-volume, path budget, preflight
    # ------------------------------------------------------------------
    def test_ac33_runtime_paths_and_preflight(self) -> None:
        data_root = self.ws / "data"
        data_root.mkdir(parents=True, exist_ok=True)
        staging_dir = self.ws / "staging"
        staging_dir.mkdir(parents=True, exist_ok=True)

        # 1. Same-volume staging passes + probe_write cleans up
        with mock.patch.dict(os.environ, {"PPT_EXPERT_STAGING_ROOT": str(staging_dir)}):
            resolved_staging = get_staging_root(target_dir=data_root)
            self.assertEqual(resolved_staging, staging_dir.resolve())
            pb = check_path_budget(resolved_staging, worst_relative_len=80, max_len=240, probe_write=True)
            self.assertTrue(pb["ok"])
            self.assertTrue(pb["probe_ok"])
            self.assertEqual(list(resolved_staging.glob(".pb_*")), [])

        # 2. Cross-volume staging fails with STAGING_CROSS_VOLUME
        real_stat = os.stat

        def _fake_stat(path_arg: Path | str, *args, **kwargs):
            st = real_stat(path_arg, *args, **kwargs)
            p_str = str(path_arg)
            fake_dev = 9999 if "staging" in p_str else 1111
            return SimpleNamespace(
                st_mode=st.st_mode,
                st_ino=st.st_ino,
                st_dev=fake_dev,
                st_nlink=st.st_nlink,
                st_uid=st.st_uid,
                st_gid=st.st_gid,
                st_size=st.st_size,
                st_atime=st.st_atime,
                st_mtime=st.st_mtime,
                st_ctime=st.st_ctime,
            )

        with mock.patch.dict(os.environ, {"PPT_EXPERT_STAGING_ROOT": str(staging_dir)}):
            with mock.patch("ppt_expert_engine.runtime_paths.os.stat", side_effect=_fake_stat):
                with self.assertRaises(EngineError) as ctx_xvol:
                    get_staging_root(target_dir=data_root)
                self.assertEqual(ctx_xvol.exception.code, "STAGING_CROSS_VOLUME")

                # Preflight surfaces STAGING_CROSS_VOLUME in blocking_errors
                pf_xvol = run_preflight(workspace=self.ws, mode="all", data_root=data_root)
                self.assertFalse(pf_xvol["ok"])
                self.assertTrue(any(e["error_code"] == "STAGING_CROSS_VOLUME" for e in pf_xvol["blocking_errors"]))

        # 3. Exceeding 240 UTF-16 code units: WARN when enforce_budget=False (POSIX), PATH_BUDGET_EXCEEDED when enforce_budget=True
        pb_warn = check_path_budget(
            staging_dir,
            worst_relative_len=240,
            max_len=240,
            probe_write=False,
            enforce_budget=False,
        )
        self.assertTrue(pb_warn["ok"])
        self.assertEqual(pb_warn["status"], "WARN")
        self.assertEqual(pb_warn["error_code"], "PATH_BUDGET_EXCEEDED")

        with self.assertRaises(EngineError) as ctx_budget:
            check_path_budget(
                staging_dir,
                worst_relative_len=240,
                max_len=240,
                probe_write=False,
                enforce_budget=True,
            )
        self.assertEqual(ctx_budget.exception.code, "PATH_BUDGET_EXCEEDED")

        # 4. Normal run_preflight returns structured checks[]
        pf = run_preflight(workspace=self.ws, mode="all", data_root=data_root)
        check_names = {c["name"] for c in pf["checks"]}
        for expected in (
            "python_runtime",
            "python_embedded_pth",
            "python_imports",
            "vendor_integrity",
            "renderer",
            "cjk_fonts",
            "data_root_budget",
            "staging_root_budget",
            "workspace_budget",
        ):
            self.assertIn(expected, check_names)
        self.assertIsInstance(pf["warnings"], list)
        self.assertIsInstance(pf["blocking_errors"], list)

    # ------------------------------------------------------------------
    # AC-34: Source budget, cross-master geometry_families, style, health
    # ------------------------------------------------------------------
    def test_ac34_source_budget_geometry_families_and_style(self) -> None:
        tdir = self._isolated_templates()

        # 1. >20 slides rejected BEFORE calling vendor ppt-master (zero registry/dir side effects)
        pptx_21 = _make_16_9_pptx(self.ws / "too_many_slides.pptx", slide_count=21)
        reg_before = (tdir / "template_registry.yaml").read_bytes()
        with mock.patch("ppt_expert_engine.distill._templates_dir", return_value=tdir):
            with mock.patch("ppt_expert_engine.distill.run_ppt_master_script") as mock_vendor:
                with self.assertRaises(EngineError) as ctx_21:
                    distill_template(pptx_21, alias="too-many-slides", allowed_roots=[self.ws])
                self.assertEqual(ctx_21.exception.code, "SOURCE_BUDGET_EXCEEDED")
                mock_vendor.assert_not_called()
        self.assertFalse((tdir / "too-many-slides").exists())
        self.assertEqual((tdir / "template_registry.yaml").read_bytes(), reg_before)

        # 2. >4 masters, >64 layouts, >128 MiB rejected by check_source_budget
        sample_pptx = _make_16_9_pptx(self.ws / "sample.pptx", slide_count=2)

        fake_5_masters = SimpleNamespace(
            slides=[object()],
            slide_masters=[SimpleNamespace(slide_layouts=[object()]) for _ in range(5)],
        )
        with self.assertRaises(EngineError) as ctx_m:
            check_source_budget(sample_pptx, prs=fake_5_masters)
        self.assertEqual(ctx_m.exception.code, "SOURCE_BUDGET_EXCEEDED")

        fake_65_layouts = SimpleNamespace(
            slides=[object()],
            slide_masters=[SimpleNamespace(slide_layouts=[object()] * 65)],
        )
        with self.assertRaises(EngineError) as ctx_l:
            check_source_budget(sample_pptx, prs=fake_65_layouts)
        self.assertEqual(ctx_l.exception.code, "SOURCE_BUDGET_EXCEEDED")

        real_stat = Path.stat

        sample_resolved = sample_pptx.resolve()

        def _fake_big_stat(path_obj: Path, *args, **kwargs):
            st = real_stat(path_obj, *args, **kwargs)
            if path_obj.name == sample_resolved.name:
                attrs = {k: getattr(st, k) for k in dir(st) if k.startswith("st_") and k != "st_size"}
                attrs["st_size"] = MAX_SOURCE_BYTES + 1
                return SimpleNamespace(**attrs)
            return st

        with mock.patch.object(Path, "stat", _fake_big_stat):
            with self.assertRaises(EngineError) as ctx_sz:
                check_source_budget(sample_pptx)
            self.assertEqual(ctx_sz.exception.code, "SOURCE_BUDGET_EXCEEDED")
            with mock.patch("ppt_expert_engine.distill._templates_dir", return_value=tdir):
                with mock.patch("ppt_expert_engine.distill.Presentation") as mock_pres:
                    with self.assertRaises(EngineError) as ctx_distill_sz:
                        distill_template(sample_pptx, alias="too-big-file", allowed_roots=[self.ws])
                    self.assertEqual(ctx_distill_sz.exception.code, "SOURCE_BUDGET_EXCEEDED")
                    mock_pres.assert_not_called()

        # 3. Cross-master geometry_families: identical across masters merge, swapped roles stay distinct
        def _ph(role: str, idx: int, left: int, top: int, width: int, height: int):
            return SimpleNamespace(
                placeholder_format=SimpleNamespace(type=role, idx=idx),
                left=left,
                top=top,
                width=width,
                height=height,
            )

        lay_m0_a = SimpleNamespace(
            name="Title Content",
            placeholders=[_ph("TITLE", 0, 100, 100, 800, 100), _ph("BODY", 1, 100, 250, 800, 400)],
        )
        lay_m1_a = SimpleNamespace(
            name="Title Content Copy",
            placeholders=[_ph("TITLE", 0, 100, 100, 800, 100), _ph("BODY", 1, 100, 250, 800, 400)],
        )
        lay_m1_swapped = SimpleNamespace(
            name="Swapped Title Body",
            placeholders=[_ph("BODY", 0, 100, 100, 800, 100), _ph("TITLE", 1, 100, 250, 800, 400)],
        )
        fake_multi_master = SimpleNamespace(
            slide_masters=[
                SimpleNamespace(slide_layouts=[lay_m0_a]),
                SimpleNamespace(slide_layouts=[lay_m1_a, lay_m1_swapped]),
            ]
        )
        dedup = catalog_layouts_and_families(fake_multi_master)
        self.assertEqual(dedup["raw_layout_count"], 3)
        self.assertEqual(dedup["geometry_family_count"], 2)
        merged = [f for f in dedup["geometry_families"] if f["member_count"] == 2]
        self.assertEqual(len(merged), 1)
        self.assertEqual(merged[0]["master_indices"], [0, 1])

        # 4. Style analysis: OOXML color/WCAG/font downgrades
        font_pptx = _make_16_9_pptx(self.ws / "font_deck.pptx", slide_count=10, custom_font="UnknownCorpDisplay")
        prs_10 = Presentation(str(font_pptx))
        style = analyze_template_style(
            prs_10,
            native_theme={
                "color_slots": {
                    "bg": "#FFFFFF",
                    "surface": "#F4F6F9",
                    "text_primary": "#D1D5DB",  # Low contrast on #FFFFFF
                    "text_muted": "#4A5568",
                    "accent": "#1B4B8A",
                    "ibcs_pos": "#1E6F50",
                    "ibcs_neg": "#B83227",
                }
            },
        )
        self.assertFalse(style["wcag_report"]["ok"])
        self.assertTrue(any(w["code"] == "WCAG_CONTRAST_LOW" for w in style["wcag_report"]["warnings"]))
        self.assertTrue(any(d["source_font"] == "UnknownCorpDisplay" for d in style["font_downgrades"]))

        # 5. <= 6 representative pages + template_health.png from distill_template
        dedup_10 = catalog_layouts_and_families(prs_10)
        reps = select_representative_pages(prs_10, dedup_10["layout_instances"], dedup_10["geometry_families"], max_pages=6)
        self.assertLessEqual(len(reps), 6)
        self.assertGreaterEqual(len(reps), 1)
        self.assertTrue(all("selection_reason" in r for r in reps))

        with mock.patch("ppt_expert_engine.distill._templates_dir", return_value=tdir):
            res_distill = distill_template(font_pptx, alias="v5-style-tpl", allowed_roots=[self.ws])
        self.assertTrue(res_distill["ok"])
        health_png = tdir / "v5-style-tpl" / "template_health.png"
        self.assertTrue(health_png.is_file())
        with Image.open(health_png) as im:
            self.assertGreater(im.width, 100)
            self.assertGreater(im.height, 100)

    # ------------------------------------------------------------------
    # AC-35: Template confirmation gate, force rollback, legacy_v4 compat
    # ------------------------------------------------------------------
    def test_ac35_template_confirmation_force_rollback_and_legacy_v4(self) -> None:
        data_root = self.ws / "data_ac35"
        tdir = data_root / "templates"
        tdir.mkdir(parents=True, exist_ok=True)
        src_corp = PROJECT_ROOT / "templates" / "corp-default"
        if src_corp.is_dir():
            shutil.copytree(src_corp, tdir / "corp-default")
        src_reg = PROJECT_ROOT / "templates" / "template_registry.yaml"
        if src_reg.is_file():
            shutil.copy2(src_reg, tdir / "template_registry.yaml")
        src_pptx = _make_16_9_pptx(self.ws / "confirm_src.pptx", slide_count=2)

        with mock.patch.dict(
            os.environ,
            {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1",
                "PPT_EXPERT_SKIP_HEALTH_RENDER": "1",
            },
        ):
            # 1. Distill puts template in review_pending (not yet selectable)
            res = distill_template(src_pptx, alias="v5-confirm-tpl", allowed_roots=[self.ws])
            self.assertTrue(res["ok"])
            self.assertEqual(res["production_state"], "review_pending")
            self.assertFalse(res["selectable"])
            self.assertNotIn("review_token", res)
            report = json.loads((tdir / "v5-confirm-tpl" / "distill_report.json").read_text(encoding="utf-8"))
            ack_codes = [
                str(w["code"]).strip()
                for w in (report.get("warnings") or [])
                if isinstance(w, dict) and str(w.get("code") or "").strip()
            ]

            # 2. freeze_contract and init_run both fail with TEMPLATE_NOT_CONFIRMED before confirm_template
            with self.assertRaises(EngineError) as ctx_fc:
                freeze_contract(
                    "v5-confirm-tpl",
                    theme_id="corp-navy",
                    preset_id="consulting-async",
                    output_path=self.ws / "c_unconfirmed.json",
                    workspace_root=self.ws,
                )
            self.assertEqual(ctx_fc.exception.code, "TEMPLATE_NOT_CONFIRMED")

            with self.assertRaises(EngineError) as ctx_ir:
                init_run(
                    self.ws,
                    "run_unconfirmed",
                    template_alias="v5-confirm-tpl",
                    theme_id="corp-navy",
                    preset_id="consulting-async",
                )
            self.assertEqual(ctx_ir.exception.code, "TEMPLATE_NOT_CONFIRMED")
            self.assertFalse((self.ws / ".ppt-expert" / "runs" / "run_unconfirmed").exists())

            # 3. Wrong review token rejected with INVALID_REVIEW_TOKEN
            with self.assertRaises(EngineError) as ctx_tok:
                confirm_template("v5-confirm-tpl", "wrong-token-value", ack_codes=ack_codes)
            self.assertEqual(ctx_tok.exception.code, "INVALID_REVIEW_TOKEN")

            # 3b. Missing ack_codes when warnings exist rejected with UNACKED_WARNINGS
            warn_pptx = _make_16_9_pptx(self.ws / "warn_src.pptx", slide_count=2, custom_font="UnknownCorpDisplay")
            distill_template(warn_pptx, alias="v5-warn-tpl", allowed_roots=[self.ws])
            warn_report = json.loads((tdir / "v5-warn-tpl" / "distill_report.json").read_text(encoding="utf-8"))
            warn_codes = [w["code"] for w in warn_report.get("warnings", []) if isinstance(w, dict) and w.get("code")]
            self.assertTrue(warn_codes)
            with self.assertRaises(EngineError) as ctx_unacked:
                confirm_template("v5-warn-tpl", "testtok1")
            self.assertEqual(ctx_unacked.exception.code, "UNACKED_WARNINGS")
            conf_warn = confirm_template("v5-warn-tpl", "testtok1", ack_codes=warn_codes)
            self.assertTrue(conf_warn["ok"])

            # 3c. reject_template (Python + CLI) marks template rejected and blocks freeze_contract / init_run
            buf_err = io.StringIO()
            with contextlib.redirect_stdout(buf_err):
                rc_bad_rej = cli_main(
                    ["reject-template", "--alias", "v5-warn-tpl", "--review-token", "wrong-tok", "--reason", "bad colors"]
                )
            self.assertEqual(rc_bad_rej, 2)
            self.assertEqual(json.loads(buf_err.getvalue())["error_code"], "INVALID_REVIEW_TOKEN")

            buf_ok = io.StringIO()
            with contextlib.redirect_stdout(buf_ok):
                rc_ok_rej = cli_main(
                    ["reject-template", "--alias", "v5-warn-tpl", "--review-token", "testtok1", "--reason", "bad colors"]
                )
            self.assertEqual(rc_ok_rej, 0)
            cli_rej = json.loads(buf_ok.getvalue())
            self.assertTrue(cli_rej["ok"])
            self.assertEqual(cli_rej["production_state"], "rejected")
            self.assertFalse(cli_rej["selectable"])
            self.assertEqual(cli_rej["reason"], "bad colors")

            rej = reject_template("v5-warn-tpl", reason="contrast too low", reviewer="qa-lead")
            self.assertTrue(rej["ok"])
            self.assertEqual(rej["production_state"], "rejected")
            self.assertFalse(rej["selectable"])
            with self.assertRaises(EngineError) as ctx_rej:
                freeze_contract(
                    "v5-warn-tpl",
                    theme_id="corp-navy",
                    preset_id="consulting-async",
                    output_path=self.ws / "c_rejected.json",
                    workspace_root=self.ws,
                )
            self.assertEqual(ctx_rej.exception.code, "TEMPLATE_NOT_CONFIRMED")

            with self.assertRaises(EngineError) as ctx_ir_rej:
                init_run(
                    self.ws,
                    "run_rejected",
                    template_alias="v5-warn-tpl",
                    theme_id="corp-navy",
                    preset_id="consulting-async",
                )
            self.assertEqual(ctx_ir_rej.exception.code, "TEMPLATE_NOT_CONFIRMED")
            self.assertFalse((self.ws / ".ppt-expert" / "runs" / "run_rejected").exists())

            # 3d. confirm_template must not trust render_skipped_for_test in report without env var
            with mock.patch.dict(os.environ, {"PPT_EXPERT_SKIP_HEALTH_RENDER": ""}):
                with self.assertRaises(EngineError) as ctx_health:
                    confirm_template("v5-confirm-tpl", "testtok1", ack_codes=ack_codes)
                self.assertEqual(ctx_health.exception.code, "HEALTH_RENDER_REQUIRED")

            # 4. Valid confirm_template promotes to production_ready and unblocks freeze_contract + init_run
            conf = confirm_template("v5-confirm-tpl", "testtok1", ack_codes=ack_codes, reviewer="qa-lead")
            self.assertTrue(conf["ok"])
            self.assertEqual(conf["production_state"], "production_ready")
            self.assertTrue(conf["selectable"])

            fc_ok = freeze_contract(
                "v5-confirm-tpl",
                theme_id="corp-navy",
                preset_id="consulting-async",
                output_path=self.ws / "c_confirmed.json",
                workspace_root=self.ws,
            )
            self.assertTrue(fc_ok["ok"])

            ir_ok = init_run(
                self.ws,
                "run_confirmed",
                template_alias="v5-confirm-tpl",
                theme_id="corp-navy",
                preset_id="consulting-async",
            )
            self.assertTrue(ir_ok["ok"])

            # 5. --force failure preserves old template files & registry entry
            old_review_bytes = (tdir / "v5-confirm-tpl" / "template_review.json").read_bytes()
            old_reg_bytes = (tdir / "template_registry.yaml").read_bytes()
            corrupt_pptx = self.ws / "corrupt_force.pptx"
            with zipfile.ZipFile(corrupt_pptx, "w") as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("ppt/vbaProject.bin", b"VBA")
            with self.assertRaises(EngineError) as ctx_force:
                distill_template(corrupt_pptx, alias="v5-confirm-tpl", force=True, allowed_roots=[self.ws])
            self.assertEqual(ctx_force.exception.code, "UNSUPPORTED_MACRO_FORMAT")
            self.assertEqual((tdir / "v5-confirm-tpl" / "template_review.json").read_bytes(), old_review_bytes)
            self.assertEqual((tdir / "template_registry.yaml").read_bytes(), old_reg_bytes)

            # 6. corp-default legacy_v4 compatibility + LEGACY_V4_ALLOWLIST anti-downgrade
            reg = load_registry(tdir)
            sel_corp = get_template_readiness("corp-default", reg["templates"]["corp-default"], templates_dir=tdir)
            self.assertEqual(sel_corp["production_state"], "legacy_v4")
            self.assertTrue(sel_corp["selectable"])

            # Non-allowlisted entry without v5_revision cannot downgrade to legacy_v4
            fake_non_allowlisted = {
                "alias": "rogue-legacy",
                "tokens_hash": reg["templates"]["corp-default"]["tokens_hash"],
            }
            sel_rogue = get_template_readiness("rogue-legacy", fake_non_allowlisted, templates_dir=tdir)
            self.assertEqual(sel_rogue["production_state"], "review_pending")
            self.assertFalse(sel_rogue["selectable"])

            # Allowlisted alias with mismatched tokens_hash cannot downgrade to legacy_v4
            tampered_corp = dict(reg["templates"]["corp-default"])
            tampered_corp["tokens_hash"] = "0" * 64
            sel_tampered = get_template_readiness("corp-default", tampered_corp, templates_dir=tdir)
            self.assertEqual(sel_tampered["production_state"], "review_pending")
            self.assertFalse(sel_tampered["selectable"])

            fc_corp = freeze_contract(
                "corp-default",
                theme_id="corp-navy",
                preset_id="consulting-async",
                output_path=self.ws / "c_corp.json",
                workspace_root=self.ws,
            )
            self.assertTrue(fc_corp["ok"])
            ir_corp = init_run(
                self.ws,
                "run_corp_legacy",
                template_alias="corp-default",
                theme_id="corp-navy",
                preset_id="consulting-async",
            )
            self.assertTrue(ir_corp["ok"])

    # ------------------------------------------------------------------
    # AC-39: clean_template slide count == 0 and split metrics
    # ------------------------------------------------------------------
    def test_ac39_clean_template_slide_count_and_split_metrics(self) -> None:
        data_root = self.ws / "data_ac39"
        tdir = data_root / "templates"
        tdir.mkdir(parents=True, exist_ok=True)
        src_pptx = _make_16_9_pptx(self.ws / "multi_slide_src.pptx", slide_count=3)

        with mock.patch.dict(
            os.environ,
            {"PPT_EXPERT_DATA_ROOT": str(data_root), "PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1"},
        ):
            res = distill_template(src_pptx, alias="v5-ac39-tpl", allowed_roots=[self.ws])
        self.assertTrue(res["ok"])
        self.assertEqual(res["source_slide_count"], 3)
        self.assertEqual(res["clean_template_slide_count"], 0)
        self.assertGreaterEqual(res["layout_instance_count"], 1)

        clean_prs = Presentation(str(tdir / "v5-ac39-tpl" / "clean_template.pptx"))
        self.assertEqual(len(clean_prs.slides), 0)

        report = json.loads((tdir / "v5-ac39-tpl" / "distill_report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["source_slide_count"], 3)
        self.assertEqual(report["clean_template_slide_count"], 0)
        self.assertEqual(report["layout_instance_count"], res["layout_instance_count"])

    # ------------------------------------------------------------------
    # AC-40: Layered template roots (builtin + data_root) & get-asset
    # ------------------------------------------------------------------
    def test_ac40_layered_template_roots_and_get_asset(self) -> None:
        data_root = self.ws / "data_ac40_empty"
        data_root.mkdir(parents=True, exist_ok=True)
        src_pptx = _make_16_9_pptx(self.ws / "layered_src.pptx", slide_count=2)

        with mock.patch.dict(
            os.environ,
            {
                "PPT_EXPERT_DATA_ROOT": str(data_root),
                "PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1",
                "PPT_EXPERT_SKIP_HEALTH_RENDER": "1",
            },
        ):
            # Built-in corp-default is still visible when data_root/templates is empty
            reg = load_registry()
            self.assertIn("corp-default", reg["templates"])
            corp_dir, corp_kind = resolve_template_location("corp-default")
            self.assertTrue(corp_dir.is_dir())
            self.assertEqual(corp_kind, "builtin")

            builtin_contract_path = self.ws / "contract_builtin.json"
            freeze_contract(
                "corp-default",
                theme_id="corp-navy",
                preset_id="consulting-async",
                output_path=builtin_contract_path,
                workspace_root=self.ws,
            )
            builtin_contract = json.loads(builtin_contract_path.read_text(encoding="utf-8"))
            self.assertEqual(builtin_contract["brand_projection"]["template_shell"]["template_root_kind"], "builtin")

            # Distill custom template into writable data_root
            distill_template(src_pptx, alias="custom-layered", allowed_roots=[self.ws])
            report = json.loads((data_root / "templates" / "custom-layered" / "distill_report.json").read_text(encoding="utf-8"))
            acks = [w["code"] for w in report.get("warnings", []) if isinstance(w, dict) and w.get("code")]
            confirm_template("custom-layered", "testtok1", ack_codes=acks)

            custom_dir, custom_kind = resolve_template_location("custom-layered")
            self.assertTrue(custom_dir.is_dir())
            self.assertEqual(custom_kind, "data")

            data_contract_path = self.ws / "contract_data.json"
            freeze_contract(
                "custom-layered",
                theme_id="corp-navy",
                preset_id="consulting-async",
                output_path=data_contract_path,
                workspace_root=self.ws,
            )
            data_contract = json.loads(data_contract_path.read_text(encoding="utf-8"))
            self.assertEqual(data_contract["brand_projection"]["template_shell"]["template_root_kind"], "data")

            # get-asset resolves both builtin and data templates
            import io
            from contextlib import redirect_stdout

            for alias_name, asset_rel in (
                ("corp-default", "templates/corp-default/tokens.json"),
                ("custom-layered", "templates/custom-layered/tokens.json"),
            ):
                buf = io.StringIO()
                with redirect_stdout(buf):
                    rc = cli_main(["get-asset", "--path", asset_rel])
                self.assertEqual(rc, 0)
                payload = json.loads(buf.getvalue())
                self.assertTrue(payload["ok"])
                self.assertEqual(json.loads(payload["content"])["alias"], alias_name)

    # ------------------------------------------------------------------
    # AC-43: No plaintext review_token in distill JSON output or artifacts
    # ------------------------------------------------------------------
    def test_ac43_no_plaintext_review_token_in_distill_json(self) -> None:
        data_root = self.ws / "data_ac43"
        tdir = data_root / "templates"
        tdir.mkdir(parents=True, exist_ok=True)
        src_pptx = _make_16_9_pptx(self.ws / "ac43_src.pptx", slide_count=2)

        with mock.patch.dict(
            os.environ,
            {"PPT_EXPERT_DATA_ROOT": str(data_root), "PPT_EXPERT_TEST_REVIEW_TOKEN": "tok-secret-43"},
        ):
            res = distill_template(src_pptx, alias="v5-ac43-tpl", allowed_roots=[self.ws])
        self.assertTrue(res["ok"])
        self.assertNotIn("review_token", res)
        self.assertNotIn("tok-secret-43", json.dumps(res))

        report_text = (tdir / "v5-ac43-tpl" / "distill_report.json").read_text(encoding="utf-8")
        report = json.loads(report_text)
        self.assertNotIn("review_token", report)
        self.assertNotIn("tok-secret-43", report_text)
        self.assertEqual(report["review_token_sha256"], token_sha256("tok-secret-43"))

        reg_text = (tdir / "template_registry.yaml").read_text(encoding="utf-8")
        self.assertNotIn("tok-secret-43", reg_text)


if __name__ == "__main__":
    unittest.main()
