"""Comprehensive unit, contract, and real PPTX E2E tests for V6 M1 distillation (add-v6-case-deck-distillation)."""

from __future__ import annotations

import contextlib
import io
import json
import os
import posixpath
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches
from xml.etree import ElementTree as ET

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from ppt_expert_engine.attestation import strip_review_tokens
from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.contracts import freeze_contract
from ppt_expert_engine.distill import distill_template
from ppt_expert_engine.distill_catalog import build_catalog, verify_coverage
from ppt_expert_engine.distill_geometry import (
    MAX_MASTER_COUNT,
    MAX_RAW_LAYOUT_COUNT,
    MAX_SLIDE_COUNT,
    MAX_SOURCE_BYTES,
    check_entry_budget,
)
from ppt_expert_engine.distill_index import index_pages, preflight_source, triage
from ppt_expert_engine.distill_pipeline import get_job_status, run_v6_m1_pipeline
from ppt_expert_engine.distill_preview import build_preview_deck, evaluate_m1_gate
from ppt_expert_engine.distill_render import MAX_RENDER_BATCH_SIZE, build_subset_package, render_selected
from ppt_expert_engine.distill_store import commit_stage, resume_job
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.runtime_paths import get_clients_root, get_data_templates_dir, get_staging_root
from ppt_expert_engine.security import file_sha256
from ppt_expert_engine.template_registry import confirm_template, load_registry
from ppt_expert_engine.workflow import init_run


def _make_16_9_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _make_4_3_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(7.5)
    return prs


def _make_stub_png(path: Path, color: tuple[int, int, int] = (30, 64, 175)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (320, 180), color).save(path, format="PNG")
    return path


def _spy_renderer_factory(calls: list[dict[str, object]]):
    def _render(pptx_path: Path, work_dir: Path) -> list[Path]:
        prs = Presentation(str(pptx_path))
        slide_count = len(prs.slides)
        calls.append({"pptx": str(pptx_path), "slide_count": slide_count})
        out: list[Path] = []
        for idx in range(slide_count):
            png = work_dir / f"slide-{idx + 1:02d}.png"
            _make_stub_png(png, color=(20 + (idx * 25) % 200, 80, 160))
            out.append(png)
        return out

    return _render


def _mark_slide_hidden(pptx_path: Path, slide_numbers_1based: set[int]) -> None:
    """Set show='0' on specific slide XMLs inside a .pptx archive."""
    tmp = pptx_path.with_suffix(".tmp.pptx")
    target_names = {f"ppt/slides/slide{n}.xml" for n in slide_numbers_1based}
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in target_names:
                root = ET.fromstring(data)
                root.set("show", "0")
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(info, data)
    os.replace(tmp, pptx_path)


def _inject_zip_xxe(src_pptx: Path, out_pptx: Path) -> Path:
    tmp = out_pptx.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/slides/slide1.xml":
                data = (
                    b'<?xml version="1.0" encoding="UTF-8"?>'
                    b'<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
                    b"<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">&xxe;</p:sld>"
                )
            zout.writestr(info, data)
    os.replace(tmp, out_pptx)
    return out_pptx


def _inject_external_rel(src_pptx: Path, out_pptx: Path) -> Path:
    tmp = out_pptx.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/slides/_rels/slide1.xml.rels":
                data = (
                    b'<?xml version="1.0" encoding="UTF-8"?>'
                    b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    b'<Relationship Id="rId99" '
                    b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                    b'Target="https://evil.example/payload" TargetMode="External"/>'
                    b"</Relationships>"
                )
            zout.writestr(info, data)
    os.replace(tmp, out_pptx)
    return out_pptx


def _inject_macro_member(src_pptx: Path, out_pptx: Path) -> Path:
    tmp = out_pptx.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr("ppt/vbaProject.bin", b"\x00\x01\x02MACRO")
    os.replace(tmp, out_pptx)
    return out_pptx


def _inject_duplicate_zip_member(src_pptx: Path, out_pptx: Path) -> Path:
    import warnings

    tmp = out_pptx.with_suffix(".tmp.pptx")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                zout.writestr(info, zin.read(info.filename))
            zout.writestr("ppt/slides/slide1.xml", zin.read("ppt/slides/slide1.xml"))
    os.replace(tmp, out_pptx)
    return out_pptx


def _build_116_page_case_pptx(out_path: Path, *, secret_text: str = "CONFIDENTIAL_REVENUE_998877") -> Path:
    """Build a realistic 116-slide 16:9 case deck with free-canvas, charts, role-swap, hidden, blank, duplicates, and long-tail."""
    prs = _make_16_9_prs()
    blank = prs.slide_layouts[6]
    title_content = prs.slide_layouts[1]

    # 1-96: 12 distinct free-canvas expression buckets (8 slides each -> diverse variants)
    for idx in range(96):
        slide = prs.slides.add_slide(blank)
        bucket = idx % 12
        variant_shift = (idx // 12) * 0.28
        if bucket < 4:
            # Free-canvas multi-card / multi-shape topologies
            cols = bucket + 2
            for c in range(cols):
                left = 0.6 + c * (11.5 / cols) + (variant_shift if c == 0 else 0.0)
                shp = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(left),
                    Inches(1.6 + (bucket % 2) * 0.4),
                    Inches(10.5 / cols - 0.3),
                    Inches(4.2),
                )
                shp.text_frame.text = f"{secret_text}_card_{idx}_{c}"
        elif bucket < 8:
            # Chart + callout topologies
            chart_types = [
                XL_CHART_TYPE.COLUMN_CLUSTERED,
                XL_CHART_TYPE.LINE,
                XL_CHART_TYPE.PIE,
                XL_CHART_TYPE.BAR_CLUSTERED,
            ]
            cdata = CategoryChartData()
            cdata.categories = ["Q1", "Q2", "Q3"]
            cdata.add_series("S1", (10 + idx, 20, 30))
            slide.shapes.add_chart(
                chart_types[bucket - 4],
                Inches(0.7 + variant_shift * 0.3),
                Inches(1.4),
                Inches(6.2),
                Inches(4.8),
                cdata,
            )
            tb = slide.shapes.add_textbox(Inches(7.3), Inches(1.5), Inches(5.1), Inches(4.5))
            tb.text_frame.text = f"{secret_text}_chart_note_{idx}"
        else:
            # Table / header-banner topologies
            rows = 2 + (bucket - 8)
            slide.shapes.add_table(rows, 3, Inches(0.8), Inches(1.5 + variant_shift * 0.2), Inches(11.4), Inches(4.5))
            tb = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(10.0), Inches(0.8))
            tb.text_frame.text = f"{secret_text}_table_hdr_{idx}"
        slide.notes_slide.notes_text_frame.text = f"Internal note {secret_text} slide {idx + 1}"

    # 97-100: Role-swapped slides (top-title+bottom-body vs bottom-title+top-body)
    for idx in range(2):
        s = prs.slides.add_slide(title_content)
        s.shapes.title.text = f"{secret_text}_normal_role_{idx}"
        s.placeholders[1].text = f"{secret_text}_body_{idx}"
    for idx in range(2):
        s = prs.slides.add_slide(title_content)
        s.shapes.title.top = Inches(5.3)
        s.shapes.title.text = f"{secret_text}_swapped_title_{idx}"
        s.placeholders[1].top = Inches(0.7)
        s.placeholders[1].text = f"{secret_text}_swapped_body_{idx}"

    # 101-108: Near-duplicate slides (8 slides with identical geometry)
    for idx in range(8):
        s = prs.slides.add_slide(blank)
        tb = s.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(10.8), Inches(1.2))
        tb.text_frame.text = f"{secret_text}_dup_header_{idx}"
        s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.0), Inches(2.6), Inches(10.8), Inches(3.8))

    # 109-111: Single-sample long-tail expression modes (1 slide each -> VARIANT_SCARCITY)
    s109 = prs.slides.add_slide(blank)
    s109.shapes.add_shape(MSO_SHAPE.OVAL, Inches(4.5), Inches(1.5), Inches(4.2), Inches(4.2))
    s110 = prs.slides.add_slide(blank)
    s110.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(1.2), Inches(1.2), Inches(3.0), Inches(5.0))
    s110.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(5.0), Inches(1.2), Inches(6.5), Inches(5.0))
    s111 = prs.slides.add_slide(blank)
    s111.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(0.8), Inches(2.8), Inches(11.5), Inches(1.8))

    # 112-113: Blank visible slides (excluded_visible)
    prs.slides.add_slide(blank)
    prs.slides.add_slide(blank)

    # 114-116: Hidden slides (marked show="0")
    for idx in range(3):
        hs = prs.slides.add_slide(blank)
        tb = hs.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(5.0), Inches(1.0))
        tb.text_frame.text = f"{secret_text}_hidden_{idx}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    _mark_slide_hidden(out_path, {114, 115, 116})
    return out_path


class _IsolatedDataEnvMixin:
    def _setup_isolated_env(self) -> None:
        self._tmp_ctx = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self._tmp_ctx.name).resolve()
        self.data_root = self.tmp_dir / "data_root"
        self.data_root.mkdir(parents=True, exist_ok=True)
        self.ws = self.tmp_dir / "workspace"
        self.ws.mkdir(parents=True, exist_ok=True)
        self._prev_env = {
            "PPT_EXPERT_DATA_ROOT": os.environ.get("PPT_EXPERT_DATA_ROOT"),
            "PPT_MASTER_SKILL_DIR": os.environ.get("PPT_MASTER_SKILL_DIR"),
        }
        os.environ["PPT_EXPERT_DATA_ROOT"] = str(self.data_root)

    def _teardown_isolated_env(self) -> None:
        for k, v in self._prev_env.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        self._tmp_ctx.cleanup()

    def _assert_zero_side_effects(self, src_path: Path, src_sha_before: str) -> None:
        self.assertEqual(file_sha256(src_path), src_sha_before)
        clients_dir = get_clients_root()
        if clients_dir.exists():
            self.assertEqual(list(clients_dir.iterdir()), [])
        staging_dir = get_staging_root(get_data_templates_dir())
        if staging_dir.exists():
            self.assertEqual(list(staging_dir.iterdir()), [])
        reg_path = get_data_templates_dir() / "template_registry.yaml"
        self.assertFalse(reg_path.exists())


class TestMatrix1DualEntryAndZeroSideEffects(unittest.TestCase, _IsolatedDataEnvMixin):
    """Matrix 1 (AC-44): Exact dual-entry boundaries, security rejections, vendor tamper, zero side effects."""

    def setUp(self) -> None:
        self._setup_isolated_env()

    def tearDown(self) -> None:
        self._teardown_isolated_env()

    def test_entry_budget_exact_boundaries(self) -> None:
        # standard exact pass vs fail boundaries
        self.assertTrue(check_entry_budget("standard", MAX_SOURCE_BYTES, MAX_SLIDE_COUNT, MAX_MASTER_COUNT, MAX_RAW_LAYOUT_COUNT)["ok"])
        for kwargs in (
            {"slide_count": MAX_SLIDE_COUNT + 1},
            {"master_count": MAX_MASTER_COUNT + 1},
            {"raw_layout_count": MAX_RAW_LAYOUT_COUNT + 1},
            {"file_size_bytes": MAX_SOURCE_BYTES + 1},
        ):
            params = {
                "entry": "standard",
                "file_size_bytes": MAX_SOURCE_BYTES,
                "slide_count": MAX_SLIDE_COUNT,
                "master_count": MAX_MASTER_COUNT,
                "raw_layout_count": MAX_RAW_LAYOUT_COUNT,
            }
            params.update(kwargs)
            with self.assertRaises(EngineError) as ctx:
                check_entry_budget(**params)
            self.assertEqual(ctx.exception.code, "SOURCE_BUDGET_EXCEEDED")

        # case-deck: 20 rejected (SOURCE_ENTRY_MISMATCH), 21 and 116 pass, 128 MiB+1 rejected
        with self.assertRaises(EngineError) as ctx_20:
            check_entry_budget("case-deck", 1024, 20, 1, 1)
        self.assertEqual(ctx_20.exception.code, "SOURCE_ENTRY_MISMATCH")

        self.assertTrue(check_entry_budget("case-deck", MAX_SOURCE_BYTES, 21, 10, 100)["ok"])
        self.assertTrue(check_entry_budget("case-deck", MAX_SOURCE_BYTES, 116, 12, 120)["ok"])
        with self.assertRaises(EngineError) as ctx_big:
            check_entry_budget("case-deck", MAX_SOURCE_BYTES + 1, 21, 1, 1)
        self.assertEqual(ctx_big.exception.code, "SOURCE_BUDGET_EXCEEDED")

    def test_real_pptx_rejections_have_zero_side_effects(self) -> None:
        # Build base valid 16:9 20-slide, 21-slide, and 4:3 decks
        p20 = self.ws / "deck20.pptx"
        prs20 = _make_16_9_prs()
        for i in range(20):
            s = prs20.slides.add_slide(prs20.slide_layouts[6])
            s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = f"S{i}"
        prs20.save(str(p20))

        p21 = self.ws / "deck21.pptx"
        prs21 = _make_16_9_prs()
        for i in range(21):
            s = prs21.slides.add_slide(prs21.slide_layouts[6])
            s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = f"S{i}"
        prs21.save(str(p21))

        p43 = self.ws / "deck43.pptx"
        prs43 = _make_4_3_prs()
        prs43.slides.add_slide(prs43.slide_layouts[6])
        prs43.save(str(p43))

        p_xxe = _inject_zip_xxe(p20, self.ws / "xxe.pptx")
        p_ext = _inject_external_rel(p20, self.ws / "ext.pptx")
        p_macro_inner = _inject_macro_member(p20, self.ws / "macro_inner.pptx")
        p_pptm = self.ws / "macro.pptm"
        shutil.copy2(p20, p_pptm)
        p_dup = _inject_duplicate_zip_member(p20, self.ws / "dup.pptx")

        # 20-slide passes standard preflight, 21-slide passes case-deck preflight
        self.assertEqual(preflight_source(p20, "cli-a", entry="standard", allowed_roots=[self.ws])["slide_count"], 20)
        self.assertEqual(preflight_source(p21, "cli-a", entry="case-deck", allowed_roots=[self.ws])["slide_count"], 21)

        renderer_calls: list[dict[str, object]] = []
        spy_renderer = _spy_renderer_factory(renderer_calls)

        rejection_cases = [
            (p21, "standard", "SOURCE_BUDGET_EXCEEDED"),
            (p20, "case-deck", "SOURCE_ENTRY_MISMATCH"),
            (p43, "standard", "UNSUPPORTED_ASPECT_RATIO"),
            (p_xxe, "standard", "UNSAFE_XML"),
            (p_ext, "standard", "UNSAFE_XML_EXTERNAL_REF"),
            (p_macro_inner, "standard", "UNSUPPORTED_MACRO_FORMAT"),
            (p_pptm, "standard", "UNSUPPORTED_MACRO_FORMAT"),
            (p_dup, "standard", "DISTILL_FAILED"),
        ]

        with mock.patch("ppt_expert_engine.vendor.run_ppt_master_script") as mock_vendor:
            for src, entry_mode, expected_code in rejection_cases:
                sha_before = file_sha256(src)
                with self.assertRaises(EngineError, msg=f"Failed for {src.name} entry={entry_mode}") as ctx:
                    run_v6_m1_pipeline(
                        src,
                        "cli-reject",
                        entry=entry_mode,
                        analysis_only=True,
                        renderer=spy_renderer,
                        allowed_roots=[self.ws],
                    )
                self.assertEqual(ctx.exception.code, expected_code)
                mock_vendor.assert_not_called()
                self.assertEqual(renderer_calls, [])
                self._assert_zero_side_effects(src, sha_before)

        # 128 MiB+1 boundary on real PPTX
        real_stat = Path.stat
        p20_resolved = p20.resolve()

        def _stat_over_128mib(path_obj: Path, *args, **kwargs):
            st = real_stat(path_obj, *args, **kwargs)
            if path_obj.resolve() == p20_resolved:
                attrs = {k: getattr(st, k) for k in dir(st) if k.startswith("st_") and k != "st_size"}
                attrs["st_size"] = MAX_SOURCE_BYTES + 1
                return type("StatProxy", (), attrs)()
            return st

        sha_p20 = file_sha256(p20)
        with mock.patch.object(Path, "stat", _stat_over_128mib):
            with mock.patch("ppt_expert_engine.vendor.run_ppt_master_script") as mock_vendor:
                with self.assertRaises(EngineError) as ctx_sz:
                    run_v6_m1_pipeline(p20, "cli-size", entry="standard", renderer=spy_renderer, allowed_roots=[self.ws])
                self.assertEqual(ctx_sz.exception.code, "SOURCE_BUDGET_EXCEEDED")
                mock_vendor.assert_not_called()
                self.assertEqual(renderer_calls, [])
        self._assert_zero_side_effects(p20, sha_p20)

        # Tampered vendor -> VENDOR_INTEGRITY_FAILED
        tampered_vendor = self.tmp_dir / "tampered_vendor"
        (tampered_vendor / "scripts").mkdir(parents=True, exist_ok=True)
        (tampered_vendor / "scripts" / "attribution_guard.py").write_text("import sys; sys.exit(1)\n", encoding="utf-8")
        os.environ["PPT_MASTER_SKILL_DIR"] = str(tampered_vendor)
        with mock.patch("ppt_expert_engine.vendor.run_ppt_master_script") as mock_vendor:
            with self.assertRaises(EngineError) as ctx_v:
                run_v6_m1_pipeline(p21, "cli-vendor", entry="case-deck", renderer=spy_renderer, allowed_roots=[self.ws])
            self.assertEqual(ctx_v.exception.code, "VENDOR_INTEGRITY_FAILED")
            mock_vendor.assert_not_called()
            self.assertEqual(renderer_calls, [])
        self._assert_zero_side_effects(p21, file_sha256(p21))


class TestMatrix2ZeroFullSourceAndBatchControl(unittest.TestCase, _IsolatedDataEnvMixin):
    """Matrix 2 (AC-45): B/C zero full-source import/render spy + subset batch <= 8."""

    def setUp(self) -> None:
        self._setup_isolated_env()

    def tearDown(self) -> None:
        self._teardown_isolated_env()

    def test_subset_package_and_batch_sizes_1_8_9(self) -> None:
        src = self.ws / "deck12.pptx"
        prs = _make_16_9_prs()
        blank = prs.slide_layouts[6]
        for i in range(12):
            s = prs.slides.add_slide(blank)
            s.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text_frame.text = f"Slide-{i+1}"
            s.notes_slide.notes_text_frame.text = f"Secret note {i+1}"
        prs.save(str(src))
        _mark_slide_hidden(src, {12})

        # Verify subset package strips unselected slides, hidden slide, and notesSlides
        subset = self.ws / "subset_2_7.pptx"
        build_subset_package(src, ["ppt/slides/slide2.xml", "ppt/slides/slide7.xml"], subset)
        sub_prs = Presentation(str(subset))
        self.assertEqual(len(sub_prs.slides), 2)
        self.assertEqual([s.shapes[0].text_frame.text for s in sub_prs.slides], ["Slide-2", "Slide-7"])
        with zipfile.ZipFile(subset, "r") as zf:
            names = zf.namelist()
            self.assertFalse(any("notesslide" in n.lower() for n in names))
            self.assertFalse(any("slide12.xml" in n.lower() for n in names))

        # Test batching for 1, 8, and 9 selected pages
        for count, expected_batches, expected_counts in [
            (1, 1, [1]),
            (8, 1, [8]),
            (9, 2, [8, 1]),
        ]:
            calls: list[dict[str, object]] = []
            selected = [{"page_id": f"p{i+1:02d}", "slide_part": f"ppt/slides/slide{i+1}.xml"} for i in range(count)]
            res = render_selected(
                src,
                selected,
                self.ws / f"renders_{count}",
                renderer=_spy_renderer_factory(calls),
            )
            self.assertEqual(res["full_source_import_count"], 0)
            self.assertEqual(res["full_source_render_count"], 0)
            self.assertEqual(res["batch_count"], expected_batches)
            self.assertEqual([c["slide_count"] for c in calls], expected_counts)
            for c in calls:
                self.assertNotEqual(Path(str(c["pptx"])).resolve(), src.resolve())
                self.assertLessEqual(int(c["slide_count"]), MAX_RENDER_BATCH_SIZE)

    def test_pipeline_bc_zero_full_source_import_and_render_spy(self) -> None:
        src = self.ws / "case24.pptx"
        prs = _make_16_9_prs()
        blank = prs.slide_layouts[6]
        for i in range(24):
            s = prs.slides.add_slide(blank)
            s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8 + (i % 6) * 0.5), Inches(1.2), Inches(2.5), Inches(2.0))
        prs.save(str(src))

        calls: list[dict[str, object]] = []
        with mock.patch("ppt_expert_engine.vendor.run_ppt_master_script") as mock_vendor:
            res = run_v6_m1_pipeline(
                src,
                "cli-spy",
                entry="case-deck",
                analysis_only=True,
                renderer=_spy_renderer_factory(calls),
                allowed_roots=[self.ws],
            )
        mock_vendor.assert_not_called()
        self.assertEqual(res["full_source_import_count"], 0)
        self.assertEqual(res["full_source_render_count"], 0)
        self.assertGreater(len(calls), 0)
        for c in calls:
            self.assertNotEqual(Path(str(c["pptx"])).resolve(), src.resolve())
            self.assertLessEqual(int(c["slide_count"]), MAX_RENDER_BATCH_SIZE)


class TestMatrix3TriageThresholdsAndRoleSwap(unittest.TestCase, _IsolatedDataEnvMixin):
    """Matrix 3 (AC-45): P/L/F thresholds, multi-blank separation, role-swap, zero-visible conservation, scarcity."""

    def setUp(self) -> None:
        self._setup_isolated_env()

    def tearDown(self) -> None:
        self._teardown_isolated_env()

    def test_triage_v1_plf_thresholds(self) -> None:
        def _fake_index(ph_count: int, valid_layout_count: int, free_draw_count: int, total: int = 10):
            pages = []
            for i in range(total):
                has_ph = i < ph_count
                valid_layout = i < valid_layout_count
                is_free = i >= (total - free_draw_count)
                objs = []
                if has_ph:
                    objs.append({"role": "title", "category": "text", "is_placeholder": True, "bbox": [100, 100, 800, 120]})
                    if not is_free:
                        objs.append({"role": "body", "category": "text", "is_placeholder": True, "bbox": [100, 260, 800, 400]})
                else:
                    objs.append({"role": "free_shape", "category": "shape", "is_placeholder": False, "bbox": [100, 100, 400, 300]})
                pages.append(
                    {
                        "page_id": f"p_{i:02d}",
                        "page_number": i + 1,
                        "slide_part": f"ppt/slides/slide{i+1}.xml",
                        "hidden": False,
                        "master_part": "ppt/slideMasters/slideMaster1.xml",
                        "layout_part": "ppt/slideLayouts/slideLayout1.xml",
                        "layout_name": "Title and Content" if valid_layout else "Blank",
                        "objects": objs,
                        "geometry_signature": f"sig_{i}",
                        "content_fingerprint": f"fp_{i}",
                        "shape_counts": {"total": len(objs)},
                    }
                )
            return {"pages": pages}

        # Exact threshold P=0.70, L=0.80, F=0.30 on standard -> Path A
        t_a = triage({"entry": "standard"}, _fake_index(7, 8, 3, 10))
        self.assertEqual(t_a["path"], "A")
        self.assertEqual(t_a["metrics"], {"P": 0.7, "L": 0.8, "F": 0.3})

        # Just below/above thresholds on standard -> Path B
        self.assertEqual(triage({"entry": "standard"}, _fake_index(6, 8, 3, 10))["path"], "B")
        self.assertEqual(triage({"entry": "standard"}, _fake_index(7, 7, 3, 10))["path"], "B")
        self.assertEqual(triage({"entry": "standard"}, _fake_index(7, 8, 4, 10))["path"], "B")

        # case-deck NEVER routes to Path A even at P=1.0, L=1.0, F=0.0
        t_cd = triage({"entry": "case-deck"}, _fake_index(10, 10, 0, 10))
        self.assertEqual(t_cd["path"], "B")
        self.assertFalse(t_cd["full_import_allowed"])
        self.assertFalse(t_cd["full_source_render_allowed"])

        # F >= 0.70 or L < 0.30 -> Path C
        self.assertEqual(triage({"entry": "case-deck"}, _fake_index(3, 8, 7, 10))["path"], "C")
        self.assertEqual(triage({"entry": "case-deck"}, _fake_index(2, 2, 2, 10))["path"], "C")

    def test_multi_blank_free_canvas_role_swap_conservation_and_scarcity(self) -> None:
        src = self.ws / "free_and_swap.pptx"
        prs = _make_16_9_prs()
        blank = prs.slide_layouts[6]
        tc = prs.slide_layouts[1]

        # 3 distinct blank-layout free-canvas topologies
        s1 = prs.slides.add_slide(blank)
        s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.5), Inches(5.5), Inches(4.5))
        s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.8), Inches(1.5), Inches(5.5), Inches(4.5))

        s2 = prs.slides.add_slide(blank)
        s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.0), Inches(1.5), Inches(3.2), Inches(3.2))
        s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5.0), Inches(1.5), Inches(3.2), Inches(3.2))
        s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.0), Inches(1.5), Inches(3.2), Inches(3.2))

        s3 = prs.slides.add_slide(blank)
        cdata = CategoryChartData()
        cdata.categories = ["A", "B"]
        cdata.add_series("V", (1, 2))
        s3.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(1.0), Inches(1.5), Inches(5.0), Inches(4.5), cdata)

        # Role-swapped pair
        s4 = prs.slides.add_slide(tc)
        s4.shapes.title.text = "Top Title"
        s4.placeholders[1].text = "Bottom Body"
        s5 = prs.slides.add_slide(tc)
        s5.shapes.title.top = Inches(5.4)
        s5.shapes.title.text = "Bottom Title"
        s5.placeholders[1].top = Inches(0.6)
        s5.placeholders[1].text = "Top Body"

        # 1 blank visible slide (excluded) + 1 hidden slide
        prs.slides.add_slide(blank)
        s7 = prs.slides.add_slide(blank)
        s7.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "Hidden"
        prs.save(str(src))
        _mark_slide_hidden(src, {7})

        s0 = preflight_source(src, "cli-t3", entry="standard", allowed_roots=[self.ws])
        pidx = index_pages(src, job_salt="cli-t3:j1")
        s1_tri = triage(s0, pidx)
        cat = build_catalog(pidx, s1_tri)

        # Multiple blank layouts did NOT collapse, and role-swap stayed distinct -> 5 expression modes
        self.assertEqual(cat["expression_mode_count"], 5)
        self.assertEqual(cat["source_slide_count"], 7)
        self.assertEqual(cat["hidden_count"], 1)
        self.assertEqual(cat["excluded_visible_count"], 1)
        self.assertEqual(cat["assigned_visible_count"], 5)
        self.assertEqual(
            cat["source_slide_count"],
            cat["hidden_count"] + cat["excluded_visible_count"] + cat["assigned_visible_count"],
        )
        self.assertEqual(cat["coverage_ratio"], 1.0)

        # Every single-sample mode has VARIANT_SCARCITY and exactly 1 selected variant (no duplication)
        scarcity = [w for w in cat["warnings"] if w["code"] == "VARIANT_SCARCITY"]
        self.assertEqual(len(scarcity), 5)
        for m in cat["expression_modes"]:
            self.assertEqual(len(m["selected_variant_ids"]), 1)
        m1_gate = evaluate_m1_gate(cat)
        self.assertEqual(m1_gate["status"], "green")
        self.assertEqual(m1_gate["scarcity_mode_count"], 5)

        # Zero-visible / all-hidden conservation
        src_hidden = self.ws / "all_hidden.pptx"
        prs_h = _make_16_9_prs()
        for _ in range(3):
            hs = prs_h.slides.add_slide(prs_h.slide_layouts[6])
            hs.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "Hidden"
        prs_h.save(str(src_hidden))
        _mark_slide_hidden(src_hidden, {1, 2, 3})

        s0_h = preflight_source(src_hidden, "cli-h", entry="standard", allowed_roots=[self.ws])
        pidx_h = index_pages(src_hidden, job_salt="cli-h:j1")
        cat_h = build_catalog(pidx_h, triage(s0_h, pidx_h))
        self.assertEqual(cat_h["source_slide_count"], 3)
        self.assertEqual(cat_h["hidden_count"], 3)
        self.assertEqual(cat_h["excluded_visible_count"], 0)
        self.assertEqual(cat_h["assigned_visible_count"], 0)
        self.assertEqual(cat_h["coverage_ratio"], 1.0)


class TestMatrix4FullCoveragePrivacyAnd40PlusPreview(unittest.TestCase, _IsolatedDataEnvMixin):
    """Matrix 4 (AC-45): 116-page E2E, 40+ variant untruncated preview, and page_index privacy sanitization."""

    def setUp(self) -> None:
        self._setup_isolated_env()

    def tearDown(self) -> None:
        self._teardown_isolated_env()

    def test_116_page_case_deck_e2e_privacy_and_coverage(self) -> None:
        secret = "CONFIDENTIAL_REVENUE_998877"
        src_116 = _build_116_page_case_pptx(self.ws / "case_116.pptx", secret_text=secret)
        calls: list[dict[str, object]] = []

        with mock.patch("ppt_expert_engine.vendor.run_ppt_master_script") as mock_vendor:
            res = run_v6_m1_pipeline(
                src_116,
                "cli-116",
                entry="case-deck",
                analysis_only=True,
                renderer=_spy_renderer_factory(calls),
                allowed_roots=[self.ws],
            )
        mock_vendor.assert_not_called()
        self.assertEqual(res["full_source_import_count"], 0)
        self.assertEqual(res["full_source_render_count"], 0)
        self.assertIn(res["triage_path"], ("B", "C"))
        self.assertEqual(res["source_slide_count"], 116)
        self.assertEqual(res["coverage_ratio"], 1.0)

        job_dir = Path(res["job_dir"])
        s2_doc = json.loads((job_dir / "checkpoints" / "s2_catalog.json").read_text(encoding="utf-8"))
        self.assertEqual(
            s2_doc["source_slide_count"],
            s2_doc["hidden_count"] + s2_doc["excluded_visible_count"] + s2_doc["assigned_visible_count"],
        )
        # Disjoint member_page_ids across modes
        all_members: list[str] = []
        for mode in s2_doc["expression_modes"]:
            all_members.extend(mode["member_page_ids"])
        self.assertEqual(len(all_members), len(set(all_members)))

        # preview_by_mode.pptx actual slide count == selected_variant_count
        preview_prs = Presentation(res["preview_pptx"])
        self.assertEqual(len(preview_prs.slides), res["selected_variant_count"])

        # template_health.png generated and valid
        health_png = Path(res["health_image"])
        self.assertTrue(health_png.is_file())
        with Image.open(health_png) as im:
            self.assertGreater(im.width, 0)
            self.assertGreater(im.height, 0)

        # Privacy sanitization in page_index.json: no raw business text, no raw images, no absolute paths
        page_index_raw = (job_dir / "checkpoints" / "page_index.json").read_text(encoding="utf-8")
        self.assertNotIn(secret, page_index_raw)
        self.assertNotIn(str(self.ws), page_index_raw)
        self.assertNotIn(str(self.tmp_dir), page_index_raw)
        self.assertNotIn("data:image", page_index_raw.lower())

    def test_40_plus_variants_untruncated_preview(self) -> None:
        # Construct 45 distinct variants across 45 modes -> preview_by_mode.pptx must have 45 slides (no 6/8 cap)
        modes = []
        variants = []
        png_map: dict[str, Path] = {}
        for i in range(45):
            pid = f"p_{i+1:03d}"
            eid = f"exp_{i+1:04d}"
            vid = f"var_{i+1:04d}"
            modes.append(
                {
                    "expression_id": eid,
                    "mapped_pattern": "grid_cards",
                    "member_page_ids": [pid],
                    "selected_variant_ids": [vid],
                }
            )
            variants.append(
                {
                    "variant_id": vid,
                    "expression_id": eid,
                    "mapped_pattern": "grid_cards",
                    "page_id": pid,
                    "page_number": i + 1,
                    "slide_part": f"ppt/slides/slide{i+1}.xml",
                }
            )
            png_map[pid] = _make_stub_png(self.ws / "pngs" / f"{pid}.png")

        catalog = {
            "coverage_ratio": 1.0,
            "expression_modes": modes,
            "selected_variants": variants,
            "warnings": [],
        }
        out_pptx = self.ws / "preview_45.pptx"
        build_preview_deck(catalog, png_map, out_pptx, analysis_only=True)
        reopened = Presentation(str(out_pptx))
        self.assertEqual(len(reopened.slides), 45)


class TestMatrix5CheckpointRecoveryAndSourceChange(unittest.TestCase, _IsolatedDataEnvMixin):
    """Matrix 5 (AC-47M1): S2 interrupt + --resume, corrupt checkpoint, SOURCE_CHANGED, tamper entry/mode."""

    def setUp(self) -> None:
        self._setup_isolated_env()

    def tearDown(self) -> None:
        self._teardown_isolated_env()

    def test_interrupt_after_s2_resume_corrupt_and_source_changed(self) -> None:
        src = self.ws / "resume_case.pptx"
        prs = _make_16_9_prs()
        for i in range(22):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8 + (i % 5) * 0.4), Inches(1.2), Inches(2.5), Inches(2.0))
        prs.save(str(src))

        # 1. Crash during s3_prep after s2_catalog is committed
        with mock.patch("ppt_expert_engine.distill_pipeline.render_selected", side_effect=RuntimeError("simulated crash")):
            with self.assertRaises(RuntimeError):
                run_v6_m1_pipeline(src, "cli-r", entry="case-deck", analysis_only=True, allowed_roots=[self.ws])

        jobs_root = get_clients_root() / "cli-r" / "jobs"
        job_id = next(jobs_root.iterdir()).name
        job_dir = jobs_root / job_id
        self.assertTrue((job_dir / "checkpoints" / "s2_catalog.json").is_file())
        self.assertFalse((job_dir / "checkpoints" / "s3_prep.json").exists())

        # 2. Resume with spy: S0/page_index/S1/S2 must be skipped
        calls: list[dict[str, object]] = []
        with mock.patch("ppt_expert_engine.distill_pipeline.preflight_source") as m_s0, \
             mock.patch("ppt_expert_engine.distill_pipeline.index_pages") as m_idx, \
             mock.patch("ppt_expert_engine.distill_pipeline.triage") as m_s1, \
             mock.patch("ppt_expert_engine.distill_pipeline.build_catalog") as m_s2:
            resumed = run_v6_m1_pipeline(
                src,
                "cli-r",
                entry="case-deck",
                analysis_only=True,
                resume_job_id=job_id,
                renderer=_spy_renderer_factory(calls),
                allowed_roots=[self.ws],
            )
        m_s0.assert_not_called()
        m_idx.assert_not_called()
        m_s1.assert_not_called()
        m_s2.assert_not_called()
        self.assertEqual(set(resumed["skipped_stages"]), {"s0_preflight", "page_index", "s1_triage", "s2_catalog"})
        self.assertTrue(Path(resumed["preview_pptx"]).is_file())
        self.assertTrue(Path(resumed["health_image"]).is_file())

        # 3. Modify source .pptx -> SOURCE_CHANGED with zero modification to existing checkpoints
        s2_ckpt_path = job_dir / "checkpoints" / "s2_catalog.json"
        s2_bytes_before = s2_ckpt_path.read_bytes()
        prs_mod = Presentation(str(src))
        prs_mod.slides.add_slide(prs_mod.slide_layouts[6])
        prs_mod.save(str(src))

        with self.assertRaises(EngineError) as ctx_sc:
            run_v6_m1_pipeline(
                src,
                "cli-r",
                entry="case-deck",
                analysis_only=True,
                resume_job_id=job_id,
                renderer=_spy_renderer_factory(calls),
                allowed_roots=[self.ws],
            )
        self.assertEqual(ctx_sc.exception.code, "SOURCE_CHANGED")
        self.assertEqual(s2_ckpt_path.read_bytes(), s2_bytes_before)

        # 4. Tamper entry/mode on resume -> Fail-Closed
        with self.assertRaises(EngineError) as ctx_entry:
            resume_job("cli-r", job_id, entry="standard", mode="analysis_only", source_sha256=file_sha256(src))
        self.assertIn(ctx_entry.exception.code, ("ENTRY_MODE_MISMATCH", "SOURCE_CHANGED"))

        # 5. Corrupt job.json -> CHECKPOINT_CORRUPT
        (job_dir / "job.json").write_text("{broken json", encoding="utf-8")
        with self.assertRaises(EngineError) as ctx_corrupt:
            get_job_status("cli-r", job_id)
        self.assertEqual(ctx_corrupt.exception.code, "CHECKPOINT_CORRUPT")


class TestMatrix6CrossClientIsolationNonProdAndV5Regression(unittest.TestCase, _IsolatedDataEnvMixin):
    """Matrix 6 (AC-34/AC-43): Cross-client isolation, symlink traversal, non-prod guard, and V5 regression."""

    def setUp(self) -> None:
        self._setup_isolated_env()

    def tearDown(self) -> None:
        self._teardown_isolated_env()

    def test_cross_client_isolation_and_symlink_traversal(self) -> None:
        src = self.ws / "case21.pptx"
        prs = _make_16_9_prs()
        for i in range(21):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = f"P{i}"
        prs.save(str(src))

        calls: list[dict[str, object]] = []
        res_a = run_v6_m1_pipeline(
            src,
            "client-a",
            entry="case-deck",
            analysis_only=True,
            renderer=_spy_renderer_factory(calls),
            allowed_roots=[self.ws],
        )
        job_id = res_a["job_id"]
        job_a_dir = Path(res_a["job_dir"])
        job_a_snapshot = (job_a_dir / "job.json").read_bytes()

        # Client B using Client A's job_id on job-status and resume -> Fail-Closed
        with self.assertRaises(EngineError) as ctx_st:
            get_job_status("client-b", job_id)
        self.assertEqual(ctx_st.exception.code, "JOB_NOT_FOUND")

        with self.assertRaises(EngineError) as ctx_res:
            run_v6_m1_pipeline(
                src,
                "client-b",
                entry="case-deck",
                analysis_only=True,
                resume_job_id=job_id,
                renderer=_spy_renderer_factory(calls),
                allowed_roots=[self.ws],
            )
        self.assertEqual(ctx_res.exception.code, "JOB_NOT_FOUND")
        self.assertEqual((job_a_dir / "job.json").read_bytes(), job_a_snapshot)

        # Symlink traversal: client-b/jobs/<job_id> -> client-a/jobs/<job_id>
        b_jobs = get_clients_root() / "client-b" / "jobs"
        b_jobs.mkdir(parents=True, exist_ok=True)
        os.symlink(job_a_dir, b_jobs / job_id)

        with self.assertRaises(EngineError) as ctx_sym:
            get_job_status("client-b", job_id)
        self.assertIn(ctx_sym.exception.code, ("INVALID_PATH", "JOB_SCOPE_MISMATCH"))
        self.assertEqual((job_a_dir / "job.json").read_bytes(), job_a_snapshot)

    def test_case_deck_without_analysis_only_and_prod_guards(self) -> None:
        src = self.ws / "case21_guard.pptx"
        prs = _make_16_9_prs()
        for _ in range(21):
            prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(str(src))

        # Python API: case-deck without analysis_only=True -> ANALYSIS_ONLY_REQUIRED
        with self.assertRaises(EngineError) as ctx_api:
            run_v6_m1_pipeline(src, "cli-guard", entry="case-deck", analysis_only=False, allowed_roots=[self.ws])
        self.assertEqual(ctx_api.exception.code, "ANALYSIS_ONLY_REQUIRED")

        # CLI: case-deck without --analysis-only -> exit 2 + ANALYSIS_ONLY_REQUIRED
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = cli_main(["--host-workspace", str(self.ws), "distill", str(src), "--alias", "cli-guard", "--entry", "case-deck"])
        self.assertEqual(rc, 2)
        self.assertEqual(json.loads(buf.getvalue())["error_code"], "ANALYSIS_ONLY_REQUIRED")

        # confirm-template / freeze-contract / init-run on analysis_only template artifact -> rejected
        tdir = get_data_templates_dir()
        ao_alias = "ao-template"
        ao_dir = tdir / ao_alias
        ao_dir.mkdir(parents=True, exist_ok=True)
        _make_stub_png(ao_dir / "template_health.png")
        (ao_dir / "distill_report.json").write_text(
            json.dumps({"alias": ao_alias, "analysis_only": True, "mode": "analysis_only", "production_state": "analysis_only"}),
            encoding="utf-8",
        )
        with self.assertRaises(EngineError) as ctx_ct_unreg:
            confirm_template(ao_alias, review_token="tok", templates_dir=tdir)
        self.assertEqual(ctx_ct_unreg.exception.code, "UNKNOWN_TEMPLATE_ALIAS")

        # Even if an analysis_only entry were present in template_registry.yaml, confirm/freeze/init MUST reject
        (tdir / "template_registry.yaml").write_text(
            f"templates:\n  {ao_alias}:\n    analysis_only: true\n    mode: analysis_only\n    status: pending_review\n",
            encoding="utf-8",
        )
        with self.assertRaises(EngineError) as ctx_ct:
            confirm_template(ao_alias, review_token="tok", templates_dir=tdir)
        self.assertEqual(ctx_ct.exception.code, "TEMPLATE_NOT_CONFIRMED")

        with self.assertRaises(EngineError) as ctx_fc:
            freeze_contract(template_alias=ao_alias, workspace_root=self.ws)
        self.assertIn(ctx_fc.exception.code, ("TEMPLATE_NOT_CONFIRMED", "TEMPLATE_CORRUPT"))

        with self.assertRaises(EngineError) as ctx_ir:
            init_run(workspace_root=self.ws, run_id="run-ao", template_alias=ao_alias)
        self.assertIn(ctx_ir.exception.code, ("TEMPLATE_NOT_CONFIRMED", "TEMPLATE_CORRUPT"))

    def test_v5_regression_corp_default_and_strip_review_tokens(self) -> None:
        import yaml

        # 1. Built-in corp-default still freezes contract cleanly with visual_references
        contract_res = freeze_contract(template_alias="corp-default", workspace_root=self.ws)
        self.assertTrue(contract_res["ok"])
        contract_doc = json.loads(Path(contract_res["output_path"]).read_text(encoding="utf-8"))
        self.assertIn("visual_references", contract_doc["brand_projection"]["template_shell"])

        # 2. V5 standard distill preserves layout_instances & strips review_token in CLI JSON
        v5_src = self.ws / "v5_std.pptx"
        prs = _make_16_9_prs()
        s1 = prs.slides.add_slide(prs.slide_layouts[1])
        s1.shapes.title.text = "V5 Title"
        s1.placeholders[1].text = "V5 Body"
        prs.save(str(v5_src))

        with mock.patch("ppt_expert_engine.distill.run_ppt_master_script") as mock_vendor:
            def _fake_vendor(script_rel, args, cwd=None, check_attribution=False):
                out_dir = Path(args[1])
                out_dir.mkdir(parents=True, exist_ok=True)
                (out_dir / "clean_template.pptx").write_bytes(v5_src.read_bytes())
                return type("Proc", (), {"returncode": 0, "stdout": "ok", "stderr": ""})()

            mock_vendor.side_effect = _fake_vendor
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                rc = cli_main(["--host-workspace", str(self.ws), "distill", str(v5_src), "--alias", "v5-reg"])
        self.assertEqual(rc, 0)
        cli_json = json.loads(buf.getvalue())
        self.assertNotIn("review_token", buf.getvalue())
        self.assertIn("layout_instance_count", cli_json)
        tdir_v5 = Path(cli_json["template_dir"])
        v5_catalog = yaml.safe_load((tdir_v5 / "layout_catalog.yaml").read_text(encoding="utf-8"))
        self.assertIn("layout_instances", v5_catalog)
        reg = load_registry(get_data_templates_dir())
        self.assertIn("v5-reg", reg.get("templates", {}))

        # 3. strip_review_tokens recursive removal check
        cleaned = strip_review_tokens({"ok": True, "review_token": "sec", "nested": [{"review_token": "sec2", "k": 1}]})
        self.assertNotIn("review_token", cleaned)
        self.assertEqual(cleaned["nested"], [{"k": 1}])


if __name__ == "__main__":
    unittest.main()
