"""Unit, contract, and E2E tests for V6 M1 Part 2 (T1.5 - T1.6)."""

from __future__ import annotations

import json
import os
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.distill_catalog import build_catalog
from ppt_expert_engine.distill_index import index_pages, preflight_source, triage
from ppt_expert_engine.distill_pipeline import get_job_status, run_v6_m1_pipeline
from ppt_expert_engine.distill_preview import build_preview_deck, evaluate_m1_gate
from ppt_expert_engine.distill_render import build_subset_package, render_selected
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.template_health import render_v6_template_health
from ppt_expert_engine.template_registry import confirm_template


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


def _build_case_pptx(out_path: Path, slide_count: int = 24, *, with_notes: bool = True) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    for i in range(slide_count):
        slide = prs.slides.add_slide(blank)
        # Create diverse shapes so multiple expression modes & variants emerge
        mode_bucket = i % 10
        x_off = 0.5 + (i % 4) * 0.4
        tb = slide.shapes.add_textbox(Inches(x_off), Inches(0.6), Inches(4.0 + (mode_bucket % 3)), Inches(1.2))
        tb.text_frame.text = f"Slide {i + 1} confidential text"
        if mode_bucket >= 3:
            tb2 = slide.shapes.add_textbox(Inches(0.8), Inches(2.2 + (mode_bucket % 3) * 0.6), Inches(5.0), Inches(1.5))
            tb2.text_frame.text = f"Body {i + 1}"
        if mode_bucket >= 6:
            rows, cols = 2, 2 + (mode_bucket % 2)
            slide.shapes.add_table(rows, cols, Inches(6.2), Inches(1.5), Inches(4.5), Inches(2.5))
        if with_notes and i % 3 == 0:
            slide.notes_slide.notes_text_frame.text = f"Internal speaker note {i + 1}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return out_path


class TestT15RenderAndHealth(unittest.TestCase):
    def test_subset_package_strips_unselected_notes_and_preserves_order(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = _build_case_pptx(root / "deck.pptx", slide_count=6, with_notes=True)
            out = root / "subset.pptx"

            build_subset_package(src, ["ppt/slides/slide5.xml", "ppt/slides/slide2.xml"], out)

            reopened = Presentation(str(out))
            self.assertEqual(len(reopened.slides), 2)
            self.assertIn("Slide 5", reopened.slides[0].shapes[0].text_frame.text)
            self.assertIn("Slide 2", reopened.slides[1].shapes[0].text_frame.text)

            with zipfile.ZipFile(out, "r") as zf:
                names = zf.namelist()
                self.assertFalse(any("notesslide" in n.lower() for n in names))
                self.assertFalse(any("comments" in n.lower() for n in names))
                self.assertIn("ppt/slides/slide5.xml", names)
                self.assertIn("ppt/slides/slide2.xml", names)
                self.assertNotIn("ppt/slides/slide1.xml", names)

    def test_render_selected_batching_1_8_9_and_failures(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = _build_case_pptx(root / "deck.pptx", slide_count=10, with_notes=False)

            with self.assertRaises(EngineError) as ctx_hi:
                render_selected(src, [], root / "r0", batch_size=9)
            self.assertEqual(ctx_hi.exception.code, "INVALID_ARGUMENTS")

            with self.assertRaises(EngineError) as ctx_lo:
                render_selected(src, [], root / "r0", batch_size=0)
            self.assertEqual(ctx_lo.exception.code, "INVALID_ARGUMENTS")

            for count, expected_batches in ((1, 1), (8, 1), (9, 2)):
                calls: list[dict[str, object]] = []
                pages = [
                    {"page_id": f"p_{i + 1:04d}", "slide_part": f"ppt/slides/slide{i + 1}.xml"}
                    for i in range(count)
                ]
                res = render_selected(
                    src,
                    pages,
                    root / f"renders_{count}",
                    batch_size=8,
                    renderer=_spy_renderer_factory(calls),
                )
                self.assertEqual(res["full_source_import_count"], 0)
                self.assertEqual(res["full_source_render_count"], 0)
                self.assertEqual(res["selected_source_page_count"], count)
                self.assertEqual(res["rendered_source_page_count"], count)
                self.assertEqual(res["batch_count"], expected_batches)
                self.assertEqual(len(calls), expected_batches)
                self.assertTrue(all(int(c["slide_count"]) <= 8 for c in calls))

            def _bad_renderer(_pptx: Path, _work: Path) -> list[Path]:
                return []

            with self.assertRaises(EngineError) as ctx_fail:
                render_selected(
                    src,
                    [{"page_id": "p_0001", "slide_part": "ppt/slides/slide1.xml"}],
                    root / "renders_fail",
                    renderer=_bad_renderer,
                )
            self.assertEqual(ctx_fail.exception.code, "REPRESENTATIVE_RENDER_FAILED")

    def test_v6_template_health_uses_only_pngs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            p1 = _make_stub_png(root / "p_0001.png")
            out_png = root / "template_health.png"
            summary = {
                "alias": "acme",
                "entry": "case-deck",
                "triage_path": "C",
                "analysis_only": True,
                "source_slide_count": 25,
                "expression_mode_count": 3,
                "selected_variant_count": 5,
                "coverage_ratio": 1.0,
                "gate": {"status": "yellow", "reasons": ["1 mode flagged VARIANT_SCARCITY"]},
                "mode_counts_by_pattern": {"P02_exec_summary": 2, "P04_option_matrix": 1},
                "warnings": [{"code": "VARIANT_SCARCITY", "message": "low variants"}],
            }
            with patch("ppt_expert_engine.render_preview.LibreOfficeRenderer") as lo_cls:
                res_path = render_v6_template_health({"p_0001": p1}, summary, out_png, review_token="tok12345")
                lo_cls.assert_not_called()
            self.assertTrue(res_path.is_file())
            with Image.open(res_path) as im:
                self.assertEqual(im.size, (1600, 900))


class TestT16PreviewPipelineAndCLI(unittest.TestCase):
    def test_preview_40_plus_variants_no_truncation_and_gate(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            modes = []
            variants = []
            png_map = {}
            for i in range(44):
                eid = f"exp_{i:04d}"
                pid = f"p_{i + 1:04d}"
                vid = f"var_{eid}_{pid}"
                modes.append({"expression_id": eid, "member_page_ids": [pid], "selected_variant_ids": [vid]})
                variants.append(
                    {
                        "variant_id": vid,
                        "expression_id": eid,
                        "page_id": pid,
                        "page_number": i + 1,
                        "mapped_pattern": "P02_exec_summary",
                    }
                )
                png_map[pid] = str(_make_stub_png(root / f"{pid}.png"))

            catalog = {
                "coverage_ratio": 1.0,
                "expression_modes": modes,
                "selected_variants": variants,
                "selected_variant_count": len(variants),
                "warnings": [{"code": "VARIANT_SCARCITY", "message": "scarcity"}],
            }
            gate_y = evaluate_m1_gate(catalog)
            self.assertEqual(gate_y["status"], "yellow")

            gate_r = evaluate_m1_gate({**catalog, "coverage_ratio": 0.9})
            self.assertEqual(gate_r["status"], "red")

            gate_g = evaluate_m1_gate({**catalog, "warnings": []})
            self.assertEqual(gate_g["status"], "green")

            preview_path = root / "preview_by_mode.pptx"
            build_preview_deck(catalog, png_map, preview_path, analysis_only=True)
            prs = Presentation(str(preview_path))
            self.assertEqual(len(prs.slides), 44)
            slide0_text = " ".join(
                sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame
            )
            self.assertIn("ANALYSIS ONLY - NOT FOR PRODUCTION", slide0_text)
            self.assertIn("exp_0000", slide0_text)

    def test_pipeline_e2e_resume_isolation_and_registry_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data_root = root / "data"
            src = _build_case_pptx(root / "case_24.pptx", slide_count=24)

            with patch.dict(os.environ, {"PPT_EXPERT_DATA_ROOT": str(data_root)}):
                # case-deck without analysis_only must fail closed with zero side effects
                with self.assertRaises(EngineError) as ctx_ao:
                    run_v6_m1_pipeline(
                        src,
                        "client_a",
                        entry="case-deck",
                        analysis_only=False,
                        check_vendor=False,
                        allowed_roots=[root],
                    )
                self.assertEqual(ctx_ao.exception.code, "ANALYSIS_ONLY_REQUIRED")
                self.assertFalse((data_root / "clients").exists())

                calls: list[dict[str, object]] = []
                res = run_v6_m1_pipeline(
                    src,
                    "client_a",
                    entry="case-deck",
                    analysis_only=True,
                    renderer=_spy_renderer_factory(calls),
                    check_vendor=False,
                    allowed_roots=[root],
                )
                self.assertTrue(res["ok"])
                self.assertTrue(res["analysis_only"])
                self.assertFalse(res["selectable"])
                self.assertEqual(res["full_source_import_count"], 0)
                self.assertEqual(res["full_source_render_count"], 0)
                self.assertTrue(Path(res["preview_pptx"]).is_file())
                self.assertTrue(Path(res["health_image"]).is_file())
                self.assertTrue(Path(res["distill_report"]).is_file())
                self.assertFalse((data_root / "templates" / "template_registry.yaml").exists())

                job_id = res["job_id"]
                status = get_job_status("client_a", job_id)
                self.assertEqual(status["status"], "completed")

                # Cross-client job-status and resume must fail closed
                with self.assertRaises(EngineError) as ctx_cc:
                    get_job_status("client_b", job_id)
                self.assertEqual(ctx_cc.exception.code, "JOB_NOT_FOUND")

                with self.assertRaises(EngineError) as ctx_cc_res:
                    run_v6_m1_pipeline(
                        src,
                        "client_b",
                        entry="case-deck",
                        analysis_only=True,
                        resume_job_id=job_id,
                        renderer=_spy_renderer_factory([]),
                        check_vendor=False,
                        allowed_roots=[root],
                    )
                self.assertEqual(ctx_cc_res.exception.code, "JOB_NOT_FOUND")

                # Resume after deleting s3_prep + preview checkpoints -> skips S0/page_index/S1/S2
                job_dir = Path(res["job_dir"])
                (job_dir / "checkpoints" / "s3_prep.json").unlink()
                (job_dir / "checkpoints" / "preview.json").unlink()
                resume_calls: list[dict[str, object]] = []
                resumed = run_v6_m1_pipeline(
                    src,
                    "client_a",
                    entry="case-deck",
                    analysis_only=True,
                    resume_job_id=job_id,
                    renderer=_spy_renderer_factory(resume_calls),
                    check_vendor=False,
                    allowed_roots=[root],
                )
                self.assertIn("s2_catalog", resumed["skipped_stages"])
                self.assertGreaterEqual(len(resume_calls), 1)

                # Entry/mode tamper on resume -> fail closed
                with self.assertRaises(EngineError) as ctx_mode:
                    run_v6_m1_pipeline(
                        src,
                        "client_a",
                        entry="standard",
                        analysis_only=True,
                        resume_job_id=job_id,
                        check_vendor=False,
                        allowed_roots=[root],
                    )
                self.assertEqual(ctx_mode.exception.code, "ENTRY_MODE_MISMATCH")

                # Source SHA change -> SOURCE_CHANGED without modifying checkpoints
                src2 = _build_case_pptx(root / "case_24_changed.pptx", slide_count=25)
                job_json_before = (job_dir / "job.json").read_bytes()
                with self.assertRaises(EngineError) as ctx_sha:
                    run_v6_m1_pipeline(
                        src2,
                        "client_a",
                        entry="case-deck",
                        analysis_only=True,
                        resume_job_id=job_id,
                        check_vendor=False,
                        allowed_roots=[root],
                    )
                self.assertEqual(ctx_sha.exception.code, "SOURCE_CHANGED")
                self.assertEqual((job_dir / "job.json").read_bytes(), job_json_before)

                # confirm_template must reject analysis_only templates
                tpl_dir = data_root / "templates" / "fake_ao"
                tpl_dir.mkdir(parents=True, exist_ok=True)
                (tpl_dir / "distill_report.json").write_text(
                    json.dumps({"analysis_only": True}), encoding="utf-8"
                )
                _make_stub_png(tpl_dir / "template_health.png")
                (data_root / "templates" / "template_registry.yaml").write_text(
                    "version: '1.0'\ntemplates:\n  fake_ao:\n    alias: fake_ao\n",
                    encoding="utf-8",
                )
                with self.assertRaises(EngineError) as ctx_ct:
                    confirm_template("fake_ao", "tok", templates_dir=data_root / "templates")
                self.assertEqual(ctx_ct.exception.code, "TEMPLATE_NOT_CONFIRMED")

    def test_cli_job_status_and_strip_review_tokens(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data_root = root / "data"
            src = _build_case_pptx(root / "case_21.pptx", slide_count=21)

            with patch.dict(os.environ, {"PPT_EXPERT_DATA_ROOT": str(data_root)}):
                res = run_v6_m1_pipeline(
                    src,
                    "cli_client",
                    entry="case-deck",
                    analysis_only=True,
                    renderer=_spy_renderer_factory([]),
                    check_vendor=False,
                    allowed_roots=[root],
                )
                with patch("sys.stdout", new_callable=lambda: _CaptureIO()) as buf:
                    rc = cli_main(["job-status", "--alias", "cli_client", "--job-id", res["job_id"]])
                self.assertEqual(rc, 0)
                parsed = json.loads(buf.getvalue())
                self.assertTrue(parsed["ok"])
                self.assertNotIn("review_token", json.dumps(parsed))


class _CaptureIO:
    def __init__(self) -> None:
        self._parts: list[str] = []

    def write(self, s: str) -> int:
        self._parts.append(s)
        return len(s)

    def flush(self) -> None:
        pass

    def getvalue(self) -> str:
        return "".join(self._parts)


if __name__ == "__main__":
    unittest.main()
