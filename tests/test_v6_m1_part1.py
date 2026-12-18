"""Unit and adversarial boundary tests for V6 M1 Part 1 (T1.1 - T1.4)."""

from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from ppt_expert_engine import errors
from ppt_expert_engine.attestation import strip_review_tokens
from ppt_expert_engine.distill_catalog import build_catalog, verify_coverage
from ppt_expert_engine.distill_geometry import (
    CASE_DECK_POLICY,
    MAX_MASTER_COUNT,
    MAX_RAW_LAYOUT_COUNT,
    MAX_SLIDE_COUNT,
    MAX_SOURCE_BYTES,
    STANDARD_POLICY,
    check_entry_budget,
)
from ppt_expert_engine.distill_index import index_pages, preflight_source, triage
from ppt_expert_engine.distill_schemas import safe_json_loads, validate_document
from ppt_expert_engine.distill_store import (
    commit_stage,
    create_or_load_job,
    load_job_status,
    resume_job,
    verify_checkpoint,
)
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.runtime_paths import (
    advisory_file_lock,
    get_clients_root,
    resolve_client_job_dir,
    resolve_client_jobs_root,
    resolve_client_root,
)


def _make_16_9_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


class TestT11ContractsAndBudget(unittest.TestCase):
    def test_v6_error_codes_present(self) -> None:
        for code in (
            "SOURCE_ENTRY_MISMATCH",
            "SOURCE_CHANGED",
            "CHECKPOINT_CORRUPT",
            "UNSUPPORTED_SCHEMA_VERSION",
            "EXPRESSION_COVERAGE_INCOMPLETE",
            "REPRESENTATIVE_RENDER_FAILED",
            "TEMPLATE_NOT_CONFIRMED",
        ):
            self.assertEqual(getattr(errors, code), code)
            self.assertEqual(getattr(EngineError, code), code)

    def test_strip_review_tokens_recursive(self) -> None:
        raw = {
            "ok": True,
            "review_token": "secret123",
            "nested": [{"review_token": "abc", "keep": 1}, {"deep": {"review_token": "xyz", "v": "ok"}}],
        }
        cleaned = strip_review_tokens(raw)
        self.assertNotIn("review_token", cleaned)
        self.assertEqual(cleaned["nested"][0], {"keep": 1})
        self.assertEqual(cleaned["nested"][1]["deep"], {"v": "ok"})
        # Original dict must remain untouched
        self.assertIn("review_token", raw)

    def test_client_scoped_paths_and_symlink_containment(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.dict(os.environ, {"PPT_EXPERT_DATA_ROOT": tmp}):
                croot = resolve_client_root("acme-corp")
                self.assertEqual(croot, (get_clients_root() / "acme-corp").resolve())
                self.assertEqual(resolve_client_jobs_root("acme-corp"), croot / "jobs")
                jdir = resolve_client_job_dir("acme-corp", "job_001")
                self.assertEqual(jdir, croot / "jobs" / "job_001")

                for bad_alias in ("", "../evil", "a/b", "BAD_UPPER", "x"):
                    with self.assertRaises(EngineError) as ctx:
                        resolve_client_root(bad_alias)
                    self.assertEqual(ctx.exception.code, "INVALID_PATH")

                # Symlink cross-client escape must be rejected
                get_clients_root().mkdir(parents=True, exist_ok=True)
                (get_clients_root() / "other-client").mkdir(parents=True, exist_ok=True)
                symlink_client = get_clients_root() / "evil-link"
                symlink_client.symlink_to(get_clients_root() / "other-client")
                with self.assertRaises(EngineError) as ctx:
                    resolve_client_root("evil-link")
                self.assertEqual(ctx.exception.code, "INVALID_PATH")

                lock_file = Path(tmp) / "test.lock"
                with advisory_file_lock(lock_file):
                    self.assertTrue(lock_file.exists())

    def test_entry_budget_boundaries(self) -> None:
        self.assertEqual(STANDARD_POLICY.max_slides, MAX_SLIDE_COUNT)
        self.assertIsNone(CASE_DECK_POLICY.max_slides)

        # Standard exact boundaries
        ok_std = check_entry_budget("standard", MAX_SOURCE_BYTES, 20, 4, 64)
        self.assertTrue(ok_std["ok"])

        with self.assertRaises(EngineError) as ctx:
            check_entry_budget("standard", MAX_SOURCE_BYTES + 1, 10, 1, 5)
        self.assertEqual(ctx.exception.code, "SOURCE_BUDGET_EXCEEDED")

        with self.assertRaises(EngineError) as ctx:
            check_entry_budget("standard", 1024, 21, 1, 5)
        self.assertEqual(ctx.exception.code, "SOURCE_BUDGET_EXCEEDED")

        with self.assertRaises(EngineError) as ctx:
            check_entry_budget("standard", 1024, 10, MAX_MASTER_COUNT + 1, 5)
        self.assertEqual(ctx.exception.code, "SOURCE_BUDGET_EXCEEDED")

        with self.assertRaises(EngineError) as ctx:
            check_entry_budget("standard", 1024, 10, 1, MAX_RAW_LAYOUT_COUNT + 1)
        self.assertEqual(ctx.exception.code, "SOURCE_BUDGET_EXCEEDED")

        # Case-deck boundaries
        with self.assertRaises(EngineError) as ctx:
            check_entry_budget("case-deck", 1024, 20, 1, 5)
        self.assertEqual(ctx.exception.code, "SOURCE_ENTRY_MISMATCH")

        ok_cd = check_entry_budget("case-deck", MAX_SOURCE_BYTES, 116, 8, 90)
        self.assertTrue(ok_cd["ok"])


class TestT12SchemasAndStore(unittest.TestCase):
    def test_schemas_reject_nan_and_bad_version(self) -> None:
        with self.assertRaises(EngineError) as ctx:
            safe_json_loads('{"schema_version": "1.0", "val": NaN}')
        self.assertEqual(ctx.exception.code, "INVALID_JSON")

        with self.assertRaises(EngineError) as ctx:
            validate_document("s0_preflight", {"schema_version": "99.0"})
        self.assertEqual(ctx.exception.code, "UNSUPPORTED_SCHEMA_VERSION")

    def test_checkpoint_commit_resume_and_tamper_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.dict(os.environ, {"PPT_EXPERT_DATA_ROOT": tmp}):
                src_sha = "a" * 64
                job = create_or_load_job("client-a", "job_100", entry="case-deck", mode="analysis_only", source_sha256=src_sha)
                job_dir = job["job_dir"]
                self.assertTrue(job["created"])

                s0_doc = {
                    "schema_version": "1.0",
                    "entry": "case-deck",
                    "source_sha256": src_sha,
                    "file_size_bytes": 2048,
                    "slide_count": 25,
                    "master_count": 1,
                    "raw_layout_count": 5,
                    "vendor_verified": True,
                }
                commit_stage(job_dir, "s0_preflight", s0_doc, src_sha)

                s1_doc = {
                    "schema_version": "1.0",
                    "policy": "TRIAGE_V1_POLICY",
                    "entry": "case-deck",
                    "path": "C",
                    "metrics": {"P": 0.1, "L": 0.2, "F": 0.9},
                    "full_import_allowed": False,
                    "full_source_render_allowed": False,
                    "visible_count": 25,
                    "hidden_count": 0,
                }
                commit_stage(job_dir, "s1_triage", s1_doc, src_sha)

                # Resume skips s0_preflight, stops at missing page_index
                resumed = resume_job("client-a", "job_100", entry="case-deck", mode="analysis_only", source_sha256=src_sha)
                self.assertEqual(resumed["completed_stages"], ["s0_preflight"])
                self.assertEqual(resumed["resume_from"], "page_index")

                # Entry tampering on resume fails closed
                with self.assertRaises(EngineError) as ctx:
                    resume_job("client-a", "job_100", entry="standard", mode="analysis_only", source_sha256=src_sha)
                self.assertEqual(ctx.exception.code, "ENTRY_MODE_MISMATCH")

                # Source SHA change fails closed without modifying existing checkpoints
                before_bytes = (job_dir / "checkpoints" / "s0_preflight.json").read_bytes()
                with self.assertRaises(EngineError) as ctx:
                    resume_job("client-a", "job_100", entry="case-deck", mode="analysis_only", source_sha256="b" * 64)
                self.assertEqual(ctx.exception.code, "SOURCE_CHANGED")
                self.assertEqual((job_dir / "checkpoints" / "s0_preflight.json").read_bytes(), before_bytes)

                # Cross-client job lookup fails closed
                with self.assertRaises(EngineError) as ctx:
                    load_job_status("client-b", "job_100")
                self.assertEqual(ctx.exception.code, "JOB_NOT_FOUND")

                # Corrupt checkpoint JSON raises CHECKPOINT_CORRUPT
                (job_dir / "checkpoints" / "s0_preflight.json").write_text("{corrupt", encoding="utf-8")
                with self.assertRaises(EngineError) as ctx:
                    verify_checkpoint(job_dir, "s0_preflight")
                self.assertEqual(ctx.exception.code, "CHECKPOINT_CORRUPT")


class TestT13PreflightIndexTriage(unittest.TestCase):
    def test_preflight_index_and_triage(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            # 1) 4:3 aspect ratio rejected with zero side effects
            prs_43 = Presentation()
            prs_43.slide_width = Inches(10)
            prs_43.slide_height = Inches(7.5)
            prs_43.slides.add_slide(prs_43.slide_layouts[0])
            p43 = tmp_path / "deck43.pptx"
            prs_43.save(str(p43))
            with self.assertRaises(EngineError) as ctx:
                preflight_source(p43, "acme", entry="standard", check_vendor=False, allowed_roots=[tmp_path])
            self.assertEqual(ctx.exception.code, "UNSUPPORTED_ASPECT_RATIO")

            # 2) Build a 22-slide 16:9 case-deck with hidden slide, chart, table, and free-canvas shapes
            prs = _make_16_9_prs()
            blank_layout = prs.slide_layouts[6]
            title_content_layout = prs.slide_layouts[1]

            for i in range(22):
                if i < 2:
                    sl = prs.slides.add_slide(title_content_layout)
                    sl.shapes.title.text = f"SECRET_TITLE_{i}"
                    sl.placeholders[1].text = f"CONFIDENTIAL_BODY_{i}"
                else:
                    sl = prs.slides.add_slide(blank_layout)
                    tb = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
                    tb.text_frame.text = f"SECRET_FREE_TEXT_{i}"
                    if i % 3 == 0:
                        cdata = CategoryChartData()
                        cdata.categories = ["A", "B"]
                        cdata.add_series("S1", (1.0, 2.0))
                        sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2.5), Inches(5), Inches(3), cdata)
                    elif i % 3 == 1:
                        sl.shapes.add_table(2, 2, Inches(1), Inches(2.5), Inches(5), Inches(2))
                    else:
                        sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(2.5), Inches(4), Inches(2))

            pptx_path = tmp_path / "case22.pptx"
            prs.save(str(pptx_path))

            # Standard entry must reject 22 slides
            with self.assertRaises(EngineError) as ctx:
                preflight_source(pptx_path, "acme", entry="standard", check_vendor=False, allowed_roots=[tmp_path])
            self.assertEqual(ctx.exception.code, "SOURCE_BUDGET_EXCEEDED")

            # Case-deck entry succeeds
            s0 = preflight_source(pptx_path, "acme", entry="case-deck", check_vendor=False, allowed_roots=[tmp_path])
            self.assertEqual(s0["slide_count"], 22)

            pidx = index_pages(pptx_path, job_salt="salt_xyz", source_sha256=s0["source_sha256"])
            self.assertEqual(pidx["slide_count"], 22)
            self.assertEqual([p["page_number"] for p in pidx["pages"]], list(range(1, 23)))
            # Privacy: no raw business text or absolute paths in page_index
            serialized = json.dumps(pidx)
            self.assertNotIn("SECRET_TITLE_", serialized)
            self.assertNotIn("CONFIDENTIAL_BODY_", serialized)
            self.assertNotIn("SECRET_FREE_TEXT_", serialized)
            self.assertNotIn(str(tmp_path), serialized)

            s1 = triage(s0, pidx)
            self.assertIn(s1["path"], ("B", "C"))
            self.assertFalse(s1["full_import_allowed"])
            self.assertFalse(s1["full_source_render_allowed"])


class TestT14CatalogAndCoverage(unittest.TestCase):
    def _make_page(
        self,
        idx: int,
        *,
        hidden: bool = False,
        blank: bool = False,
        title_top: bool = True,
        carrier: str = "text",
        chart_type: str | None = None,
    ) -> dict:
        pid = f"p_{idx:04d}"
        if blank:
            return {
                "page_id": pid,
                "page_number": idx,
                "slide_part": f"ppt/slides/slide{idx}.xml",
                "hidden": hidden,
                "master_id": "m0",
                "master_part": "ppt/slideMasters/slideMaster1.xml",
                "layout_id": "m0_l6",
                "layout_part": "ppt/slideLayouts/slideLayout7.xml",
                "layout_name": "Blank",
                "shape_counts": {"text": 0, "chart": 0, "image": 0, "table": 0, "connector": 0, "group": 0, "other": 0},
                "objects": [],
                "geometry_signature": "empty",
                "content_fingerprint": f"fp_{idx}",
                "risk_flags": ["hidden"] if hidden else [],
            }

        objs = [
            {
                "role": "title",
                "category": "text",
                "is_placeholder": True,
                "bbox": [100.0, 80.0 if title_top else 700.0, 1600.0, 120.0],
                "bbox_emu": [100, 100, 1000, 200],
                "text_char_count": 20,
                "chart_type": None,
                "risk_flags": [],
            },
            {
                "role": "body" if carrier == "text" else carrier,
                "category": carrier,
                "is_placeholder": carrier == "text",
                "bbox": [100.0, 260.0 if title_top else 120.0, 1600.0, 400.0],
                "bbox_emu": [100, 300, 1000, 500],
                "text_char_count": 50 if carrier == "text" else 0,
                "chart_type": chart_type,
                "risk_flags": [],
            },
        ]
        sig = f"sig_{title_top}_{carrier}_{chart_type}"
        return {
            "page_id": pid,
            "page_number": idx,
            "slide_part": f"ppt/slides/slide{idx}.xml",
            "hidden": hidden,
            "master_id": "m0",
            "master_part": "ppt/slideMasters/slideMaster1.xml",
            "layout_id": "m0_l1",
            "layout_part": "ppt/slideLayouts/slideLayout2.xml",
            "layout_name": "Title and Content",
            "shape_counts": {
                "text": 2 if carrier == "text" else 1,
                "chart": 1 if carrier == "chart" else 0,
                "image": 0,
                "table": 1 if carrier == "table" else 0,
                "connector": 0,
                "group": 0,
                "other": 0,
            },
            "objects": objs,
            "geometry_signature": sig,
            "content_fingerprint": f"fp_{idx}",
            "risk_flags": ["hidden"] if hidden else [],
        }

    def test_role_swap_scarcity_and_coverage_conservation(self) -> None:
        pages = [
            self._make_page(1, hidden=True, blank=True),  # hidden
            self._make_page(2, hidden=False, blank=True),  # blank visible
            self._make_page(3, title_top=True, carrier="text"),
            self._make_page(4, title_top=True, carrier="text"),
            self._make_page(5, title_top=True, carrier="text"),
            self._make_page(6, title_top=True, carrier="text"),
            self._make_page(7, title_top=True, carrier="text"),
            self._make_page(8, title_top=True, carrier="text"),  # 6th member -> alternate
            self._make_page(9, title_top=False, carrier="text"),  # role-position swap -> distinct mode (<3 -> VARIANT_SCARCITY)
            self._make_page(10, title_top=True, carrier="chart", chart_type="barChart"),
            self._make_page(11, title_top=True, carrier="chart", chart_type="pieChart"),
        ]
        page_index = {
            "schema_version": "1.0",
            "source_sha256": "c" * 64,
            "slide_count": len(pages),
            "visible_count": 10,
            "hidden_count": 1,
            "pages": pages,
        }
        s1_triage = {
            "schema_version": "1.0",
            "policy": "TRIAGE_V1_POLICY",
            "entry": "case-deck",
            "path": "B",
            "metrics": {"P": 0.8, "L": 0.8, "F": 0.2},
            "full_import_allowed": False,
            "full_source_render_allowed": False,
            "visible_count": 10,
            "hidden_count": 1,
        }
        cat = build_catalog(page_index, s1_triage)
        self.assertEqual(cat["source_slide_count"], 11)
        self.assertEqual(cat["hidden_count"], 1)
        self.assertEqual(cat["excluded_visible_count"], 1)
        self.assertEqual(cat["assigned_visible_count"], 9)
        self.assertEqual(cat["expression_mode_count"], 4)
        self.assertEqual(cat["coverage_ratio"], 1.0)
        # 5 from mode1 + 1 from role-swap + 1 barChart + 1 pieChart = 8 selected variants
        self.assertEqual(cat["selected_variant_count"], 8)
        self.assertTrue(any(w["code"] == "VARIANT_SCARCITY" for w in cat["warnings"]))

        # Tampering member list must fail verify_coverage
        broken = dict(cat)
        broken["assigned_visible_count"] = 8
        with self.assertRaises(EngineError) as ctx:
            verify_coverage(broken)
        self.assertEqual(ctx.exception.code, "EXPRESSION_COVERAGE_INCOMPLETE")


if __name__ == "__main__":
    unittest.main()
