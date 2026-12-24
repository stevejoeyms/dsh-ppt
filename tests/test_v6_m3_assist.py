"""V6 M3 tests: optional bounded LLM assistance, offline fallback, sanitization, cache isolation, and AC-50/AC-51."""

from __future__ import annotations

import base64
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import time
import unittest
from unittest import mock
import zipfile

from PIL import Image, ImageDraw, PngImagePlugin
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.distill_assist import (
    AssistConfig,
    AssistTracker,
    _encode_redacted_images,
    describe_rhetoric,
    extract_page_text_bboxes,
    inspect_trials,
    judge_candidates,
    redact_image_regions,
    strip_image_metadata,
)
from ppt_expert_engine.distill_catalog import build_catalog
from ppt_expert_engine.distill_index import (
    _extract_bbox_emu,
    _extract_placeholder_bboxes,
    _extract_shape_object,
    _find_first,
    _local,
    index_pages,
    preflight_source,
    triage,
)
from ppt_expert_engine.distill_pipeline import run_v6_pipeline
from ppt_expert_engine.distill_schemas import validate_document
from ppt_expert_engine.distill_semantics import extract_semantics
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.security import parse_xml_safe
from ppt_expert_engine.template_registry import get_template_readiness, load_registry

ROOT = Path(__file__).resolve().parent.parent


def _make_png_with_metadata(path: Path, secret_token: str) -> bytes:
    img = Image.new("RGB", (64, 36), (240, 244, 248))
    info = PngImagePlugin.PngInfo()
    info.add_text("Author", f"/Users/secret/{secret_token}")
    info.add_text("ReviewToken", "rtok_supersecret999")
    info.add_itxt("Description", f"Confidential {secret_token}")
    buf = io.BytesIO()
    img.save(buf, format="PNG", pnginfo=info)
    raw = buf.getvalue()
    path.write_bytes(raw)
    return raw


def _fake_batch_renderer(subset_pptx: Path, out_dir: Path) -> list[Path]:
    prs = Presentation(str(subset_pptx))
    out_dir.mkdir(parents=True, exist_ok=True)
    paths: list[Path] = []
    for idx in range(1, len(prs.slides) + 1):
        p = out_dir / f"slide_{idx:03d}.png"
        Image.new("RGB", (320, 180), (240, 244, 248)).save(str(p), format="PNG")
        paths.append(p)
    return paths


def _make_test_pptx(path: Path, slide_count: int = 4) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    for i in range(slide_count):
        s = prs.slides.add_slide(blank)
        tb = s.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(10.0), Inches(1.2))
        # Identical text across slides: v7 A3 over-merge defense gives differing
        # text signatures a 0.15 distance penalty, so pages must share normalized
        # text to cluster into one expression mode (mirrors duplicate agenda pages).
        tb.text_frame.text = "Quarterly Review SECRET_REVENUE_2026"
        tb2 = s.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(10.0), Inches(3.5))
        tb2.text_frame.text = "Detail bullet"
    prs.save(str(path))
    return path


class TestV6M3Assist(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self._tmp.name)
        self.data_root = self.tmp_dir / "data_root"
        self.data_root.mkdir(parents=True, exist_ok=True)
        self._old_env = os.environ.get("PPT_EXPERT_DATA_ROOT")
        os.environ["PPT_EXPERT_DATA_ROOT"] = str(self.data_root)

    def tearDown(self) -> None:
        if self._old_env is None:
            os.environ.pop("PPT_EXPERT_DATA_ROOT", None)
        else:
            os.environ["PPT_EXPERT_DATA_ROOT"] = self._old_env
        self._tmp.cleanup()

    def test_ac50_assist_boundaries_fallback_sanitization_and_cache_isolation(self) -> None:
        pptx_path = _make_test_pptx(self.tmp_dir / "m3_deck.pptx", slide_count=4)
        png_a = self.tmp_dir / "a.png"
        png_b = self.tmp_dir / "b.png"
        raw_a = _make_png_with_metadata(png_a, "RAW_BUSINESS_TEXT_A")
        raw_b = _make_png_with_metadata(png_b, "RAW_BUSINESS_TEXT_B")

        # Verify source PNG indeed has metadata before stripping
        with Image.open(io.BytesIO(raw_a)) as im_dirty:
            self.assertIn("Author", im_dirty.info)
            self.assertIn("ReviewToken", im_dirty.info)

        # (a) Default disabled: llm_call_count == 0, assist_status == "disabled"
        base_res = run_v6_pipeline(
            pptx_path,
            "acme_m3",
            entry="standard",
            analysis_only=False,
            renderer=_fake_batch_renderer,
            check_vendor=False,
            allowed_roots=[self.tmp_dir, ROOT],
        )
        self.assertEqual(base_res["assist_status"], "disabled")
        self.assertEqual(base_res["llm_call_count"], 0)
        report_base = json.loads(Path(base_res["distill_report"]).read_text(encoding="utf-8"))
        self.assertEqual(report_base["assist_status"], "disabled")
        self.assertEqual(report_base["llm_call_count"], 0)

        # (b) client_fn is None with enabled nodes -> degraded, 0 calls
        none_cfg = AssistConfig(enabled_nodes=("s2", "s3", "s5"), client_fn=None)
        tracker_none = AssistTracker()
        j_none = judge_candidates("acme_m3", None, "exp_1", ["p1", "p2"], {"p1": png_a, "p2": png_b}, none_cfg, tracker=tracker_none)
        self.assertEqual(j_none["ordered_ids"], ["p1", "p2"])
        self.assertEqual(j_none["assist_status"], "degraded")
        self.assertEqual(tracker_none.llm_call_count, 0)

        # (c) Budget exhausted (max_calls_per_job=1)
        budget_calls = 0

        def _budget_client(_req: dict) -> dict:
            nonlocal budget_calls
            budget_calls += 1
            return {"ordered_ids": ["p2", "p1"]}

        budget_cfg = AssistConfig(enabled_nodes=("s2", "s3"), max_calls_per_job=1, client_fn=_budget_client)
        tracker_budget = AssistTracker()
        j_ok = judge_candidates("acme_budget", None, "exp_1", ["p1", "p2"], {"p1": png_a, "p2": png_b}, budget_cfg, tracker=tracker_budget)
        self.assertEqual(j_ok["ordered_ids"], ["p2", "p1"])
        self.assertEqual(j_ok["assist_status"], "active")
        r_exhausted = describe_rhetoric("acme_budget", None, "exp_1", png_a, {"slot_roles": ["title"]}, budget_cfg, tracker=tracker_budget)
        self.assertEqual(r_exhausted["assist_status"], "degraded")
        self.assertEqual(tracker_budget.llm_call_count, 1)
        self.assertEqual(budget_calls, 1)

        # (d) Network error, timeout, invalid JSON -> all degrade safely
        def _net_err(_req: dict) -> dict:
            raise ConnectionError("offline")

        def _timeout_fn(_req: dict) -> dict:
            time.sleep(5.0)
            return {"ordered_ids": ["p2", "p1"]}

        def _bad_json(_req: dict) -> str:
            return "{not valid json"

        for fn in (_net_err, _timeout_fn, _bad_json):
            cfg_bad = AssistConfig(enabled_nodes=("s2", "s3", "s5"), timeout_s=0.1, client_fn=fn)
            tr_bad = AssistTracker()
            t0 = time.monotonic()
            res_j = judge_candidates("acme_err", None, "exp_1", ["p1", "p2"], {"p1": png_a, "p2": png_b}, cfg_bad, tracker=tr_bad)
            res_r = describe_rhetoric("acme_err", None, "exp_1", png_a, {"slot_roles": ["body"]}, cfg_bad, tracker=tr_bad)
            res_t = inspect_trials("acme_err", None, "var_1", [png_a], {"status": "red", "passed": False}, cfg_bad, tracker=tr_bad)
            elapsed = time.monotonic() - t0
            if fn is _timeout_fn:
                self.assertLess(elapsed, 0.5)
            self.assertEqual(res_j["ordered_ids"], ["p1", "p2"])
            self.assertEqual(res_j["assist_status"], "degraded")
            self.assertEqual(res_r["assist_status"], "degraded")
            self.assertEqual(res_t["assist_status"], "degraded")

        # (e) S2 fabricated ID / cross-group ID / missing ID -> rejected & degraded
        for bad_order in (["p1", "p_fabricated"], ["p1"], ["p1", "p1"], ["p1", "p_other_group"]):
            cfg_fab = AssistConfig(enabled_nodes=("s2",), client_fn=lambda _r, bo=bad_order: {"ordered_ids": bo})
            res_fab = judge_candidates("acme_fab", None, "exp_1", ["p1", "p2"], None, cfg_fab)
            self.assertEqual(res_fab["ordered_ids"], ["p1", "p2"])
            self.assertEqual(res_fab["assist_status"], "degraded")

        # (f) S3 attempt to inject hard_taboos or geometry overrides -> rejected & degraded
        s0 = preflight_source(pptx_path, "acme_sem", entry="standard", check_vendor=False, allowed_roots=[self.tmp_dir])
        pidx = index_pages(pptx_path, job_salt="acme_sem:j1", source_sha256=s0["source_sha256"])
        s1 = triage(s0, pidx)
        s2_cat = build_catalog(pidx, s1)
        cfg_taboo_inj = AssistConfig(
            enabled_nodes=("s3",),
            client_fn=lambda _r: {
                "visual_rhetoric": "bold",
                "soft_recommendations": ["good"],
                "hard_taboos": ["injected_taboo"],
            },
        )
        sem_degraded = extract_semantics(s2_cat, pidx, None, s1, source_pptx=pptx_path, alias="acme_sem", assist_config=cfg_taboo_inj)
        self.assertEqual(sem_degraded["assist_status"], "degraded")
        self.assertNotIn("injected_taboo", sem_degraded["design_language_card"]["hard_taboos"])

        # (g) S5 attempt to flip red/failed gate to green/pass -> rejected & degraded
        cfg_flip = AssistConfig(
            enabled_nodes=("s5",),
            client_fn=lambda _r: {"status": "green", "passed": True, "soft_warnings": ["ignore red"]},
        )
        res_flip = inspect_trials(
            "acme_flip",
            None,
            "var_1",
            [png_a],
            {"status": "red", "passed": False, "red_flags": [{"code": "WCAG_FAIL"}]},
            cfg_flip,
        )
        self.assertEqual(res_flip["assist_status"], "degraded")
        self.assertEqual(res_flip["soft_warnings"], [])

        # (h)+(i)+(j) Valid S2/S3/S5 + same-alias cache hit vs cross-alias miss + spy on outbound payload & PNG metadata
        captured_requests: list[dict] = []

        def _spy_valid_client(req: dict) -> dict:
            captured_requests.append(req)
            node = req["node"]
            if node == "s2":
                return {"ordered_ids": list(reversed(req["candidate_ids"]))}
            if node == "s3":
                return {
                    "visual_rhetoric": "clean_executive_hierarchy",
                    "soft_recommendations": ["keep_title_under_10_words"],
                }
            if node == "s5":
                return {"soft_warnings": ["minor_margin_tightness"]}
            return {}

        cfg_valid = AssistConfig(enabled_nodes=("s2", "s3", "s5"), client_fn=_spy_valid_client)
        tr_acme = AssistTracker()
        # Dirty outbound inputs containing forbidden tokens, abs paths, and review_token
        j_valid = judge_candidates(
            "acme_cache",
            None,
            "exp_1",
            ["p1", "p2"],
            {"p1": png_a, "p2": png_b},
            cfg_valid,
            tracker=tr_acme,
            forbidden_tokens=["SECRET_REVENUE_2026"],
        )
        self.assertEqual(j_valid["ordered_ids"], ["p2", "p1"])
        self.assertEqual(j_valid["assist_status"], "active")
        self.assertFalse(j_valid["cache_hit"])
        self.assertEqual(tr_acme.llm_call_count, 1)

        # Same alias -> cache hit, llm_call_count stays 1
        j_hit = judge_candidates(
            "acme_cache",
            None,
            "exp_1",
            ["p1", "p2"],
            {"p1": png_a, "p2": png_b},
            cfg_valid,
            tracker=tr_acme,
            forbidden_tokens=["SECRET_REVENUE_2026"],
        )
        self.assertTrue(j_hit["cache_hit"])
        self.assertEqual(j_hit["ordered_ids"], ["p2", "p1"])
        self.assertEqual(tr_acme.llm_call_count, 1)

        # Different alias -> cache miss, llm_call_count increments
        tr_beta = AssistTracker()
        j_miss = judge_candidates(
            "beta_other",
            None,
            "exp_1",
            ["p1", "p2"],
            {"p1": png_a, "p2": png_b},
            cfg_valid,
            tracker=tr_beta,
            forbidden_tokens=["SECRET_REVENUE_2026"],
        )
        self.assertFalse(j_miss["cache_hit"])
        self.assertEqual(tr_beta.llm_call_count, 1)

        # S3 valid soft_recommendations & S5 valid soft_warnings
        r_valid = describe_rhetoric(
            "acme_cache",
            None,
            "exp_1",
            png_a,
            {
                "raw_text": "SECRET_REVENUE_2026",
                "review_token": "rtok_leak12345",
                "file_path": "/Users/alice/secret.pptx",
                "note": "Path /Users/alice/deck.pptx has rtok_leak12345 and SECRET_REVENUE_2026",
            },
            cfg_valid,
            tracker=tr_acme,
            forbidden_tokens=["SECRET_REVENUE_2026"],
        )
        self.assertEqual(r_valid["visual_rhetoric"], "clean_executive_hierarchy")
        self.assertIn("keep_title_under_10_words", r_valid["soft_recommendations"])

        t_valid = inspect_trials(
            "acme_cache",
            None,
            "var_1",
            [png_a],
            {"status": "green", "passed": True},
            cfg_valid,
            tracker=tr_acme,
            forbidden_tokens=["SECRET_REVENUE_2026"],
        )
        self.assertEqual(t_valid["assist_status"], "active")
        self.assertEqual(t_valid["soft_warnings"][0]["message"], "minor_margin_tightness")

        # Spy assertions on serialized outbound payloads and stripped PNG bytes
        self.assertGreaterEqual(len(captured_requests), 3)
        for req in captured_requests:
            serialized = json.dumps(req, ensure_ascii=False)
            self.assertNotIn("SECRET_REVENUE_2026", serialized)
            self.assertNotIn("rtok_", serialized)
            self.assertNotIn("/Users/", serialized)
            self.assertNotIn("raw_text", serialized)
            for img_entry in req.get("images", []):
                decoded_png = base64.b64decode(img_entry["png_b64"])
                with Image.open(io.BytesIO(decoded_png)) as im_clean:
                    self.assertEqual(im_clean.info, {})

        # Verify direct strip_image_metadata on bytes & path
        stripped_from_path = strip_image_metadata(png_a)
        with Image.open(io.BytesIO(stripped_from_path)) as im_p:
            self.assertEqual(im_p.info, {})

    def test_ac51_full_regression_legacy_allowlist_and_vendor_untouched(self) -> None:
        # 1. corp-default allowlist is valid and usable
        reg = load_registry()
        self.assertIn("corp-default", reg.get("templates", {}))
        corp_entry = reg["templates"]["corp-default"]
        readiness = get_template_readiness("corp-default", corp_entry)
        self.assertTrue(readiness["selectable"])
        self.assertEqual(readiness["production_state"], "legacy_v4")

        # 2. Forged corp-default (missing/tampered tokens_hash) or deleted schema_version is rejected
        forged_entry = dict(corp_entry)
        forged_entry.pop("tokens_hash", None)
        forged_readiness = get_template_readiness("corp-default", forged_entry)
        self.assertFalse(forged_readiness["selectable"])

        forged_doc = {"schema_version": "99.0", "alias": "corp-default", "analysis_only": True, "source_slide_count": 5}
        with self.assertRaises(EngineError):
            validate_document("distill_report", forged_doc)
        deleted_sv = {"alias": "corp-default", "analysis_only": True, "source_slide_count": 5}
        with self.assertRaises(EngineError):
            validate_document("distill_report", deleted_sv)

        # 3. Unconfirmed candidate template cannot be used/selected
        pptx_path = _make_test_pptx(self.tmp_dir / "unconfirmed.pptx", slide_count=4)
        buf = io.StringIO()
        import contextlib
        with (
            mock.patch("ppt_expert_engine.distill_render._invoke_renderer", side_effect=lambda _r, sp, wd: _fake_batch_renderer(sp, wd)),
            contextlib.redirect_stdout(buf),
        ):
            rc = cli_main(
                [
                    "--host-workspace",
                    str(self.tmp_dir),
                    "distill",
                    str(pptx_path),
                    "--alias",
                    "unconf_client",
                    "--v6",
                    "--assist-nodes",
                    "s2,s3,s5",
                ]
            )
        self.assertEqual(rc, 0)
        cli_out = json.loads(buf.getvalue())
        self.assertTrue(cli_out["ok"])
        self.assertFalse(cli_out["selectable"])
        self.assertEqual(cli_out["assist_status"], "degraded")  # enabled nodes without online client
        self.assertNotIn("review_token", buf.getvalue())
        self.assertNotIn("unconf_client", load_registry().get("templates", {}))

        # 4. third_party/ppt-master has zero modifications
        diff_proc = subprocess.run(
            ["git", "diff", "--name-only", "third_party/ppt-master"],
            cwd=ROOT,
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(diff_proc.returncode, 0)
        self.assertEqual(diff_proc.stdout.strip(), "")

    def test_p0_outbound_image_pixel_redaction_canary(self) -> None:
        pptx_path = _make_test_pptx(self.tmp_dir / "canary_deck.pptx", slide_count=2)
        s0 = preflight_source(pptx_path, "acme_canary", entry="standard", check_vendor=False, allowed_roots=[self.tmp_dir])
        pidx = index_pages(pptx_path, job_salt="acme_canary:j1", source_sha256=s0["source_sha256"])
        s1 = triage(s0, pidx)
        s2_cat = build_catalog(pidx, s1)

        # Build a 1920x1080 source PNG with canary magenta pixels inside the text bbox and header region
        # plus metadata chunks, and safe blue pixels in an unmasked middle-right region.
        canary_rgb = (255, 0, 255)
        safe_rgb = (20, 120, 220)
        src_png = self.tmp_dir / "canary_source.png"
        img = Image.new("RGB", (960, 540), (245, 247, 250))
        draw = ImageDraw.Draw(img)
        # Header region (top 10% -> y in [0, 54])
        draw.rectangle((40, 10, 400, 40), fill=canary_rgb)
        # Text bbox region matching _make_test_pptx first textbox: Inches(0.8, 0.8, 10.0, 1.2) on 13.333x7.5
        # In 960x540: x=[58, 778], y=[58, 144]
        draw.rectangle((80, 70, 700, 130), fill=canary_rgb)
        # Safe non-text region outside header/footer/textboxes (y around 420, x around 800)
        draw.rectangle((780, 410, 860, 450), fill=safe_rgb)

        info = PngImagePlugin.PngInfo()
        info.add_text("ReviewToken", "rtok_canary_secret_123")
        info.add_text("Author", "/Users/canary/secret.pptx")
        img.save(src_png, format="PNG", pnginfo=info)

        captured: list[dict] = []

        def _spy_canary(req: dict) -> dict:
            captured.append(req)
            if req["node"] == "s3":
                return {"visual_rhetoric": "clean", "soft_recommendations": ["keep_clean"]}
            if req["node"] == "s2":
                return {"ordered_ids": list(req["candidate_ids"])}
            return {"soft_warnings": []}

        cfg = AssistConfig(enabled_nodes=("s2", "s3", "s5"), client_fn=_spy_canary)
        png_map = {p["page_id"]: src_png for p in pidx["pages"]}
        extract_semantics(s2_cat, pidx, png_map, s1, source_pptx=pptx_path, alias="acme_canary", assist_config=cfg)
        # Also exercise S2 and S5 outbound image paths directly
        first_pid = pidx["pages"][0]["page_id"]
        second_pid = pidx["pages"][1]["page_id"]
        build_catalog(
            pidx,
            s1,
            alias="acme_canary",
            assist_config=cfg,
            thumbnails_by_page={first_pid: src_png, second_pid: src_png},
        )
        # S5 trial PNG with header & footer canary
        trial_png = self.tmp_dir / "canary_trial.png"
        t_img = Image.new("RGB", (960, 540), (245, 247, 250))
        t_draw = ImageDraw.Draw(t_img)
        t_draw.rectangle((40, 10, 400, 40), fill=canary_rgb)
        t_draw.rectangle((40, 505, 400, 535), fill=canary_rgb)
        t_img.save(trial_png, format="PNG", pnginfo=info)

        inspect_trials("acme_canary", None, "var_1", [trial_png], {"status": "green", "passed": True}, cfg)

        self.assertGreaterEqual(len(captured), 3)
        for req in captured:
            for img_entry in req.get("images", []):
                decoded = base64.b64decode(img_entry["png_b64"])
                with Image.open(io.BytesIO(decoded)) as im_out:
                    self.assertEqual(im_out.info, {})
                    pixels = set(im_out.get_flattened_data())
                    self.assertNotIn(canary_rgb, pixels)

        # Direct redact_image_regions preserves non-masked regions while stripping canary & metadata
        direct_redacted = redact_image_regions(src_png, text_bboxes=[[115.2, 115.2, 1440.0, 172.8]], redact_header_footer=True)
        with Image.open(io.BytesIO(direct_redacted)) as im_dir:
            self.assertEqual(im_dir.info, {})
            self.assertNotIn(canary_rgb, set(im_dir.get_flattened_data()))
            self.assertEqual(im_dir.getpixel((820, 430)), safe_rgb)

    def test_p1_nonblocking_timeout_returns_degraded_quickly(self) -> None:
        png_a = self.tmp_dir / "timeout_a.png"
        _make_png_with_metadata(png_a, "TIMEOUT_TEST")

        def _blocking_client(_req: dict) -> dict:
            time.sleep(5.0)
            return {"visual_rhetoric": "late", "soft_recommendations": ["late"]}

        cfg = AssistConfig(enabled_nodes=("s3",), timeout_s=0.1, client_fn=_blocking_client)
        tracker = AssistTracker()
        start = time.monotonic()
        res = describe_rhetoric("acme_timeout", None, "exp_1", png_a, {"slot_roles": ["title"]}, cfg, tracker=tracker)
        elapsed = time.monotonic() - start
        self.assertLess(elapsed, 0.5)
        self.assertEqual(res["assist_status"], "degraded")
        self.assertEqual(tracker.llm_call_count, 1)

    def test_p2_resume_after_s2_preserves_assist_budget_and_call_count(self) -> None:
        # Build a 4-slide deck with 2 distinct layouts so S2 has 2 expression modes (each with 2 variants -> 2 S2 calls,
        # or 1 mode with 4 variants -> 1 S2 call). Use 4 identical-layout slides so S2 makes 1 call.
        pptx_path = _make_test_pptx(self.tmp_dir / "resume_budget.pptx", slide_count=4)
        actual_calls: list[str] = []

        def _counting_client(req: dict) -> dict:
            node = req["node"]
            actual_calls.append(node)
            if node == "s2":
                return {"ordered_ids": list(reversed(req["candidate_ids"]))}
            if node == "s3":
                return {"visual_rhetoric": "executive", "soft_recommendations": ["concise"]}
            if node == "s5":
                return {"soft_warnings": ["minor_note"]}
            return {}

        cfg = AssistConfig(enabled_nodes=("s2", "s3", "s5"), max_calls_per_job=2, client_fn=_counting_client)

        def _failing_renderer(_sp: Path, _wd: Path) -> list[Path]:
            raise RuntimeError("simulated crash during s3_prep")

        with self.assertRaises(EngineError):
            run_v6_pipeline(
                pptx_path,
                "acme_resume",
                entry="standard",
                analysis_only=False,
                renderer=_failing_renderer,
                check_vendor=False,
                allowed_roots=[self.tmp_dir, ROOT],
                assist_config=cfg,
            )

        jobs_dir = self.data_root / "clients" / "acme_resume" / "jobs"
        job_ids = [p.name for p in jobs_dir.iterdir() if p.is_dir()]
        self.assertEqual(len(job_ids), 1)
        job_id = job_ids[0]
        self.assertEqual(len(actual_calls), 1)  # S2 made 1 call before s3_prep crashed

        resumed = run_v6_pipeline(
            pptx_path,
            "acme_resume",
            entry="standard",
            analysis_only=False,
            resume_job_id=job_id,
            renderer=_fake_batch_renderer,
            trial_renderer=_fake_batch_renderer,
            check_vendor=False,
            allowed_roots=[self.tmp_dir, ROOT],
            assist_config=cfg,
        )
        self.assertTrue(resumed["ok"])
        # max_calls_per_job=2: S2 used 1 before crash, S3 used 1 after resume, S5 was blocked by budget!
        self.assertEqual(len(actual_calls), 2)
        self.assertEqual(actual_calls, ["s2", "s3"])
        self.assertEqual(resumed["llm_call_count"], 2)
        self.assertEqual(resumed["assist_status"], "degraded")

    def test_p0_placeholder_inheritance_and_table_graphicframe_redaction(self) -> None:
        pptx_path = self.tmp_dir / "placeholder_and_table.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content
        slide.shapes.title.text = "Placeholder Title"
        body_ph = slide.shapes.placeholders[1]
        body_ph.text_frame.text = "Inherited body placeholder secret"
        tbl_shape = slide.shapes.add_table(2, 2, Inches(1.5), Inches(5.0), Inches(7.0), Inches(1.5))
        tbl_shape.table.cell(0, 0).text = "Metric"
        tbl_shape.table.cell(0, 1).text = "$99M"
        prs.save(str(pptx_path))

        s0 = preflight_source(pptx_path, "acme_ph", entry="standard", check_vendor=False, allowed_roots=[self.tmp_dir])
        pidx = index_pages(pptx_path, job_salt="acme_ph:j1", source_sha256=s0["source_sha256"])
        page = pidx["pages"][0]

        # Verify direct _extract_shape_object on slide XML elements
        with zipfile.ZipFile(pptx_path, "r") as zf:
            slide_root = parse_xml_safe(zf.read("ppt/slides/slide1.xml"))
            layout_root = parse_xml_safe(zf.read(page["layout_part"]))
            layout_phs = _extract_placeholder_bboxes(layout_root)
            master_phs = _extract_placeholder_bboxes(parse_xml_safe(zf.read(page["master_part"])))
            sp_tree = _find_first(slide_root, "spTree")
            self.assertIsNotNone(sp_tree)

            body_elem = None
            table_elem = None
            for child in sp_tree:
                tag = _local(child.tag)
                if tag == "sp":
                    ph = _find_first(child, "ph")
                    if ph is not None and ph.attrib.get("idx") == "1":
                        body_elem = child
                elif tag == "graphicFrame" and _find_first(child, "tbl") is not None:
                    table_elem = child

            self.assertIsNotNone(body_elem)
            self.assertIsNotNone(table_elem)
            # Confirm the slide placeholder itself omits xfrm before inheritance
            self.assertEqual(_extract_bbox_emu(body_elem), [0, 0, 0, 0])

            body_obj, body_cat, _ = _extract_shape_object(
                body_elem,
                s0["slide_width_emu"],
                s0["slide_height_emu"],
                zf,
                {},
                layout_placeholders=layout_phs,
                master_placeholders=master_phs,
            )
            self.assertEqual(body_cat, "text")
            self.assertGreater(body_obj["bbox"][2], 0.0)
            self.assertGreater(body_obj["bbox"][3], 0.0)

            table_obj, table_cat, _ = _extract_shape_object(
                table_elem,
                s0["slide_width_emu"],
                s0["slide_height_emu"],
                zf,
                {},
            )
            self.assertEqual(table_cat, "table")
            self.assertGreater(table_obj["bbox"][2], 0.0)
            self.assertGreater(table_obj["bbox"][3], 0.0)

        # Verify index_pages also populated non-zero bboxes for both objects
        indexed_tables = [o for o in page["objects"] if o["category"] == "table"]
        indexed_bodies = [o for o in page["objects"] if o["is_placeholder"] and o["role"] != "title"]
        self.assertEqual(len(indexed_tables), 1)
        self.assertEqual(len(indexed_bodies), 1)
        self.assertGreater(indexed_tables[0]["bbox"][2], 0.0)
        self.assertGreater(indexed_tables[0]["bbox"][3], 0.0)
        self.assertGreater(indexed_bodies[0]["bbox"][2], 0.0)
        self.assertGreater(indexed_bodies[0]["bbox"][3], 0.0)

        # Build 960x540 PNG with (255, 0, 255) canary pixels inside BOTH body placeholder and table bboxes
        canary_rgb = (255, 0, 255)
        safe_rgb = (20, 120, 220)
        src_png = self.tmp_dir / "ph_table_canary.png"
        img = Image.new("RGB", (960, 540), (245, 247, 250))
        draw = ImageDraw.Draw(img)

        def _center_rect(bbox_1080: list[float]) -> tuple[int, int, int, int]:
            cx = int(((bbox_1080[0] + bbox_1080[2] / 2.0) / 1920.0) * 960.0)
            cy = int(((bbox_1080[1] + bbox_1080[3] / 2.0) / 1080.0) * 540.0)
            return (cx - 20, cy - 10, cx + 20, cy + 10)

        draw.rectangle(_center_rect(indexed_bodies[0]["bbox"]), fill=canary_rgb)
        draw.rectangle(_center_rect(indexed_tables[0]["bbox"]), fill=canary_rgb)
        # Safe region outside header/footer/placeholder/table (far right, y=420)
        draw.rectangle((880, 410, 920, 440), fill=safe_rgb)
        img.save(src_png, format="PNG")

        bboxes = extract_page_text_bboxes(page)
        encoded = _encode_redacted_images({"p_0001": src_png}, text_bboxes_by_id={"p_0001": bboxes})
        self.assertEqual(len(encoded), 1)
        decoded = base64.b64decode(encoded[0]["png_b64"])
        with Image.open(io.BytesIO(decoded)) as im_out:
            self.assertEqual(im_out.info, {})
            self.assertNotIn(canary_rgb, set(im_out.get_flattened_data()))
            self.assertEqual(im_out.getpixel((900, 425)), safe_rgb)

        # Defense-in-depth: zero-sized bbox on text/table object falls back to conservative body band
        unlocalized_page = {
            "objects": [{"category": "table", "text_char_count": 12, "bbox": [0.0, 0.0, 0.0, 0.0]}]
        }
        fallback_bboxes = extract_page_text_bboxes(unlocalized_page)
        self.assertEqual(fallback_bboxes, [[0.0, 150.0, 1920.0, 820.0]])
        band_redacted = redact_image_regions(src_png, text_bboxes=[[0.0, 0.0, 0.0, 0.0]], redact_header_footer=True)
        with Image.open(io.BytesIO(band_redacted)) as im_band:
            self.assertNotIn(canary_rgb, set(im_band.get_flattened_data()))
