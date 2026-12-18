"""Tests for v5 fact base gate, no-op patch rejection, render diff rework evidence, CLI, and SKILL.md parity."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PIL import Image, ImageDraw

from ppt_expert_engine.cli import build_parser, main as cli_main
from ppt_expert_engine.compiler import build_pptx
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.facts import confirm_fact_base, save_fact_base, verify_plan_facts
from ppt_expert_engine.patcher import apply_review_patch, unpack_roundtrip
from ppt_expert_engine.qa_lint import run_qa_gate
from ppt_expert_engine.render_preview import RendererBackend, register_renderer, render_pptx_preview
from ppt_expert_engine.review import save_review_report
from ppt_expert_engine.security import project_root
from ppt_expert_engine.workflow import (
    compile_slide,
    confirm_plan,
    get_run_details,
    init_run,
    load_run_state,
    require_confirmed_plan,
    run_dir_for,
    save_plan,
)


def _valid_svg(title: str = "Test Slide", fill: str = "#FFFFFF", extra_rect: str = "") -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" width="1920" height="1080"\n'
        '     font-family="Arial, Microsoft YaHei, sans-serif">\n'
        f'  <rect id="bg_canvas" x="0" y="0" width="1920" height="1080" fill="{fill}" />\n'
        '  <g id="zone_nav_bar" data-pptx-bounds="80,28,1200,28">\n'
        '    <text x="80" y="48" font-size="14" fill="#4A5568">SECTION 01 | OVERVIEW</text>\n'
        '  </g>\n'
        '  <g id="zone_title_band" data-pptx-bounds="80,64,1520,76">\n'
        f'    <text x="80" y="102" font-size="30" font-weight="bold" fill="#1A202C">{title}</text>\n'
        '  </g>\n'
        '  <g id="zone_canvas_body" data-pptx-bounds="80,196,1760,804">\n'
        '    <rect x="80" y="216" width="840" height="720" rx="8" fill="#F4F6F9" stroke="#CBD5E1" stroke-width="1" />\n'
        '    <text x="112" y="268" font-size="22" font-weight="bold" fill="#1B4B8A">01. Key Finding</text>\n'
        '    <text x="112" y="316" font-size="18" fill="#1A202C">Structured shape layout.</text>\n'
        f'    {extra_rect}\n'
        '  </g>\n'
        '  <g id="zone_footer_source" data-pptx-bounds="80,1018,1760,38">\n'
        '    <text x="80" y="1040" font-size="13" fill="#4A5568">Source: Internal Model FY26</text>\n'
        '  </g>\n'
        '</svg>\n'
    )


def _v2_plan(with_evidence: bool = True) -> dict:
    slide1 = {
        "slide_id": "p01",
        "seq": 1,
        "title": "Q1 Revenue grew 15% YoY to 120M USD",
        "pattern_id": "P03_chart_insight",
        "core_message": "Revenue reached 120M USD in Q1",
        "audience_move": "Align on Q1 growth",
        "relationships": "metric_highlight",
        "composition": "single_focus",
        "visual_carrier": "chart",
        "out_of_scope": ["Q2 forecast"],
    }
    if with_evidence:
        slide1["evidence_refs"] = [
            {
                "fact_id": "f_rev_q1",
                "source_ref": "Q1_Finance_Report",
                "period": "2026-Q1",
                "unit": "M USD",
                "value": 120.0,
            }
        ]
    slide2 = {
        "slide_id": "p02",
        "seq": 2,
        "title": "Execution roadmap focuses on three priorities",
        "pattern_id": "P12_roadmap",
        "core_message": "Three strategic priorities for H2",
        "audience_move": "Approve roadmap",
        "relationships": "sequence",
        "composition": "three_column",
        "visual_carrier": "diagram",
        "out_of_scope": ["Budget breakdown"],
    }
    return {
        "plan_schema_version": "2.0",
        "out_of_scope": ["M&A scenarios"],
        "slides": [slide1, slide2],
    }


def _sample_fact_base(value: float = 120.0) -> dict:
    return {
        "sources": [{"source_ref": "Q1_Finance_Report", "title": "Q1 Financial Report"}],
        "facts": [
            {
                "fact_id": "f_rev_q1",
                "source_ref": "Q1_Finance_Report",
                "period": "2026-Q1",
                "unit": "M USD",
                "value": value,
            }
        ],
    }


class _FakeRenderer(RendererBackend):
    backend_id = "fake_test_renderer"
    fidelity_tier = "test_mock"

    def __init__(self, page_colors: dict[int, tuple[int, int, int]] | None = None):
        self.page_colors = page_colors or {0: (255, 255, 255), 1: (255, 255, 255)}

    def probe(self) -> dict | None:
        return {"backend_id": self.backend_id, "fidelity_tier": self.fidelity_tier}

    def render(self, pptx_path: Path, work_dir: Path, dpi: int = 150, timeout_sec: int = 120) -> list[Path]:
        from pptx import Presentation

        prs = Presentation(str(pptx_path))
        out: list[Path] = []
        for idx in range(len(prs.slides)):
            img = Image.new("RGB", (640, 360), self.page_colors.get(idx, (255, 255, 255)))
            draw = ImageDraw.Draw(img)
            draw.rectangle([20, 20, 120, 80], fill=(15, 23, 42))
            p = work_dir / f"slide-{idx + 1:02d}.png"
            img.save(p, format="PNG")
            out.append(p)
        return out


def _read_prompt_token(rdir: Path) -> str:
    txt = (rdir / "fact_base_review_prompt.txt").read_text(encoding="utf-8")
    for line in txt.splitlines():
        if line.startswith("review_token: "):
            return line.split("review_token: ", 1)[1].strip()
    raise AssertionError("review_token not found in fact_base_review_prompt.txt")


class TestFactBaseGate(unittest.TestCase):
    def test_fact_base_gate_and_invalidation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_res = init_run(ws, "run_facts_01")
            self.assertEqual(init_res["run_schema"], "5.0")
            self.assertEqual(init_res["fact_gate"], "required")
            rdir = run_dir_for(ws, "run_facts_01", create=False)

            # Empty sources/facts rejected unless no_external_facts=True
            with self.assertRaises(EngineError) as ctx:
                save_fact_base(ws, "run_facts_01", {"sources": [], "facts": []})
            self.assertEqual(ctx.exception.code, "INVALID_FACT_BASE")

            # Save valid fact_base (AC-43: review_token NOT returned in tool JSON)
            fb_res = save_fact_base(ws, "run_facts_01", _sample_fact_base(120.0))
            self.assertTrue(fb_res["ok"])
            self.assertFalse(fb_res["confirmed"])
            self.assertNotIn("review_token", fb_res)
            token = _read_prompt_token(rdir)

            # Save plan
            save_plan(ws, "run_facts_01", _v2_plan(with_evidence=True))

            # Unconfirmed fact_base blocks confirm_plan
            with self.assertRaises(EngineError) as ctx2:
                confirm_plan(ws, "run_facts_01")
            self.assertEqual(ctx2.exception.code, "FACT_BASE_NOT_CONFIRMED")

            # Wrong token rejected
            with self.assertRaises(EngineError) as ctx3:
                confirm_fact_base(ws, "run_facts_01", "wrong-token")
            self.assertEqual(ctx3.exception.code, "INVALID_REVIEW_TOKEN")

            # Confirm with valid token
            cfb_res = confirm_fact_base(ws, "run_facts_01", token)
            self.assertTrue(cfb_res["ok"])

            # Mismatched evidence_refs value blocks confirm_plan
            bad_plan = _v2_plan(with_evidence=True)
            bad_plan["slides"][0]["evidence_refs"][0]["value"] = 999.0
            save_plan(ws, "run_facts_01", bad_plan)
            with self.assertRaises(EngineError) as ctx4:
                confirm_plan(ws, "run_facts_01")
            self.assertEqual(ctx4.exception.code, "EVIDENCE_MISMATCH")

            # Matching plan confirms and binds sha256
            save_plan(ws, "run_facts_01", _v2_plan(with_evidence=True))
            cp_res = confirm_plan(ws, "run_facts_01")
            self.assertEqual(cp_res["confirmed_fact_base_sha256"], cfb_res["confirmed_fact_base_sha256"])

            details = get_run_details(ws, "run_facts_01")
            self.assertTrue(details["fact_base_status"]["confirmed"])

            # Modifying fact_base invalidates both fact_base_review and storyline_plan confirmation
            fb2 = save_fact_base(ws, "run_facts_01", _sample_fact_base(125.0))
            self.assertTrue(fb2["invalidated_plan_confirmation"])
            with self.assertRaises(EngineError) as ctx5:
                require_confirmed_plan(rdir)
            self.assertEqual(ctx5.exception.code, "PLAN_NOT_CONFIRMED")

    def test_no_external_facts_and_v4_compat(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_run(ws, "run_v4_compat", fact_gate="legacy_exempt")
            rdir = run_dir_for(ws, "run_v4_compat", create=False)
            plan = _v2_plan(with_evidence=True)
            save_plan(ws, "run_v4_compat", plan)
            # Without fact_base.json, legacy v4 fixture verify_plan_facts returns None and confirm_plan passes
            self.assertIsNone(verify_plan_facts(rdir, plan))
            cp = confirm_plan(ws, "run_v4_compat")
            self.assertTrue(cp["ok"])
            self.assertNotIn("confirmed_fact_base_sha256", cp)

            # With explicit no_external_facts: true
            init_run(ws, "run_no_ext")
            rdir_ne = run_dir_for(ws, "run_no_ext", create=False)
            fb_res = save_fact_base(ws, "run_no_ext", {"no_external_facts": True})
            self.assertNotIn("review_token", fb_res)
            confirm_fact_base(ws, "run_no_ext", _read_prompt_token(rdir_ne))
            plan_no_ext = _v2_plan(with_evidence=False)
            plan_no_ext["slides"] = [plan_no_ext["slides"][1]]
            plan_no_ext["slides"][0]["seq"] = 1
            save_plan(ws, "run_no_ext", plan_no_ext)
            cp2 = confirm_plan(ws, "run_no_ext")
            self.assertTrue(cp2["ok"])
            self.assertIn("confirmed_fact_base_sha256", cp2)


class TestNoOpPatchAndReworkEvidence(unittest.TestCase):
    def _setup_built_run(self, ws: Path, run_id: str) -> tuple[Path, Path, Path]:
        init_run(ws, run_id, fact_gate="legacy_exempt")
        plan = _v2_plan(with_evidence=False)
        plan["slides"][0]["pattern_id"] = "P01_cover_scope_nav"
        plan["slides"][0]["visual_carrier"] = "diagram"
        save_plan(ws, run_id, plan)
        confirm_plan(ws, run_id)

        s1 = ws / "s1.svg"
        s2 = ws / "s2.svg"
        s1.write_text(_valid_svg("Slide 1"), encoding="utf-8")
        s2.write_text(_valid_svg("Slide 2"), encoding="utf-8")
        compile_slide(ws, run_id, "p01", str(s1))
        compile_slide(ws, run_id, "p02", str(s2))
        build_pptx(ws, run_id)
        run_qa_gate(ws, run_id)
        rdir = run_dir_for(ws, run_id, create=False)
        return rdir, s1, s2

    def test_noop_patch_and_idempotency_precedence(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            rdir, s1, s2 = self._setup_built_run(ws, "run_noop")

            # Identical bytes -> NO_OP_PATCH, zero side effects
            with self.assertRaises(EngineError) as ctx:
                apply_review_patch(
                    ws,
                    "run_noop",
                    [{"slide_id": "p01", "svg_path": str(s1)}],
                    caller_op_id="op-1",
                )
            self.assertEqual(ctx.exception.code, "NO_OP_PATCH")
            self.assertEqual(ctx.exception.detail["unchanged_slides"], ["p01"])
            self.assertEqual(load_run_state(rdir)["rework_round"], 0)
            self.assertFalse((rdir / ".review" / "patches").exists() and any((rdir / ".review" / "patches").iterdir()))

            # Duplicate slide_id -> NO_OP_PATCH, zero side effects
            s1_mod = ws / "s1_mod.svg"
            s1_mod.write_text(_valid_svg("Slide 1 Updated"), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_dup:
                apply_review_patch(
                    ws,
                    "run_noop",
                    [
                        {"slide_id": "p01", "svg_path": str(s1_mod)},
                        {"slide_id": "p01", "svg_path": str(s1_mod)},
                    ],
                )
            self.assertEqual(ctx_dup.exception.code, "NO_OP_PATCH")
            self.assertEqual(load_run_state(rdir)["rework_round"], 0)

            # Real patch succeeds with caller_op_id="op-real"
            res = apply_review_patch(
                ws,
                "run_noop",
                [{"slide_id": "p01", "svg_path": str(s1_mod)}],
                caller_op_id="op-real",
            )
            self.assertTrue(res["ok"])
            self.assertEqual(res["rework_round"], 1)

            # Same caller_op_id with different payload -> IDEMPOTENCY_CONFLICT (AC-10)
            with self.assertRaises(EngineError) as ctx_idem:
                apply_review_patch(
                    ws,
                    "run_noop",
                    [{"slide_id": "p01", "svg_path": str(s1)}],
                    caller_op_id="op-real",
                )
            self.assertEqual(ctx_idem.exception.code, "IDEMPOTENCY_CONFLICT")

    def test_render_diff_rework_receipt_and_strict_review_gate(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            rdir, s1, _ = self._setup_built_run(ws, "run_diff")

            renderer = _FakeRenderer({0: (255, 255, 255), 1: (255, 255, 255)})
            register_renderer(renderer)
            try:
                # Initial render
                r1 = render_pptx_preview(None, ws, run_id="run_diff", required=True, backend="fake_test_renderer")
                self.assertEqual(r1["status"], "RENDERED")
                self.assertNotIn("rework_receipt_path", r1)

                # Patch p01 (SVG changed, but fake renderer still renders identical pixels!)
                s1_mod = ws / "s1_mod.svg"
                s1_mod.write_text(_valid_svg("Slide 1 Modified"), encoding="utf-8")
                apply_review_patch(ws, "run_diff", [{"slide_id": "p01", "svg_path": str(s1_mod)}])

                r2 = render_pptx_preview(None, ws, run_id="run_diff", required=True, backend="fake_test_renderer")
                self.assertIn("rework_receipt_path", r2)
                self.assertEqual(r2["rework_receipt"]["status"], "NO_VISUAL_CHANGE")

                # Strict review trying to mark p01 resolved must fail with REVIEW_EVIDENCE_INVALID
                p01_sha = r2["pages"][0]["png_sha256"]
                rep_payload = {
                    "is_isolated": True,
                    "export_sha256": r2["export_sha256"],
                    "render_sha256": r2["render_sha256"],
                    "overall_verdict": "PASS",
                    "fatal_gates": {f"G{i}": "PASS" for i in range(1, 7)},
                    "five_passes": {
                        "pass_1_headline_readthrough": "PASS",
                        "pass_2_title_masked_penetration": "PASS",
                        "pass_3_data_tie_out_audit": "PASS",
                        "pass_4_three_sec_squint_grayscale": "PASS",
                        "pass_5_pdf_flip_6zone_stability": "PASS",
                    },
                    "findings": [
                        {
                            "finding_id": "f1",
                            "page_id": "p01",
                            "category": "layout",
                            "severity": "high",
                            "issue": "Overlap",
                            "decision": "accept",
                            "reason": "Fixed",
                            "status": "resolved",
                            "evidence": f"png sha256 {p01_sha}",
                        }
                    ],
                }
                with self.assertRaises(EngineError) as ctx_rev:
                    save_review_report(ws, "run_diff", rep_payload, strict=True)
                self.assertEqual(ctx_rev.exception.code, "REVIEW_EVIDENCE_INVALID")

                # Now change renderer pixel on page 0 only, apply round 2 patch, and re-render -> PASS
                renderer.page_colors = {0: (245, 248, 255), 1: (255, 255, 255)}
                s1_mod2 = ws / "s1_mod2.svg"
                s1_mod2.write_text(_valid_svg("Slide 1 Modified Round 2"), encoding="utf-8")
                apply_review_patch(ws, "run_diff", [{"slide_id": "p01", "svg_path": str(s1_mod2)}])
                r3 = render_pptx_preview(None, ws, run_id="run_diff", required=True, backend="fake_test_renderer")
                self.assertEqual(r3["rework_receipt"]["status"], "PASS")
                self.assertEqual(r3["rework_receipt"]["changed_pages"], ["p01"])
                self.assertEqual(r3["rework_receipt"]["unexpected_non_target_changes"], [])

                p01_sha3 = r3["pages"][0]["png_sha256"]
                rep_payload["export_sha256"] = r3["export_sha256"]
                rep_payload["render_sha256"] = r3["render_sha256"]
                rep_payload["findings"][0]["evidence"] = f"png sha256 {p01_sha3}"
                saved = save_review_report(ws, "run_diff", rep_payload, strict=True)
                self.assertTrue(saved["ok"])
            finally:
                # Clean up test renderer from registry
                from ppt_expert_engine import render_preview

                render_preview._RENDERER_REGISTRY.pop("fake_test_renderer", None)


class TestCliAndSkillParity(unittest.TestCase):
    def test_cli_subcommands_registered_and_fact_commands_work(self) -> None:
        parser = build_parser()
        for cmd_argv in (
            ["preflight", "--workspace", "."],
            ["confirm-template", "--alias", "t1", "--review-token", "tok"],
            ["reject-template", "--alias", "t1", "--review-token", "tok"],
            ["save-fact-base", "--workspace", ".", "--run-id", "r1", "--fact-base", "{}"],
            ["confirm-fact-base", "--workspace", ".", "--run-id", "r1", "--review-token", "tok"],
        ):
            ns = parser.parse_args(cmd_argv)
            self.assertEqual(ns.command, cmd_argv[0])

        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_run(ws, "run_cli_fb")
            rdir_cli = run_dir_for(ws, "run_cli_fb", create=False)
            fb_json = json.dumps(_sample_fact_base(42.0))
            with mock.patch("builtins.print") as mprint:
                rc = cli_main(["save-fact-base", "--workspace", str(ws), "--run-id", "run_cli_fb", "--fact-base", fb_json])
                self.assertEqual(rc, 0)
                out = json.loads(mprint.call_args[0][0])
                self.assertNotIn("review_token", out)
            token = _read_prompt_token(rdir_cli)
            with mock.patch("builtins.print") as mprint:
                rc2 = cli_main(["confirm-fact-base", "--workspace", str(ws), "--run-id", "run_cli_fb", "--review-token", token])
                self.assertEqual(rc2, 0)
                out2 = json.loads(mprint.call_args[0][0])
                self.assertTrue(out2["ok"])

    def test_skill_md_byte_parity_and_no_retokenize(self) -> None:
        eng = project_root()
        p1 = eng / ".dsh" / "skills" / "ppt-expert" / "SKILL.md"
        p2 = eng / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md"
        p3 = Path.home() / ".dsh" / "skills" / "ppt-expert" / "SKILL.md"

        b1 = p1.read_bytes()
        self.assertEqual(b1, p2.read_bytes())
        if p3.exists():
            self.assertEqual(b1, p3.read_bytes())

        txt = b1.decode("utf-8")
        for forbidden in ("retokenize", "style_contract.json"):
            self.assertNotIn(forbidden, txt)
        for required in ("preflight", "confirm-template", "save-fact-base", "confirm-fact-base"):
            self.assertIn(required, txt)


class TestV5GateScenarios(unittest.TestCase):
    def test_ac36_fact_base_gate_and_v4_compat(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            init_run(ws, "run_ac36")
            rdir = run_dir_for(ws, "run_ac36", create=False)

            fb_res = save_fact_base(ws, "run_ac36", _sample_fact_base(120.0))
            self.assertNotIn("review_token", fb_res)
            save_plan(ws, "run_ac36", _v2_plan(with_evidence=True))
            with self.assertRaises(EngineError) as ctx_unconf:
                confirm_plan(ws, "run_ac36")
            self.assertEqual(ctx_unconf.exception.code, "FACT_BASE_NOT_CONFIRMED")

            confirm_fact_base(ws, "run_ac36", _read_prompt_token(rdir))
            cp = confirm_plan(ws, "run_ac36")
            self.assertIn("confirmed_fact_base_sha256", cp)

            # Tampering fact_base.json breaks sha256 verification
            fb_path = rdir / "fact_base.json"
            fb_doc = json.loads(fb_path.read_text(encoding="utf-8"))
            fb_doc["facts"][0]["value"] = 9999.0
            fb_path.write_text(json.dumps(fb_doc), encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_tamper:
                confirm_plan(ws, "run_ac36")
            self.assertIn(ctx_tamper.exception.code, ("FACT_BASE_NOT_CONFIRMED", "FACT_BASE_CORRUPT"))

            # AC-42: Deleting fact_base.json in a v5 run still blocks confirm_plan and build_pptx
            fb_path.unlink()
            with self.assertRaises(EngineError) as ctx_del:
                confirm_plan(ws, "run_ac36")
            self.assertEqual(ctx_del.exception.code, "FACT_BASE_NOT_CONFIRMED")
            with self.assertRaises(EngineError) as ctx_del_build:
                build_pptx(ws, "run_ac36")
            self.assertEqual(ctx_del_build.exception.code, "FACT_BASE_NOT_CONFIRMED")

            # no_external_facts: true + v4 compat without fact_base.json
            init_run(ws, "run_ac36_noext")
            rdir_ne = run_dir_for(ws, "run_ac36_noext", create=False)
            fb_noext = save_fact_base(ws, "run_ac36_noext", {"no_external_facts": True})
            self.assertNotIn("review_token", fb_noext)
            confirm_fact_base(ws, "run_ac36_noext", _read_prompt_token(rdir_ne))
            p_noext = _v2_plan(with_evidence=False)
            p_noext["slides"] = [p_noext["slides"][1]]
            p_noext["slides"][0]["seq"] = 1
            save_plan(ws, "run_ac36_noext", p_noext)
            self.assertTrue(confirm_plan(ws, "run_ac36_noext")["ok"])

            init_run(ws, "run_ac36_v4", fact_gate="legacy_exempt")
            save_plan(ws, "run_ac36_v4", _v2_plan(with_evidence=True))
            self.assertTrue(confirm_plan(ws, "run_ac36_v4")["ok"])

    def test_ac37_noop_patch_and_render_diff_evidence(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            helper = TestNoOpPatchAndReworkEvidence()
            rdir, s1, _ = helper._setup_built_run(ws, "run_ac37")

            # 1. roundtrip_patch no-op & duplicate slide_number
            unpacked = unpack_roundtrip(ws, "run_ac37")
            rt_s1 = Path(unpacked["slides"][0])
            with self.assertRaises(EngineError) as ctx_rt_noop:
                apply_review_patch(
                    ws,
                    "run_ac37",
                    [{"slide_number": 1, "svg_path": str(rt_s1)}],
                    mode="roundtrip_patch",
                )
            self.assertEqual(ctx_rt_noop.exception.code, "NO_OP_PATCH")
            self.assertEqual(load_run_state(rdir)["rework_round"], 0)

            rt_s1_mod = ws / "rt_s1_mod.svg"
            rt_s1_mod.write_text(rt_s1.read_text(encoding="utf-8") + "\n<!-- modified -->\n", encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_rt_dup:
                apply_review_patch(
                    ws,
                    "run_ac37",
                    [
                        {"slide_number": 1, "svg_path": str(rt_s1_mod)},
                        {"slide_number": 1, "svg_path": str(rt_s1_mod)},
                    ],
                    mode="roundtrip_patch",
                )
            self.assertEqual(ctx_rt_dup.exception.code, "NO_OP_PATCH")

            # 2. unexpected_non_target_changes blocks --strict resolved
            renderer = _FakeRenderer({0: (255, 255, 255), 1: (255, 255, 255)})
            register_renderer(renderer)
            try:
                render_pptx_preview(None, ws, run_id="run_ac37", required=True, backend="fake_test_renderer")
                s1_mod = ws / "s1_mod_ac37.svg"
                s1_mod.write_text(_valid_svg("Slide 1 Modified AC37"), encoding="utf-8")
                apply_review_patch(ws, "run_ac37", [{"slide_id": "p01", "svg_path": str(s1_mod)}])

                # Non-target page p02 changes while target p01 does not -> unexpected_non_target_changes
                renderer.page_colors = {0: (255, 255, 255), 1: (240, 240, 240)}
                r2 = render_pptx_preview(None, ws, run_id="run_ac37", required=True, backend="fake_test_renderer")
                self.assertEqual(r2["rework_receipt"]["unexpected_non_target_changes"], ["p02"])

                p01_sha = r2["pages"][0]["png_sha256"]
                rep_payload = {
                    "is_isolated": True,
                    "export_sha256": r2["export_sha256"],
                    "render_sha256": r2["render_sha256"],
                    "overall_verdict": "PASS",
                    "fatal_gates": {f"G{i}": "PASS" for i in range(1, 7)},
                    "five_passes": {
                        "pass_1_headline_readthrough": "PASS",
                        "pass_2_title_masked_penetration": "PASS",
                        "pass_3_data_tie_out_audit": "PASS",
                        "pass_4_three_sec_squint_grayscale": "PASS",
                        "pass_5_pdf_flip_6zone_stability": "PASS",
                    },
                    "findings": [
                        {
                            "finding_id": "f1",
                            "page_id": "p01",
                            "category": "layout",
                            "severity": "high",
                            "issue": "Overlap",
                            "decision": "accept",
                            "reason": "Fixed",
                            "status": "resolved",
                            "evidence": f"png sha256 {p01_sha}",
                        }
                    ],
                }
                with self.assertRaises(EngineError) as ctx_strict:
                    save_review_report(ws, "run_ac37", rep_payload, strict=True)
                self.assertEqual(ctx_strict.exception.code, "REVIEW_EVIDENCE_INVALID")
            finally:
                from ppt_expert_engine import render_preview

                render_preview._RENDERER_REGISTRY.pop("fake_test_renderer", None)

    def test_ac38_no_retokenize_and_single_ssot(self) -> None:
        eng = project_root()
        p1 = eng / ".dsh" / "skills" / "ppt-expert" / "SKILL.md"
        p2 = eng / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md"
        p3 = Path.home() / ".dsh" / "skills" / "ppt-expert" / "SKILL.md"
        b1 = p1.read_bytes()
        self.assertEqual(b1, p2.read_bytes())
        if p3.exists():
            self.assertEqual(b1, p3.read_bytes())

        txt = b1.decode("utf-8")
        self.assertNotIn("retokenize", txt)
        self.assertNotIn("style_contract.json", txt)

        idx_txt = (eng / "plugins" / "ppt-expert" / "index.js").read_text(encoding="utf-8")
        self.assertNotIn("retokenize", idx_txt)
        for cmd in ("preflight", "confirm-template", "save-fact-base", "confirm-fact-base"):
            self.assertIn(cmd, idx_txt)

    def test_v5_qualitative_threshold_c14n_and_ac41(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ws = Path(tmp)
            # 1. Qualitative + threshold facts & INVALID_JSON on bad float
            init_run(ws, "run_qt")
            rdir_qt = run_dir_for(ws, "run_qt", create=False)
            qt_facts = {
                "sources": [{"source_ref": "Policy_2026", "title": "Policy"}],
                "facts": [
                    {
                        "fact_id": "f_qual",
                        "kind": "qualitative",
                        "source_ref": "Policy_2026",
                        "period": "2026",
                        "allowed_wording": ["Zero-trust mandatory"],
                    },
                    {
                        "fact_id": "f_thresh",
                        "kind": "threshold",
                        "source_ref": "Policy_2026",
                        "period": "2026",
                        "unit": "%",
                        "comparator": "<=",
                        "value": 5.0,
                    },
                ],
            }
            save_fact_base(ws, "run_qt", qt_facts)
            confirm_fact_base(ws, "run_qt", _read_prompt_token(rdir_qt))

            bad_num_plan = _v2_plan(with_evidence=False)
            bad_num_plan["slides"][0]["evidence_refs"] = [
                {
                    "fact_id": "f_thresh",
                    "source_ref": "Policy_2026",
                    "period": "2026",
                    "unit": "%",
                    "comparator": "<=",
                    "value": "not-a-number",
                }
            ]
            with self.assertRaises(EngineError) as ctx_bad_num:
                verify_plan_facts(rdir_qt, bad_num_plan)
            self.assertEqual(ctx_bad_num.exception.code, "INVALID_JSON")

            good_qt_plan = _v2_plan(with_evidence=False)
            good_qt_plan["slides"][0]["evidence_refs"] = [
                {
                    "fact_id": "f_qual",
                    "source_ref": "Policy_2026",
                    "period": "2026",
                    "wording": "Zero-trust mandatory",
                },
                {
                    "fact_id": "f_thresh",
                    "source_ref": "Policy_2026",
                    "period": "2026",
                    "unit": "%",
                    "comparator": "<=",
                    "value": 5.0,
                },
            ]
            save_plan(ws, "run_qt", good_qt_plan)
            self.assertTrue(confirm_plan(ws, "run_qt")["ok"])

            # 2. C14N NO_OP_PATCH + AC-41 render twice / re-compile bypass
            helper = TestNoOpPatchAndReworkEvidence()
            rdir_41, s1, _ = helper._setup_built_run(ws, "run_ac41")
            c14n_svg = ws / "s1_c14n.svg"
            c14n_svg.write_text(s1.read_text(encoding="utf-8") + "\n<!-- comment only -->\n", encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_c14n:
                apply_review_patch(ws, "run_ac41", [{"slide_id": "p01", "svg_path": str(c14n_svg)}])
            self.assertEqual(ctx_c14n.exception.code, "NO_OP_PATCH")

            renderer = _FakeRenderer({0: (255, 255, 255), 1: (255, 255, 255)})
            register_renderer(renderer)
            try:
                r_first = render_pptx_preview(None, ws, run_id="run_ac41", required=True, backend="fake_test_renderer")
                ev_sha = r_first["pages"][0]["png_sha256"]
                # Render a second time without changing pixels -> AC-41 must still block resolved!
                r_second = render_pptx_preview(None, ws, run_id="run_ac41", required=True, backend="fake_test_renderer")
                rep_ac41 = {
                    "is_isolated": True,
                    "export_sha256": r_second["export_sha256"],
                    "render_sha256": r_second["render_sha256"],
                    "overall_verdict": "PASS",
                    "fatal_gates": {f"G{i}": "PASS" for i in range(1, 7)},
                    "five_passes": {
                        "pass_1_headline_readthrough": "PASS",
                        "pass_2_title_masked_penetration": "PASS",
                        "pass_3_data_tie_out_audit": "PASS",
                        "pass_4_three_sec_squint_grayscale": "PASS",
                        "pass_5_pdf_flip_6zone_stability": "PASS",
                    },
                    "findings": [
                        {
                            "finding_id": "f_ac41",
                            "page_id": "p01",
                            "category": "layout",
                            "severity": "high",
                            "issue": "Overlap",
                            "decision": "accept",
                            "reason": "Fixed",
                            "status": "resolved",
                            "evidence_png_sha256": ev_sha,
                            "evidence": f"png sha256 {r_second['pages'][0]['png_sha256']}",
                        }
                    ],
                }
                with self.assertRaises(EngineError) as ctx_ac41:
                    save_review_report(ws, "run_ac41", rep_ac41, strict=True)
                self.assertEqual(ctx_ac41.exception.code, "REVIEW_EVIDENCE_INVALID")
            finally:
                from ppt_expert_engine import render_preview

                render_preview._RENDERER_REGISTRY.pop("fake_test_renderer", None)


if __name__ == "__main__":
    unittest.main()
