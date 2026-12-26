"""V7.1 adversarial & boundary test suite covering AC-63..AC-70.

Tests are domain-agnostic (covering engineering, finance, product, and bilingual ZH/EN
scenarios) and assert positive paths, highest-risk bypass negatives, and zero-side-effect
/ backward-compatibility invariants.
"""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from pathlib import Path
from unittest import mock

import pytest
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine.brief import get_brief_schema_descriptor
from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.compiler import build_pptx
from ppt_expert_engine.delivery import evaluate_delivery_gate
from ppt_expert_engine.distill_catalog import build_catalog, verify_coverage
from ppt_expert_engine.distill_geometry import check_entry_budget
from ppt_expert_engine.distill_index import preflight_source
from ppt_expert_engine.distill_preview import evaluate_m1_gate
from ppt_expert_engine.distill_tracks import _shape_level_editable
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.facts import (
    canonical_fact_base_sha256,
    confirm_fact_base,
    save_fact_base,
)
from ppt_expert_engine.qa_lint import lint_post_pptx, lint_pre_svgs
from ppt_expert_engine.recheck import recheck_deck
from ppt_expert_engine.render_preview import (
    PowerPointComRenderer,
    _select_owned_powerpnt_pids,
    render_pptx_preview,
    resolve_renderer,
)
from ppt_expert_engine.runtime_paths import find_pdftoppm, find_soffice
from ppt_expert_engine.workflow import (
    compile_slide,
    confirm_plan,
    get_slide_brief,
    init_run,
    save_plan,
)

REPO_ROOT = Path(__file__).resolve().parent.parent


def _read_review_token(rdir: Path) -> str:
    txt = (rdir / "fact_base_review_prompt.txt").read_text(encoding="utf-8")
    m = re.search(r"review_token:\s*(\S+)", txt)
    assert m, "review_token missing from prompt file"
    return m.group(1)


def _sample_brief(*, required_claims: list[dict] | None = None, banned: list[str] | None = None) -> dict:
    return {
        "deck_purpose": "decision",
        "language": "zh-CN",
        "core_thesis": "Adopt modular architecture to cut release cycle time by 40%.",
        "audience": {
            "primary": "VP of Engineering",
            "decision_needed": "Approve Q2 migration budget and phased rollout.",
            "knowledge_level": "executive",
        },
        "scope": {
            "in_scope": ["Core service split", "Q2 rollout milestones"],
            "out_of_scope": ["Legacy billing rewrite", "Vendor procurement"],
            "success_criteria": ["Clear migration boundary", "Zero downtime cutover"],
        },
        "tone": {"preset": "consulting-async", "samples": []},
        "required_claims": required_claims or [],
        "constraints": {"banned_phrases": banned or []},
        "glossary_packs": ["core-eng-2026"],
        "extensions": {"ui.section": {"layout": "compact"}},
    }


def _make_slide_entry(
    sid: str,
    seq: int,
    title: str,
    *,
    arc_id: str | None = None,
    story_role: str | None = None,
    fact_refs: list | None = None,
    claim_refs: list[str] | None = None,
    required_bindings: list[dict] | None = None,
    visual_carrier: str = "diagram",
) -> dict:
    entry: dict = {
        "slide_id": sid,
        "seq": seq,
        "title": title,
        "pattern_id": "P14_concept_mechanism",
        "core_message": f"Core message for {sid}",
        "audience_move": "Align on next step",
        "relationships": "cause_effect",
        "composition": "two_column",
        "visual_carrier": visual_carrier,
        "out_of_scope": ["Legacy billing rewrite"],
    }
    if arc_id:
        entry["arc_id"] = arc_id
    if story_role:
        entry["story_role"] = story_role
    if fact_refs is not None:
        entry["fact_refs"] = fact_refs
    if claim_refs is not None:
        entry["claim_refs"] = claim_refs
    if required_bindings is not None:
        entry["required_bindings"] = required_bindings
    return entry


def _minimal_svg(body: str, width: int = 1280, height: int = 720) -> str:
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" '
        f'width="{width}" height="{height}">\n{body}\n</svg>\n'
    )


class TestAC63VisibleBindingAndMixedFieldSort:
    def test_ac63_boundary_negation_empty_and_mixed_field_sort(self, tmp_path: Path):
        ws = tmp_path / "ws"
        ws.mkdir()
        init_run(ws, "r63", brief_gate="optional")
        rdir = ws / ".ppt-expert" / "runs" / "r63"
        fb = {
            "sources": ["Q2 Finance Report"],
            "facts": [
                {
                    "fact_id": "f_pct",
                    "kind": "quantitative",
                    "source_ref": "Q2 Finance Report",
                    "period": "2026-Q2",
                    "value": 10,
                    "unit": "%",
                },
                {
                    "fact_id": "f_time",
                    "kind": "timing",
                    "source_ref": "Architecture Spec",
                    "system": "AuditWorker",
                    "trigger": "after checkout",
                    "confidence": "high",
                },
                {
                    "fact_id": "f_zh",
                    "kind": "timing",
                    "source_ref": "Ops Spec",
                    "system": "SyncEngine",
                    "trigger": "批处理完成后",
                    "confidence": "high",
                },
            ],
        }
        save_fact_base(ws, "r63", fb)
        confirm_fact_base(ws, "r63", _read_review_token(rdir))
        contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))

        def _lint_one(name: str, body: str) -> dict:
            pdir = rdir / "pages" / name
            pdir.mkdir(parents=True, exist_ok=True)
            sp = pdir / "slide.svg"
            sp.write_text(_minimal_svg(body), encoding="utf-8")
            return lint_pre_svgs([sp], contract, run_vendor_checker=False, require_6zones=False)

        # Positive: exact numeric boundary + clean timing text
        res_ok = _lint_one(
            "s_ok",
            '<text x="40" y="100" data-fact-id="f_pct" data-fact-value="10%">同比提升 10%</text>'
            '<text x="40" y="160" data-fact-id="f_zh" data-fact-field="trigger" data-fact-value="批处理完成后">系统在批处理完成后运行</text>',
        )
        assert res_ok["ok"] is True

        # Negatives: 110%, 10.5%, reverse substring '1', ZH/EN negation, empty text
        for bad_name, bad_body in [
            ("s_110", '<text x="40" y="100" data-fact-id="f_pct" data-fact-value="10%">增长 110%</text>'),
            ("s_105", '<text x="40" y="100" data-fact-id="f_pct" data-fact-value="10%">增长 10.5%</text>'),
            ("s_rev", '<text x="40" y="100" data-fact-id="f_pct" data-fact-value="10%">1</text>'),
            ("s_zh_neg", '<text x="40" y="100" data-fact-id="f_zh" data-fact-field="trigger" data-fact-value="批处理完成后">并非批处理完成后</text>'),
            ("s_en_neg", '<text x="40" y="100" data-fact-id="f_time" data-fact-field="trigger" data-fact-value="after checkout">not after checkout</text>'),
            ("s_empty", '<text x="40" y="100" data-fact-id="f_zh" data-fact-value="批处理完成后"></text>'),
        ]:
            res = _lint_one(bad_name, bad_body)
            assert res["ok"] is False, f"{bad_name} should fail"
            assert any(f["rule_id"] == "FACT_BINDING_TEXT_MISMATCH" for f in res["findings"]), bad_name

        # Mixed field / no-field bindings across two pages must not raise TypeError
        p1 = rdir / "pages" / "s_mix1" / "slide.svg"
        p2 = rdir / "pages" / "s_mix2" / "slide.svg"
        p1.parent.mkdir(parents=True, exist_ok=True)
        p2.parent.mkdir(parents=True, exist_ok=True)
        p1.write_text(
            _minimal_svg('<text x="40" y="100" data-fact-id="f_zh" data-fact-value="批处理完成后">批处理完成后</text>'),
            encoding="utf-8",
        )
        p2.write_text(
            _minimal_svg('<text x="40" y="100" data-fact-id="f_zh" data-fact-field="trigger" data-fact-value="批处理完成后">批处理完成后</text>'),
            encoding="utf-8",
        )
        res_mix = lint_pre_svgs([p1, p2], contract, run_vendor_checker=False, require_6zones=False)
        assert res_mix["ok"] is True


class TestAC64FullPipelineBannedWording:
    def test_ac64_plan_svg_pptx_banned_wording_and_out_of_scope_exemption(self, tmp_path: Path):
        ws = tmp_path / "ws"
        ws.mkdir()
        init_run(ws, "r64", brief_gate="required")
        rdir = ws / ".ppt-expert" / "runs" / "r64"
        fb = {
            "no_external_facts": True,
            "brief": _sample_brief(banned=["LegacyFoo"]),
            "sources": [],
            "facts": [
                {
                    "fact_id": "ent_1",
                    "kind": "entity",
                    "source_ref": "brief_alignment",
                    "term": "OrderHub",
                    "refers_to": "Central order routing service",
                    "entity_kind": "system",
                    "never": ["手工旧系统"],
                    "confidence": "high",
                }
            ],
        }
        save_fact_base(ws, "r64", fb)
        confirm_fact_base(ws, "r64", _read_review_token(rdir))
        contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))

        # Positive: banned phrase mentioned ONLY inside out_of_scope is exempt
        good_plan = {
            "plan_schema_version": "2.0",
            "out_of_scope": ["不包含手工旧系统与 LegacyFoo 历史模块"],
            "slides": [_make_slide_entry("s01", 1, "OrderHub 统一路由架构")],
        }
        save_plan(ws, "r64", good_plan)
        plan_bytes_before = (rdir / "storyline_plan.json").read_bytes()

        # Negative 1: Plan audience-facing title uses full-width / case variant banned phrase -> blocked & zero overwrite
        bad_plan = {
            "plan_schema_version": "2.0",
            "out_of_scope": ["Other"],
            "slides": [_make_slide_entry("s01", 1, "升级 ｌｅｇａｃｙｆｏｏ 架构")],
        }
        with pytest.raises(EngineError) as exc_info:
            save_plan(ws, "r64", bad_plan)
        assert exc_info.value.code == "BANNED_WORDING"
        assert (rdir / "storyline_plan.json").read_bytes() == plan_bytes_before

        # Negative 2: SVG visible split <tspan> uses banned phrase -> blocked by lint_pre_svgs
        svg_dir = rdir / "pages" / "s01"
        svg_dir.mkdir(parents=True, exist_ok=True)
        svg_p = svg_dir / "slide.svg"
        svg_p.write_text(
            _minimal_svg('<text x="40" y="100">接入<tspan font-weight="bold">手工</tspan>旧系统数据</text>'),
            encoding="utf-8",
        )
        res_svg = lint_pre_svgs([svg_p], contract, run_vendor_checker=False, require_6zones=False)
        assert res_svg["ok"] is False
        assert any(f["rule_id"] == "BANNED_WORDING" for f in res_svg["findings"])

        # Negative 3: Human-edited PPTX split runs (<a:r><a:t>Legacy</a:t></a:r><a:r><a:t>Foo</a:t></a:r>) -> blocked
        edited_pptx = ws / "edited.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tbl = slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(4), Inches(1)).table
        p_cell = tbl.cell(0, 0).text_frame.paragraphs[0]
        r1 = p_cell.add_run()
        r1.text = "Migrated from Leg"
        r2 = p_cell.add_run()
        r2.text = "acyFoo"
        prs.save(str(edited_pptx))

        state_before = (rdir / "run_state.json").read_bytes()
        fb_doc = json.loads((rdir / "fact_base.json").read_text(encoding="utf-8"))
        post_res = lint_post_pptx(edited_pptx, fact_doc=fb_doc)
        assert any(f["rule_id"] == "BANNED_WORDING" for f in post_res["findings"])

        rc_res = recheck_deck(ws, "r64", edited_pptx)
        assert rc_res["recheck_verdict"] == "ISSUES_FOUND"
        assert (rdir / "run_state.json").read_bytes() == state_before


class TestAC65LayoutBackgroundLineAndRecheckSafe:
    def test_ac65_background_rect_line_path_and_recheck_single_interval(self, tmp_path: Path):
        ws = tmp_path / "ws"
        ws.mkdir()
        init_run(ws, "r65", brief_gate="optional")
        rdir = ws / ".ppt-expert" / "runs" / "r65"
        contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))

        # Full-canvas white background <rect> MUST NOT mask a 350px vertical void,
        # and <line y1="500" y2="500"/> with text only at y=40 MUST trigger orphan conclusion line.
        svg_p = rdir / "pages" / "s01" / "slide.svg"
        svg_p.parent.mkdir(parents=True, exist_ok=True)
        svg_p.write_text(
            _minimal_svg(
                '<defs><rect x="0" y="0" width="1280" height="720"/></defs>'
                '<rect x="0" y="0" width="1280" height="720" fill="#ffffff"/>'
                '<text x="40" y="50">Top Header</text>'
                '<line data-role="conclusion_line" x1="40" y1="500" x2="1200" y2="500" stroke="#000"/>'
                '<path data-role="conclusion_path" d="M 40 600 L 1200 600" stroke="#000"/>'
                '<text x="40" y="602">Matched conclusion text</text>'
            ),
            encoding="utf-8",
        )
        res = lint_pre_svgs([svg_p], contract, run_vendor_checker=False, require_6zones=False)
        rule_ids = [f["rule_id"] for f in res["findings"]]
        assert "LAYOUT_VERTICAL_VOID" in rule_ids
        assert rule_ids.count("LAYOUT_ORPHAN_CONCLUSION_LINE") == 1

        # Recheck with overlapping shapes merging into 1 interval must not raise ValueError
        pptx_p = ws / "overlap.pptx"
        prs = Presentation()
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        for i, color in enumerate([(10, 20, 30), (200, 10, 10), (10, 20, 30)]):
            tb = sl.shapes.add_textbox(Inches(1 + i * 2), Inches(1), Inches(1.5), Inches(2))
            tb.text_frame.text = f"Box {i}"
            tb.fill.solid()
            from pptx.dml.color import RGBColor

            tb.fill.fore_color.rgb = RGBColor(*color)
        prs.save(str(pptx_p))
        state_before = (rdir / "run_state.json").read_bytes()
        rc = recheck_deck(ws, "r65", pptx_p)
        report = json.loads(Path(rc["recheck_report"]).read_text(encoding="utf-8"))
        assert not any(f.get("rule_id") == "LAYOUT_STRUCTURAL_PARSE" for f in report["layout_findings"])
        assert any(f.get("rule_id") == "LAYOUT_SIBLING_STYLE_DRIFT" for f in report["layout_findings"])
        assert (rdir / "run_state.json").read_bytes() == state_before


class TestAC66DistillUniquenessSlidePartAndRouting:
    def test_ac66_unique_expression_id_3d_chart_slide_part_and_routing(self, tmp_path: Path):
        # 1. Two slides with identical geometry but different text split into 2 unique expression_ids
        base_page = {
            "page_id": "p01",
            "page_number": 1,
            "slide_part": "ppt/slides/slide1.xml",
            "layout_id": "lay_1",
            "hidden": False,
            "shape_count": 3,
            "shape_counts": {"text": 2},
            "objects": [
                {"category": "text", "bbox": [100, 80, 1000, 120], "role": "title", "text_char_count": 15},
                {"category": "text", "bbox": [100, 260, 1000, 300], "role": "body", "text_char_count": 25},
            ],
            "text_char_count": 30,
            "text_boxes": [{"x": 0.1, "y": 0.1, "w": 0.8, "h": 0.2}],
            "geometry_signature": "abcd1234abcd1234",
            "geometry_boxes": [{"x": 0.1, "y": 0.1, "w": 0.8, "h": 0.2}],
            "primary_visual_carrier": "text_blocks",
            "chart_or_table_subtype": "none",
            "content_region_topology": "single_column",
            "role_position_key": "title_top",
            "text_signature": "alpha_content_hash",
            "content_fingerprint": "fp_alpha_0001",
            "placeholder_roles": ["title", "body"],
        }
        p2 = {**base_page, "page_id": "p02", "page_number": 2, "slide_part": "ppt/slides/slide2.xml", "text_signature": "beta_content_hash", "content_fingerprint": "fp_beta_0002"}
        page_index = {"schema_version": "6.0", "pages": [base_page, p2]}
        triage = {"path": "C", "reasons": []}
        catalog = build_catalog(page_index, triage)
        eids = [m["expression_id"] for m in catalog["expression_modes"]]
        assert len(eids) == 2 and len(set(eids)) == 2

        # Duplicate expression_id must be rejected by verify_coverage
        dup_catalog = json.loads(json.dumps(catalog))
        dup_catalog["expression_modes"][1]["expression_id"] = dup_catalog["expression_modes"][0]["expression_id"]
        with pytest.raises(EngineError) as exc_dup:
            verify_coverage(dup_catalog)
        assert exc_dup.value.code == "EXPRESSION_COVERAGE_INCOMPLETE"

        # 2. evaluate_m1_gate: info VARIANT_SCARCITY is green; legacy warning without severity stays yellow
        assert evaluate_m1_gate(catalog)["status"] in {"green", "yellow"}
        info_only_cat = {**catalog, "warnings": [{"code": "VARIANT_SCARCITY", "severity": "info", "expression_id": eids[0]}]}
        assert evaluate_m1_gate(info_only_cat)["status"] == "green"
        legacy_warn_cat = {**catalog, "warnings": [{"code": "VARIANT_SCARCITY", "expression_id": eids[0]}]}
        assert evaluate_m1_gate(legacy_warn_cat)["status"] == "yellow"

        # 3. slide_part + ppt/charts/*.xml 3D chart detection (immune to hidden-slide index shift)
        chart_pptx = tmp_path / "hidden_and_3d.pptx"
        with zipfile.ZipFile(chart_pptx, "w") as zf:
            zf.writestr("ppt/slides/slide2.xml", "<p:sld xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main'/>")
            zf.writestr(
                "ppt/slides/_rels/slide2.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>'
                "</Relationships>",
            )
            zf.writestr("ppt/charts/chart1.xml", "<c:chartSpace xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:bar3DChart/></c:chartSpace>")
        assert _shape_level_editable(chart_pptx, 99, slide_part="ppt/slides/slide2.xml") is False

        # 4. Routing suggestion includes --entry case-deck --v6, and preflight_source reports dual dimensions
        with pytest.raises(EngineError) as exc_route:
            check_entry_budget("standard", 1024 * 1024, 25, 1, 5)
        assert exc_route.value.code == "SOURCE_BUDGET_EXCEEDED"
        assert "--entry case-deck --v6" in exc_route.value.detail.get("suggested_command", "")

        big_deck = tmp_path / "over_both.pptx"
        prs_big = Presentation()
        prs_big.slide_width = Inches(13.333)
        prs_big.slide_height = Inches(7.5)
        for _ in range(21):
            prs_big.slides.add_slide(prs_big.slide_layouts[6])
        prs_big.save(str(big_deck))
        with mock.patch("ppt_expert_engine.distill_index.MAX_SOURCE_BYTES", 1024):
            with mock.patch("ppt_expert_engine.distill_geometry.STANDARD_POLICY", mock.MagicMock(entry="standard", max_bytes=1024, max_slides=20, max_masters=4, max_raw_layouts=64, min_slides=1, warn_slide_threshold=16)):
                with pytest.raises(EngineError) as exc_dual:
                    preflight_source(big_deck, "dual-dim", entry="standard", check_vendor=False, allowed_roots=[tmp_path])
                assert exc_dual.value.code == "SOURCE_BUDGET_EXCEEDED"
                dims = {d["dimension"] for d in exc_dual.value.detail.get("exceeded_dimensions", [])}
                assert {"file_size_bytes", "slide_count"} <= dims


class TestAC67ComIsolationOfflineAndLocaleAudit:
    def test_ac67_com_isolation_preflight_exit_deps_and_locale_audit(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
        # 1. auto skips experimental COM backend
        com = PowerPointComRenderer()
        with mock.patch.object(com, "probe", return_value={"backend_id": "powerpoint_com", "experimental": True}):
            with mock.patch("ppt_expert_engine.render_preview.LibreOfficeRenderer.probe", return_value=None):
                with mock.patch("ppt_expert_engine.render_preview._RENDERER_REGISTRY", {"powerpoint_com": com}):
                    assert resolve_renderer("auto") is None
                    assert resolve_renderer("powerpoint_com") is com

        # 2. PID cleanup refuses when snapshot failed (None) or ambiguous
        assert _select_owned_powerpnt_pids(None, {"123"}) == set()
        assert _select_owned_powerpnt_pids({"100"}, None) == set()
        assert _select_owned_powerpnt_pids({"100"}, {"100", "200", "300"}) == set()
        assert _select_owned_powerpnt_pids({"100"}, {"100", "200", "300"}, com_pid="200") == {"200"}

        # 3. Unified renderer discovery via env vars
        fake_soffice = tmp_path / "soffice"
        fake_ppm = tmp_path / "pdftoppm"
        fake_soffice.write_text("#!/bin/sh\n", encoding="utf-8")
        fake_ppm.write_text("#!/bin/sh\n", encoding="utf-8")
        monkeypatch.setenv("PPT_EXPERT_SOFFICE", str(fake_soffice))
        monkeypatch.setenv("PPT_EXPERT_PDFTOPPM", str(fake_ppm))
        assert find_soffice() == str(fake_soffice)
        assert find_pdftoppm() == str(fake_ppm)

        # 4. preflight CLI returns exit code 1 when ok=False
        with mock.patch("ppt_expert_engine.preflight.run_preflight", return_value={"ok": False, "blocking_errors": [{"check": "renderer"}]}):
            rc = cli_main(["preflight", "--workspace", str(tmp_path)])
            assert rc == 1

        # 5. use_offline.ps1 no longer writes User-level PYTHONPATH
        ps1_text = (REPO_ROOT / "scripts" / "use_offline.ps1").read_text(encoding="utf-8")
        assert 'SetEnvironmentVariable("PYTHONPATH"' not in ps1_text

        # 6. runtime.js auto-mounts <engineRoot>/.deps
        fake_eng = tmp_path / "eng"
        (fake_eng / "ppt_expert_engine").mkdir(parents=True)
        (fake_eng / ".deps").mkdir()
        node_code = (
            f"import {{ buildRuntimeEnv }} from 'file://{REPO_ROOT / 'plugins/ppt-expert/runtime.js'}';"
            f"const env = buildRuntimeEnv({{ PPT_EXPERT_ENGINE_ROOT: {json.dumps(str(fake_eng))} }});"
            "console.log(env.PYTHONPATH);"
        )
        proc = subprocess.run(["node", "--input-type=module", "-e", node_code], capture_output=True, text=True, check=True)
        assert str(fake_eng / ".deps") in proc.stdout

        # 7. delivery-gate rejects experimental render report at the render_report stage (QA_READY)
        from ppt_expert_engine.security import canonical_sha256, file_sha256

        ws = tmp_path / "ws_deliv"
        ws.mkdir()
        init_run(ws, "r67", brief_gate="optional")
        rdir = ws / ".ppt-expert" / "runs" / "r67"
        fake_pptx = rdir / "exports" / "r67.pptx"
        Presentation().save(str(fake_pptx))
        exp_sha = file_sha256(fake_pptx)
        state = json.loads((rdir / "run_state.json").read_text(encoding="utf-8"))
        bm = {
            "revision": state["revision"],
            "contract_sha256": state["contract_sha256"],
            "export_path": str(fake_pptx),
            "export_sha256": exp_sha,
            "stale": False,
        }
        (rdir / "build_manifest.json").write_text(json.dumps(bm), encoding="utf-8")
        state["last_build_manifest_sha256"] = canonical_sha256(bm)
        state["qa_passed"] = True
        state["export_pptx"] = str(fake_pptx)
        (rdir / "run_state.json").write_text(json.dumps(state), encoding="utf-8")
        (rdir / "qa_report.json").write_text(
            json.dumps({"status": "PASS", "stale": False, "export_sha256": exp_sha}),
            encoding="utf-8",
        )
        (rdir / "render_report.json").write_text(
            json.dumps(
                {
                    "status": "RENDERED",
                    "revision": state["revision"],
                    "export_sha256": exp_sha,
                    "render_sha256": "abc123",
                    "delivery_eligible": True,
                    "experimental": True,
                    "backend_id": "powerpoint_com",
                }
            ),
            encoding="utf-8",
        )
        gate = evaluate_delivery_gate(ws, "r67")
        assert gate["delivery_decision"] == "UNVERIFIED"
        assert gate["evidence_milestone"] == "QA_READY"
        assert any("experimental" in r.lower() for r in gate["reasons"])

        # 8. run_gate._run_offline_deps_audit fails if a bundle omits locale/zh.json
        sys.path.insert(0, str(REPO_ROOT / "scripts"))
        import run_gate as rg

        fake_root = tmp_path / "gate_repo"
        (fake_root / "ppt_expert_engine").mkdir(parents=True)
        (fake_root / "plugins" / "ppt-expert" / "locale").mkdir(parents=True)
        (fake_root / "plugins" / "ppt-expert" / "locale" / "zh.json").write_text('{"a":1}', encoding="utf-8")
        (fake_root / "dist").mkdir()
        tgz_p = fake_root / "dist" / "local-ppt-expert-full-0.1.0.tgz"
        with tarfile.open(tgz_p, "w:gz") as tf:
            dummy = tmp_path / "dummy.txt"
            dummy.write_text("x", encoding="utf-8")
            tf.add(dummy, arcname="package/dummy.txt")
        with mock.patch("subprocess.run", return_value=mock.MagicMock(returncode=0, stdout="", stderr="")):
            audit_step, audit_out = rg._run_offline_deps_audit(fake_root)
        assert audit_step["status"] == "FAIL"
        assert "package/locale/zh.json" in audit_out


class TestAC68UniversalBriefAndAlignmentCard:
    def test_ac68_universal_brief_hash_compat_and_card_tamper_guard(self, tmp_path: Path):
        # Schema descriptor for V2 UI extensibility
        desc = get_brief_schema_descriptor()
        assert desc["brief_schema_version"] == "1.0"
        assert any(f["name"] == "core_thesis" and f["required"] for f in desc["fields"])

        # Backward-compat hash: empty/absent brief produces identical SHA-256
        legacy_fb = {"schema_version": "1.0", "no_external_facts": True, "sources": [], "facts": []}
        assert canonical_fact_base_sha256(legacy_fb) == canonical_fact_base_sha256({**legacy_fb, "brief": {}})

        # run_schema=7.1 requires brief
        ws = tmp_path / "ws"
        ws.mkdir()
        init_run(ws, "r68", brief_gate="required")
        rdir = ws / ".ppt-expert" / "runs" / "r68"
        with pytest.raises(EngineError) as exc_req:
            save_fact_base(ws, "r68", legacy_fb)
        assert exc_req.value.code == "BRIEF_REQUIRED"
        assert not (rdir / "fact_base.json").exists()

        # Valid universal brief with 0 tone samples succeeds & generates alignment card
        fb_with_brief = {
            "no_external_facts": True,
            "brief": _sample_brief(),
            "sources": [],
            "facts": [
                {
                    "fact_id": "ent_svc",
                    "kind": "entity",
                    "source_ref": "brief_alignment",
                    "term": "OrderHub",
                    "aliases": ["OH"],
                    "refers_to": "Core order routing service",
                    "entity_kind": "system",
                    "confidence": "high",
                }
            ],
        }
        res_save = save_fact_base(ws, "r68", fb_with_brief)
        assert "review_token" not in json.dumps(res_save)
        card_path = Path(res_save["alignment_card_path"])
        assert card_path.is_file()
        assert "Adopt modular architecture" in card_path.read_text(encoding="utf-8")

        token = _read_review_token(rdir)
        state_before = (rdir / "run_state.json").read_bytes()

        # Tampering alignment card -> ALIGNMENT_CARD_DRIFT (zero writes)
        orig_card = card_path.read_bytes()
        card_path.write_bytes(orig_card + b" ")
        with pytest.raises(EngineError) as exc_drift:
            confirm_fact_base(ws, "r68", token)
        assert exc_drift.value.code == "ALIGNMENT_CARD_DRIFT"
        assert not (rdir / "fact_base_review.json").exists()
        assert (rdir / "run_state.json").read_bytes() == state_before
        card_path.write_bytes(orig_card)

        # Wrong --expected-sha256 -> FACT_BASE_SHA_MISMATCH (zero writes)
        with pytest.raises(EngineError) as exc_sha:
            confirm_fact_base(ws, "r68", token, expected_sha256="000000000000")
        assert exc_sha.value.code == "FACT_BASE_SHA_MISMATCH"
        assert not (rdir / "fact_base_review.json").exists()

        # Valid prefix confirm succeeds
        res_conf = confirm_fact_base(ws, "r68", token, expected_sha256=res_save["fact_base_sha256"][:16])
        assert res_conf["ok"] is True
        assert res_conf["confirmed_alignment_card_sha256"] == res_save["alignment_card_sha256"]


class TestAC69SemanticPlanAndRequiredBindings:
    def test_ac69_shift_left_refs_must_claims_and_required_bindings(self, tmp_path: Path):
        ws = tmp_path / "ws"
        ws.mkdir()
        init_run(ws, "r69", brief_gate="required")
        rdir = ws / ".ppt-expert" / "runs" / "r69"
        fb = {
            "sources": ["Ops Report"],
            "brief": _sample_brief(
                required_claims=[
                    {"claim_id": "c_cutover", "statement": "Cutover runs after nightly sync", "fact_refs": ["t1"], "priority": "must"}
                ]
            ),
            "facts": [
                {
                    "fact_id": "t1",
                    "kind": "timing",
                    "source_ref": "Ops Report",
                    "system": "CutoverJob",
                    "trigger": "after nightly sync",
                    "confidence": "high",
                }
            ],
        }
        res_fb = save_fact_base(ws, "r69", fb)
        confirm_fact_base(ws, "r69", _read_review_token(rdir))
        contract = json.loads((rdir / "design_contract.json").read_text(encoding="utf-8"))

        # Unknown fact_id rejected at save-plan (zero writes)
        bad_ref_plan = {
            "plan_schema_version": "2.0",
            "out_of_scope": ["Legacy billing rewrite"],
            "storyline_arc": [{"arc_id": "a1", "title": "Rollout", "role": "plan", "summary": "Cutover steps"}],
            "slides": [_make_slide_entry("s01", 1, "Cutover Plan", arc_id="a1", fact_refs=["unknown_fid"], claim_refs=["c_cutover"])],
        }
        with pytest.raises(EngineError) as exc_ref:
            save_plan(ws, "r69", bad_ref_plan)
        assert exc_ref.value.code == "UNKNOWN_SEMANTIC_REF"
        assert not (rdir / "storyline_plan.json").exists()

        # Uncovered must-priority claim rejected at save-plan
        uncovered_plan = {
            "plan_schema_version": "2.0",
            "out_of_scope": ["Legacy billing rewrite"],
            "storyline_arc": [{"arc_id": "a1", "title": "Rollout", "role": "plan", "summary": "Cutover steps"}],
            "slides": [_make_slide_entry("s01", 1, "Cutover Plan", arc_id="a1")],
        }
        with pytest.raises(EngineError) as exc_claim:
            save_plan(ws, "r69", uncovered_plan)
        assert exc_claim.value.code == "REQUIRED_CLAIM_UNCOVERED"

        # Valid plan with required_bindings succeeds
        good_plan = {
            "plan_schema_version": "2.0",
            "brief_ref": {"fact_base_sha256": res_fb["fact_base_sha256"], "brief_schema_version": "1.0"},
            "out_of_scope": ["Legacy billing rewrite"],
            "storyline_arc": [{"arc_id": "a1", "title": "Rollout", "role": "plan", "summary": "Cutover steps"}],
            "slides": [
                _make_slide_entry(
                    "s01",
                    1,
                    "Cutover executes after nightly sync",
                    arc_id="a1",
                    story_role="plan",
                    fact_refs=["t1"],
                    claim_refs=["c_cutover"],
                    required_bindings=[{"fact_id": "t1", "field": "trigger"}],
                )
            ],
        }
        save_plan(ws, "r69", good_plan)
        confirm_plan(ws, "r69")

        # SVG missing required_bindings -> REQUIRED_BINDING_MISSING (both pages/ and staged 01_s01.svg)
        svg_p = rdir / "pages" / "s01" / "slide.svg"
        svg_p.parent.mkdir(parents=True, exist_ok=True)
        svg_p.write_text(_minimal_svg('<text x="40" y="100">No bindings here</text>'), encoding="utf-8")
        res_missing = lint_pre_svgs([svg_p], contract, run_vendor_checker=False, require_6zones=False)
        assert res_missing["ok"] is False
        assert any(f["rule_id"] == "REQUIRED_BINDING_MISSING" for f in res_missing["findings"])

        staged_p = rdir / ".build_staging.test" / "svg_output" / "01_s01.svg"
        staged_p.parent.mkdir(parents=True, exist_ok=True)
        staged_p.write_text(_minimal_svg('<text x="40" y="100">No bindings staged</text>'), encoding="utf-8")
        res_staged = lint_pre_svgs([staged_p], contract, run_vendor_checker=False, require_6zones=False)
        assert res_staged["ok"] is False
        assert any(f["rule_id"] == "REQUIRED_BINDING_MISSING" for f in res_staged["findings"])


class TestAC70DeckContextAndStaleSlideGuard:
    def test_ac70_tiered_context_p0_pinning_and_stale_slide_blocking(self, tmp_path: Path):
        ws = tmp_path / "ws"
        ws.mkdir()
        init_run(ws, "r70", brief_gate="required")
        rdir = ws / ".ppt-expert" / "runs" / "r70"
        fb = {
            "sources": ["Architecture Doc"],
            "brief": _sample_brief(banned=["ForbiddenBuzzword"]),
            "facts": [
                {
                    "fact_id": "e1",
                    "kind": "entity",
                    "source_ref": "Architecture Doc",
                    "term": "OrderHub",
                    "refers_to": "Unified order router",
                    "entity_kind": "system",
                    "never": ["OldRouter"],
                    "confidence": "high",
                },
                {
                    "fact_id": "e2",
                    "kind": "entity",
                    "source_ref": "Architecture Doc",
                    "term": "PayCore",
                    "refers_to": "Payment ledger",
                    "entity_kind": "system",
                    "confidence": "high",
                },
            ],
            "alignment": [
                {"alignment_id": "al1", "topic": "Boundary", "conclusion": "OrderHub routes; PayCore settles.", "fact_refs": ["e1", "e2"]}
            ],
        }
        save_fact_base(ws, "r70", fb)
        confirm_fact_base(ws, "r70", _read_review_token(rdir))

        plan = {
            "plan_schema_version": "2.0",
            "out_of_scope": ["Legacy billing rewrite"],
            "storyline_arc": [
                {"arc_id": "a1", "title": "Context", "role": "context", "summary": "Why change"},
                {"arc_id": "a2", "title": "Architecture", "role": "architecture", "summary": "Service boundaries"},
            ],
            "slides": [
                _make_slide_entry("s01", 1, "Why modularize now", arc_id="a1", story_role="context", fact_refs=["e1"]),
                _make_slide_entry("s02", 2, "OrderHub and PayCore split", arc_id="a2", story_role="architecture", fact_refs=["e1", "e2"]),
                _make_slide_entry("s03", 3, "Q2 execution milestones", arc_id="a2", story_role="roadmap"),
            ],
        }
        save_plan(ws, "r70", plan)
        confirm_plan(ws, "r70", ack_title_style=["TITLE_STYLE_NO_ACTION"])

        # 1. Tiny token budget truncates P2 only; P0 (core_thesis, banned_wording, bound_facts, binding_hints) stays 100% intact
        brief_res = get_slide_brief(ws, "r70", "s01", max_context_tokens=180)
        dc = brief_res["deck_context"]
        assert dc["deck_brief_core"]["core_thesis"].startswith("Adopt modular architecture")
        assert set(dc["banned_wording"]) == {"OldRouter", "ForbiddenBuzzword"}
        assert any(f["fact_id"] == "e1" for f in dc["bound_facts"])
        assert len(brief_res["binding_hints"]) >= 1
        assert brief_res["context_sha256"]
        assert brief_res["token_budget"]["truncated_sections"]

        # 2. Compile all 3 slides
        for sid in ("s01", "s02", "s03"):
            src = ws / f"{sid}.svg"
            src.write_text(_minimal_svg(f'<text x="40" y="100">Slide {sid} content</text>'), encoding="utf-8")
            compile_slide(ws, "r70", sid, src)

        # 3. Modify s02 title and re-confirm plan WITHOUT recompiling s01/s02/s03 ->
        #    s01 (next=s02), s02 (self), s03 (prev=s02) are detected as STALE_SLIDE_CONTEXT before vendor compile!
        plan_v2 = json.loads(json.dumps(plan))
        plan_v2["slides"][1]["title"] = "Updated OrderHub split"
        save_plan(ws, "r70", plan_v2)
        confirm_plan(ws, "r70", ack_title_style=["TITLE_STYLE_NO_ACTION"])
        with pytest.raises(EngineError) as exc_stale:
            build_pptx(ws, "r70")
        assert exc_stale.value.code == "STALE_SLIDE_CONTEXT"
        assert "s02" in exc_stale.value.detail["stale_slide_ids"]
        assert not (rdir / "exports" / "r70.pptx").exists()
