"""V7 wave-2/3 tests: declarative bindings, layout family, title gate, recheck, COM backend."""

from __future__ import annotations

import contextlib
import hashlib
import io
import json
import sys
from pathlib import Path
from unittest import mock

import pytest
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine import distill_tracks, render_preview
from ppt_expert_engine.cli import main as cli_main
from ppt_expert_engine.distill_tracks import _classify_variant_track, _shape_level_editable
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.qa_lint import _fact_canonical_values, _norm_binding_value, lint_pre_svgs
from ppt_expert_engine.recheck import recheck_deck
from ppt_expert_engine.workflow import _resolve_title_style_acks, _title_style_warnings

SVG_NS = 'xmlns="http://www.w3.org/2000/svg"'
ABSTRACT_TITLES = [
    "交付机制", "协作机制", "治理范围", "数据范围", "系统类型", "能力类型",
    "演进变化", "组织变化", "设计思路", "实施思路", "职责边界", "权限边界",
]


def _make_pptx_deck(path, texts_per_slide):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    layout = prs.slide_layouts[6]
    for texts in texts_per_slide:
        slide = prs.slides.add_slide(layout)
        top = 1
        for t in texts:
            tb = slide.shapes.add_textbox(Inches(1), Inches(top), Inches(4), Inches(0.5))
            tb.text_frame.text = t
            top += 1
    prs.save(str(path))
    return path

TIMING_FB = {
    "facts": [
        {
            "fact_id": "f2",
            "kind": "timing",
            "source_ref": "s1",
            "system": "AI打码",
            "trigger": "挂机之后",
            "confidence": "high",
        }
    ]
}


def _make_run(tmp_path, fact_base):
    rdir = tmp_path / "run1"
    (rdir / "pages" / "s01").mkdir(parents=True)
    (rdir / "pages" / "s02").mkdir(parents=True)
    (rdir / "fact_base.json").write_text(
        json.dumps(fact_base, ensure_ascii=False), encoding="utf-8"
    )
    return rdir


def _write_svg(path, body):
    path.write_text(
        f"<svg {SVG_NS} width='1280' height='720'>{body}</svg>", encoding="utf-8"
    )


def _svgs(rdir):
    return [rdir / "pages/s01/slide.svg", rdir / "pages/s02/slide.svg"]


class TestSemanticBindings:
    def test_conflicting_values_across_pages_block(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text data-fact-id="f2" data-fact-field="trigger" data-fact-value="挂机之后" y="100">挂机之后</text>',
        )
        _write_svg(
            rdir / "pages/s02/slide.svg",
            '<text data-fact-id="f2" data-fact-field="trigger" data-fact-value="通话进行中" y="100">通话进行中</text>',
        )
        res = lint_pre_svgs(_svgs(rdir), {}, run_vendor_checker=False)
        rules = {(f["rule_id"], f["page_id"]) for f in res["findings"]}
        assert ("FACT_BINDING_CONFLICT", "deck") in rules
        assert ("FACT_BINDING_CONFLICT", "s02") in rules
        assert res["ok"] is False

    def test_unknown_fact_ref_blocks(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text data-fact-id="nope" data-fact-value="x" y="100">x</text>',
        )
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        assert any(f["rule_id"] == "UNKNOWN_FACT_REF" for f in res["findings"])
        assert res["ok"] is False

    def test_consistent_binding_passes(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        for s in ("s01", "s02"):
            _write_svg(
                rdir / f"pages/{s}/slide.svg",
                '<text data-fact-id="f2" data-fact-field="trigger" data-fact-value="挂机之后" y="100">挂机之后</text>',
            )
        res = lint_pre_svgs(_svgs(rdir), {}, run_vendor_checker=False)
        assert res["ok"] is True
        assert res["blocking_count"] == 0

    def test_unbound_structured_page_is_yellow(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        (rdir / "storyline_plan.json").write_text(
            json.dumps(
                {
                    "slides": [
                        {"slide_id": "s01", "visual_carrier": "swimlane", "carrier": "swimlane"},
                        {"slide_id": "s02", "visual_carrier": "swimlane", "carrier": "swimlane"},
                    ]
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        for s in ("s01", "s02"):
            _write_svg(rdir / f"pages/{s}/slide.svg", '<text y="100">流程说明</text>')
        res = lint_pre_svgs(_svgs(rdir), {}, run_vendor_checker=False)
        unbound = [f for f in res["findings"] if f["rule_id"] == "UNBOUND_STRUCTURED_PAGE"]
        assert len(unbound) == 2
        assert all(f["severity"] == "warning" for f in unbound)
        assert res["ok"] is True

    def test_canonical_values_by_kind(self):
        timing = TIMING_FB["facts"][0]
        assert _norm_binding_value("挂机之后") in _fact_canonical_values(timing)
        quant = {"kind": "quantitative", "value": 12.5, "unit": "万元"}
        vals = _fact_canonical_values(quant)
        assert "12.5" in vals and "12.5万元" in vals
        entity = {"kind": "entity", "term": "CBW", "refers_to": "Customer Business Workspace"}
        assert "cbw" in _fact_canonical_values(entity)

    def test_unknown_field_blocks_and_disables_field_scope(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text data-fact-id="f2" data-fact-field="bogus" data-fact-value="挂机之后" y="100">挂机之后</text>',
        )
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        assert any(f["rule_id"] == "UNKNOWN_FACT_FIELD" for f in res["findings"])
        assert res["ok"] is False

    def test_missing_value_without_text_blocks(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<g data-fact-id="f2"></g><text y="100">无关文本</text>',
        )
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        assert any(f["rule_id"] == "FACT_BINDING_MISSING_VALUE" for f in res["findings"])
        assert res["ok"] is False

    def test_visible_text_contradicting_bound_value_blocks(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text data-fact-id="f2" data-fact-value="挂机之后" y="100">通话进行中启动打码</text>',
        )
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        assert any(f["rule_id"] == "FACT_BINDING_TEXT_MISMATCH" for f in res["findings"])
        assert res["ok"] is False

    def test_visible_text_without_value_verified_against_fact(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text data-fact-id="f2" y="100">通话进行中</text>',
        )
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        assert any(f["rule_id"] == "FACT_BINDING_CONFLICT" for f in res["findings"])
        assert res["ok"] is False

    def test_plan_fact_refs_unknown_id_blocks(self, tmp_path):
        rdir = _make_run(tmp_path, TIMING_FB)
        (rdir / "storyline_plan.json").write_text(
            json.dumps(
                {"slides": [{"slide_id": "s01", "fact_refs": ["f2", "f_missing"]}]},
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        _write_svg(rdir / "pages/s01/slide.svg", '<text y="100">普通页</text>')
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        unknown = [f for f in res["findings"] if f["rule_id"] == "UNKNOWN_FACT_REF"]
        assert len(unknown) == 1
        assert "f_missing" in unknown[0]["message"]
        assert res["ok"] is False


class TestLayoutFamily:
    def test_vertical_void_yellow_with_default_threshold(self, tmp_path):
        rdir = tmp_path / "run1"
        (rdir / "pages" / "s01").mkdir(parents=True)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text y="50">顶部结论</text><text y="600">底部来源</text>',
        )
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        voids = [f for f in res["findings"] if f["rule_id"] == "LAYOUT_VERTICAL_VOID"]
        assert len(voids) == 1
        assert voids[0]["severity"] == "warning"
        assert voids[0]["threshold"] == 150.0
        assert voids[0]["threshold_source"] == "default"
        assert res["ok"] is True

    def test_contract_threshold_suppresses_default(self, tmp_path):
        rdir = tmp_path / "run1"
        (rdir / "pages" / "s01").mkdir(parents=True)
        _write_svg(
            rdir / "pages/s01/slide.svg",
            '<text y="50">顶部结论</text><text y="600">底部来源</text>',
        )
        contract = {"layout_checks": {"vertical_void_px": 1000}}
        res = lint_pre_svgs(
            [rdir / "pages/s01/slide.svg"], contract, run_vendor_checker=False
        )
        assert not [f for f in res["findings"] if f["rule_id"] == "LAYOUT_VERTICAL_VOID"]

    def test_duplicate_title_yellow(self, tmp_path):
        rdir = tmp_path / "run1"
        for s in ("s01", "s02"):
            (rdir / "pages" / s).mkdir(parents=True)
            _write_svg(
                rdir / f"pages/{s}/slide.svg",
                '<g id="zone_title_band"><text y="40">提升交付效率</text></g>',
            )
        res = lint_pre_svgs(_svgs(rdir), {}, run_vendor_checker=False)
        dups = [f for f in res["findings"] if f["rule_id"] == "LAYOUT_DUPLICATE_TITLE"]
        assert len(dups) == 1
        assert dups[0]["severity"] == "warning"
        assert res["ok"] is True

    def test_conclusion_band_default_and_contract_override(self, tmp_path):
        rdir = tmp_path / "run1"
        (rdir / "pages" / "s01").mkdir(parents=True)
        body = (
            '<rect data-role="conclusion_line" x="10" y="100" width="400" height="20"/>'
            '<text x="10" y="127">结论句</text>'
        )
        _write_svg(rdir / "pages/s01/slide.svg", body)
        svg = rdir / "pages/s01/slide.svg"
        res = lint_pre_svgs([svg], {}, run_vendor_checker=False)
        orphan = [f for f in res["findings"] if f["rule_id"] == "LAYOUT_ORPHAN_CONCLUSION_LINE"]
        assert len(orphan) == 1
        assert orphan[0]["threshold"] == 4.0
        assert orphan[0]["threshold_source"] == "default"
        res_contract = lint_pre_svgs(
            [svg], {"layout_checks": {"conclusion_band_px": 10}}, run_vendor_checker=False
        )
        assert not [
            f for f in res_contract["findings"] if f["rule_id"] == "LAYOUT_ORPHAN_CONCLUSION_LINE"
        ]

    def test_sibling_drift_detects_stroke_and_respects_role(self, tmp_path):
        rdir = tmp_path / "run1"
        (rdir / "pages" / "s01").mkdir(parents=True)
        drift_rects = "".join(
            f'<rect data-role="step" x="{i * 50}" y="100" width="40" height="40" fill="#111111" '
            f'stroke="{"#999999" if i == 4 else "#111111"}"/>'
            for i in range(5)
        )
        _write_svg(rdir / "pages/s01/slide.svg", drift_rects)
        res = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        drift = [f for f in res["findings"] if f["rule_id"] == "LAYOUT_SIBLING_STYLE_DRIFT"]
        assert len(drift) == 1
        assert drift[0]["severity"] == "warning"

        role_rects = "".join(
            f'<rect data-role="card" x="{i * 50}" y="100" width="40" height="40" fill="#111111"/>'
            for i in range(3)
        ) + "".join(
            f'<rect data-role="badge" x="{i * 50}" y="300" width="40" height="40" fill="#222222"/>'
            for i in range(3)
        )
        _write_svg(rdir / "pages/s01/slide.svg", role_rects)
        res_roles = lint_pre_svgs([rdir / "pages/s01/slide.svg"], {}, run_vendor_checker=False)
        assert not [
            f for f in res_roles["findings"] if f["rule_id"] == "LAYOUT_SIBLING_STYLE_DRIFT"
        ]


class TestTitleStyleGate:
    def test_abstract_noun_titles_flagged(self):
        titles = [
            "交付机制", "协作机制", "治理范围", "数据范围", "系统类型", "能力类型",
            "演进变化", "组织变化", "设计思路", "实施思路", "职责边界", "权限边界",
        ]
        plan = {"slides": [{"slide_id": f"s{i:02d}", "title": t} for i, t in enumerate(titles)]}
        warnings = _title_style_warnings(plan)
        ids = {w["warning_id"] for w in warnings}
        assert "TITLE_STYLE_ABSTRACT_SUFFIX" in ids
        assert "TITLE_STYLE_NO_ACTION" in ids

    def test_compliant_titles_no_warnings(self):
        titles = [
            "全面提升交付效率与质量",
            "构建统一数据治理平台",
            "推动组织能力升级落地",
            "打造端到端服务闭环",
            "优化客户体验关键路径",
        ]
        plan = {"slides": [{"slide_id": f"s{i:02d}", "title": t} for i, t in enumerate(titles)]}
        assert _title_style_warnings(plan) == []

    def test_short_deck_skips_rules(self):
        plan = {"slides": [{"slide_id": "s01", "title": "机制"}]}
        assert _title_style_warnings(plan) == []

    def test_ack_validation_a8_unknown_and_unacked(self):
        plan = {
            "slides": [
                {"slide_id": f"s{i:02d}", "title": t} for i, t in enumerate(ABSTRACT_TITLES)
            ]
        }
        warnings = _title_style_warnings(plan)
        assert warnings
        with pytest.raises(EngineError) as ctx_unknown:
            _resolve_title_style_acks(warnings, ["TITLE_STYLE_NOPE"])
        assert ctx_unknown.value.code == "TITLE_STYLE_UNACKED"
        assert ctx_unknown.value.detail["unknown_ack_ids"] == ["TITLE_STYLE_NOPE"]
        with pytest.raises(EngineError) as ctx_unacked:
            _resolve_title_style_acks(warnings, [])
        assert ctx_unacked.value.code == "TITLE_STYLE_UNACKED"
        assert ctx_unacked.value.detail["required_ack_ids"]
        ids = sorted({w["warning_id"] for w in warnings})
        assert _resolve_title_style_acks(warnings, ids) == ids
        assert _resolve_title_style_acks([], None) == []


class TestRecheck:
    def test_invalid_extension_zero_writes(self, tmp_path):
        ws = tmp_path
        rdir = ws / ".ppt-expert" / "runs" / "run1"
        rdir.mkdir(parents=True)
        (rdir / "run_state.json").write_text("{}", encoding="utf-8")
        bad = ws / "deck.pptm"
        bad.write_bytes(b"x")
        res = recheck_deck(ws, "run1", bad)
        assert res["recheck_verdict"] == "INVALID_INPUT"
        assert not (rdir / ".review").exists()

    def test_path_escape_rejected(self, tmp_path):
        ws = tmp_path / "ws"
        (ws / ".ppt-expert" / "runs" / "run1").mkdir(parents=True)
        outside = tmp_path / "outside.pptx"
        outside.write_bytes(b"x")
        res = recheck_deck(ws, "run1", outside)
        assert res["recheck_verdict"] == "INVALID_INPUT"
        assert not (ws / ".ppt-expert" / "runs" / "run1" / ".review").exists()

    def test_legal_recheck_report_cached_and_zero_state_write(self, tmp_path):
        ws = tmp_path / "ws"
        rdir = ws / ".ppt-expert" / "runs" / "run1"
        rdir.mkdir(parents=True)
        state_path = rdir / "run_state.json"
        state_path.write_text('{"stage": "delivered"}', encoding="utf-8")
        state_before = state_path.read_bytes()
        deck = _make_pptx_deck(ws / "deck.pptx", [["Hello Title"]])
        res = recheck_deck(ws, "run1", deck)
        assert res["recheck_verdict"] == "ISSUES_FOUND"
        assert res["ok"] is False
        report = json.loads(Path(res["recheck_report"]).read_text(encoding="utf-8"))
        assert report["recheck_verdict"] == "ISSUES_FOUND"
        assert report["semantic_bindings"] == "NOT_VERIFIED"
        assert report["pass_scope"] == "structure_and_post_gate_only"
        assert "delivery_eligible" not in report
        assert state_path.read_bytes() == state_before
        cached = recheck_deck(ws, "run1", deck)
        assert cached.get("cached") is True
        assert cached["recheck_verdict"] == "ISSUES_FOUND"
        assert cached["ok"] is False

    def test_recheck_detects_sibling_style_drift(self, tmp_path):
        ws = tmp_path / "ws"
        rdir = ws / ".ppt-expert" / "runs" / "run1"
        rdir.mkdir(parents=True)
        (rdir / "run_state.json").write_text("{}", encoding="utf-8")
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE

        for i in range(4):
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(1 + i), Inches(1), Inches(0.8), Inches(0.8)
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(0x99, 0x99, 0x99) if i == 3 else RGBColor(0x11, 0x11, 0x11)
        deck = ws / "drift.pptx"
        prs.save(str(deck))
        res = recheck_deck(ws, "run1", deck)
        report = json.loads(Path(res["recheck_report"]).read_text(encoding="utf-8"))
        assert any(
            f["rule_id"] == "LAYOUT_SIBLING_STYLE_DRIFT" for f in report["layout_findings"]
        )
        assert res["recheck_verdict"] == "ISSUES_FOUND"

    def test_cli_exit_code_nonzero_for_issues_and_invalid(self, tmp_path):
        ws = tmp_path / "ws"
        (ws / ".ppt-expert" / "runs" / "run1").mkdir(parents=True)
        deck = _make_pptx_deck(ws / "deck.pptx", [["Hello Title"]])
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = cli_main(
                [
                    "recheck-deck",
                    "--workspace",
                    str(ws),
                    "--run-id",
                    "run1",
                    "--pptx",
                    str(deck),
                ]
            )
        assert rc == 1
        assert "ISSUES_FOUND" in buf.getvalue()
        bad = ws / "deck.pptm"
        bad.write_bytes(b"x")
        buf2 = io.StringIO()
        with contextlib.redirect_stdout(buf2):
            rc2 = cli_main(
                [
                    "recheck-deck",
                    "--workspace",
                    str(ws),
                    "--run-id",
                    "run1",
                    "--pptx",
                    str(bad),
                ]
            )
        assert rc2 == 1
        assert "INVALID_INPUT" in buf2.getvalue()


class TestTextHardSplit:
    FEAT = {
        "role_position_key": "rp",
        "primary_visual_carrier": "chart",
        "chart_or_table_subtype": "column",
        "content_region_topology": "topo",
        "reading_order": "order",
        "density_bucket": 2,
        "_geom_boxes": [("title", 1, 1, 2, 1)],
    }

    def test_different_text_same_geometry_not_merged_but_in_probe_band(self):
        from ppt_expert_engine.distill_catalog import (
            DISTANCE_THRESHOLD,
            NEAR_DUPLICATE_PROBE_THRESHOLD,
            _expression_distance,
        )

        pa = {"geometry_signature": "g1", "text_signature": "sig_a"}
        pb = {"geometry_signature": "g1", "text_signature": "sig_b"}
        d = _expression_distance(pa, dict(self.FEAT), pb, dict(self.FEAT))
        assert d is not None
        assert d > DISTANCE_THRESHOLD  # never merged
        assert d <= NEAR_DUPLICATE_PROBE_THRESHOLD  # surfaced as near-duplicate probe

    def test_identical_text_same_geometry_still_merges(self):
        from ppt_expert_engine.distill_catalog import _expression_distance

        pa = {"geometry_signature": "g1", "text_signature": "sig_a"}
        pb = {"geometry_signature": "g1", "text_signature": "sig_a"}
        assert _expression_distance(pa, dict(self.FEAT), pb, dict(self.FEAT)) == 0.0

    def test_short_text_pages_unaffected_by_penalty(self):
        from ppt_expert_engine.distill_catalog import _expression_distance

        pa = {"geometry_signature": "g1", "text_signature": None}
        pb = {"geometry_signature": "g1", "text_signature": None}
        assert _expression_distance(pa, dict(self.FEAT), pb, dict(self.FEAT)) == 0.0


class TestTrackForceAndShapeProbe:
    def test_force_b_honored(self):
        track, reason = _classify_variant_track(
            {"force_track": "B"}, {"primary_visual_carrier": "text_blocks"}, {"risk_flags": []}
        )
        assert (track, reason) == ("B", "explicit_override")

    def test_force_a_cannot_override_uneditable_conditions(self):
        track, reason = _classify_variant_track(
            {"force_track": "A"}, {"primary_visual_carrier": "image"}, {"risk_flags": []}
        )
        assert track == "B"
        assert reason.startswith("force_track_A_blocked:raster_dominant_carrier")
        track2, reason2 = _classify_variant_track(
            {"force_track": "A"},
            {"primary_visual_carrier": "text_blocks"},
            {"risk_flags": ["smartart"]},
        )
        assert track2 == "B" and "uneditable_risk" in reason2

    def test_force_a_allowed_when_naturally_a(self):
        track, reason = _classify_variant_track(
            {"force_track": "A"}, {"primary_visual_carrier": "diagram_connector"}, {"risk_flags": []}
        )
        assert (track, reason) == ("A", "explicit_override")

    def test_shape_probe_none_without_backing(self):
        assert _shape_level_editable(None, 1) is None
        assert _shape_level_editable("/nonexistent/deck.pptx", 1) is None

    def test_materialize_probe_uses_source_page_and_none_is_not_verified(self, tmp_path):
        backing = tmp_path / "sanitized.pptx"
        backing.write_bytes(b"placeholder")
        modes = [
            {"expression_id": f"e{i}", "expression_features": {"primary_visual_carrier": "diagram_connector", "chart_or_table_subtype": "none"}, "risk_flags": []}
            for i in (1, 2, 3)
        ]
        s2 = {
            "expression_modes": modes,
            "selected_variants": [
                {"variant_id": "v1", "expression_id": "e1", "page_id": "p_0007", "page_number": 7},
                {"variant_id": "v2", "expression_id": "e2", "page_id": "p_0009", "page_number": 9},
                {"variant_id": "v3", "expression_id": "e3", "page_id": "p_0003", "page_number": 3},
            ],
        }
        s3 = {"s3_sha256": "abc", "cleaning_checklist": {}}
        sanitized = {"sanitized_pptx": str(backing), "representative_svgs": []}
        calls = []
        answers = {7: True, 9: None, 3: False}

        def fake_probe(path, number):
            calls.append(number)
            return answers.get(number)

        with mock.patch.object(distill_tracks, "_shape_level_editable", side_effect=fake_probe):
            manifest = distill_tracks.materialize_variants(s2, s3, sanitized, tmp_path / "tracks")
        assert calls == [7, 9, 3]
        by_id = {v["variant_id"]: v for v in manifest["variants"]}
        assert by_id["v1"]["track"] == "A" and by_id["v1"]["editability_verified"] is True
        assert "+shape_level_verified" in by_id["v1"]["classification_reason"]
        assert by_id["v2"]["track"] == "A" and by_id["v2"]["editability_verified"] is False
        assert "+shape_level_unverified" in by_id["v2"]["classification_reason"]
        assert by_id["v3"]["track"] == "B"
        assert by_id["v3"]["classification_reason"].startswith("shape_level_uneditable:")
        with pytest.raises(EngineError) as ctx:
            distill_tracks.assert_editable_variant(manifest, "e2", "v2")
        assert ctx.value.code == "REFERENCE_ONLY_VARIANT"
        assert ctx.value.detail["editability_verified"] is False


class TestComBackend:
    def test_registry_order_libreoffice_first(self):
        ids = list(render_preview._RENDERER_REGISTRY)
        assert ids.index("libreoffice") < ids.index("powerpoint_com")

    def test_probe_none_on_non_win32(self):
        renderer = render_preview.PowerPointComRenderer()
        if sys.platform != "win32":
            assert renderer.probe() is None
            assert render_preview.resolve_renderer("powerpoint_com") is None

    def test_ps_script_safety_shape(self):
        ps = render_preview._COM_EXPORT_PS
        assert "New-Object -ComObject PowerPoint.Application" in ps
        assert "$app.AutomationSecurity = 3" in ps
        assert "$env:DSH_PPTX_SRC" in ps
        assert "$pres.Close()" in ps
        assert "$app.Quit()" in ps
        assert "taskkill" not in ps.lower()

    def test_page_check_parsing(self):
        checks = render_preview._parse_com_page_checks(
            "noise\nPAGE 1 OK\nPAGE 2 FAIL HRESULT 0x80004005\n"
        )
        assert checks[0] == {"check": "com_page_export", "page": "1", "ok": True}
        assert checks[1]["ok"] is False and "HRESULT" in checks[1]["error"]

    def test_powerpnt_registry_empty_off_win32(self):
        if sys.platform != "win32":
            assert render_preview._powerpnt_pids() == set()

    def test_failed_render_persists_unverified_report_with_checks(self, tmp_path):
        ws = tmp_path.resolve()
        rdir = ws / ".ppt-expert" / "runs" / "run1"
        rdir.mkdir(parents=True)
        deck = _make_pptx_deck(ws / "deck.pptx", [["Hello"]])
        sha = hashlib.sha256(deck.read_bytes()).hexdigest()
        (rdir / "run_state.json").write_text(json.dumps({"revision": 1}), encoding="utf-8")
        (rdir / "build_manifest.json").write_text(
            json.dumps(
                {
                    "revision": 1,
                    "stale": False,
                    "export_path": str(deck),
                    "export_sha256": sha,
                    "ordered_slides": [{"slide_id": "s01"}],
                }
            ),
            encoding="utf-8",
        )

        class FailingRenderer:
            backend_id = "powerpoint_com"

            def probe(self):
                return "ok"

            def render(self, src, out_dir, dpi=150, timeout_sec=120):
                raise EngineError(
                    "RENDERER_UNAVAILABLE",
                    "COM export failed",
                    {
                        "checks": [
                            {
                                "check": "com_page_export",
                                "page": "1",
                                "ok": False,
                                "error": "HRESULT 0x80004005",
                            }
                        ]
                    },
                )

        with mock.patch.object(render_preview, "resolve_renderer", return_value=FailingRenderer()):
            with pytest.raises(EngineError) as ctx:
                render_preview.render_pptx_preview(
                    run_id="run1", workspace_root=ws, required=True
                )
        assert ctx.value.code == "RENDERER_UNAVAILABLE"
        report = json.loads((rdir / "render_report.json").read_text(encoding="utf-8"))
        assert report["status"] == "UNVERIFIED"
        assert report["visual_verified"] is False
        assert report["delivery_eligible"] is False
        assert report["failure_code"] == "RENDERER_UNAVAILABLE"
        assert report["checks"][0]["check"] == "com_page_export"
        assert report["checks"][0]["ok"] is False


class TestPortableLauncher:
    def test_renderer_env_overrides_used_by_probe(self, tmp_path, monkeypatch):
        soffice = tmp_path / "soffice.exe"
        soffice.write_bytes(b"")
        pdftoppm = tmp_path / "pdftoppm.exe"
        pdftoppm.write_bytes(b"")
        monkeypatch.setenv("PPT_EXPERT_SOFFICE", str(soffice))
        monkeypatch.setenv("PPT_EXPERT_PDFTOPPM", str(pdftoppm))
        info = render_preview.LibreOfficeRenderer().probe()
        assert info is not None
        assert info["soffice"] == str(soffice)
        assert info["pdftoppm"] == str(pdftoppm)

    def test_self_contained_cmd_embeds_ps1(self):
        root = Path(__file__).resolve().parent.parent
        cmd_text = (root / "scripts" / "use_ppt_expert.cmd").read_text(encoding="utf-8")
        assert "#__PPT_EXPERT_PS1_BEGIN__#" in cmd_text
        assert "powershell" in cmd_text.lower()
        for token in (
            "PPT_EXPERT_ENGINE_ROOT",
            "PPT_EXPERT_PYTHON",
            "PPT_EXPERT_SOFFICE",
            "PPT_EXPERT_PDFTOPPM",
            "wheels_win64",
            "--no-index",
            "--target",
            "preflight",
            "SessionOnly",
        ):
            assert token in cmd_text, token
