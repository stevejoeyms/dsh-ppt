"""V7 MVP wave-1 tests: entry routing, tolerant clustering, severity grading, Track criteria, preview separation."""

from __future__ import annotations

import base64
import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine.distill_catalog import (
    NEAR_DUPLICATE_PROBE_THRESHOLD,
    _is_text_duplicate,
    _tolerant_matched_count,
)
from ppt_expert_engine.distill_geometry import check_entry_budget
from ppt_expert_engine.distill_index import index_pages
from ppt_expert_engine.distill_preview import (
    build_mode_review_manifest,
    build_preview_deck,
    evaluate_v6_gate,
)
from ppt_expert_engine.distill_tracks import _classify_variant_track
from ppt_expert_engine.errors import EngineError

_PNG_1PX = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


class TestEntryRoutingGuidance:
    def test_standard_over_budget_suggests_case_deck(self):
        with pytest.raises(EngineError) as exc:
            check_entry_budget("standard", 1024, 25, 1, 5)
        err = exc.value
        assert err.code == "SOURCE_BUDGET_EXCEEDED"
        assert err.detail["suggested_entry"] == "case-deck"
        assert "--entry case-deck" in err.detail["suggested_command"]
        assert "--entry case-deck" in err.message

    def test_size_exceeded_has_no_entry_suggestion(self):
        with pytest.raises(EngineError) as exc:
            check_entry_budget("standard", 200 * 1024 * 1024, 5, 1, 5)
        assert "suggested_entry" not in exc.value.detail

    def test_over_budget_reports_both_dimensions_without_suggestion(self):
        with pytest.raises(EngineError) as exc:
            check_entry_budget("standard", 200 * 1024 * 1024, 25, 1, 5)
        detail = exc.value.detail
        dims = {d["dimension"] for d in detail["exceeded_dimensions"]}
        assert {"file_size_bytes", "slide_count"} <= dims
        assert "suggested_entry" not in detail
        assert "file_size_bytes" in exc.value.message and "slide_count" in exc.value.message

    def test_case_deck_under_min_slides_mismatch(self):
        with pytest.raises(EngineError) as exc:
            check_entry_budget("case-deck", 1024, 20, 1, 5)
        assert exc.value.code == "SOURCE_ENTRY_MISMATCH"


def _make_signature_deck(path, slides):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    layout = prs.slide_layouts[6]
    for items in slides:
        slide = prs.slides.add_slide(layout)
        top = 1.0
        for text, zone in items:
            if zone == "footer":
                tb = slide.shapes.add_textbox(Inches(1), Inches(7.0), Inches(1), Inches(0.3))
            else:
                tb = slide.shapes.add_textbox(Inches(1), Inches(top), Inches(4), Inches(0.4))
                top += 0.6
            tb.text_frame.text = text
    prs.save(str(path))
    return path


class TestTextSignatureMasking:
    def test_page_number_label_at_page_bottom_is_masked(self, tmp_path):
        deck = _make_signature_deck(
            tmp_path / "labels.pptx",
            [
                [("AGENDA ITEM ONE", "body"), ("1", "footer")],
                [("AGENDA ITEM ONE", "body"), ("2", "footer")],
            ],
        )
        pages = index_pages(deck, "salt")["pages"]
        assert pages[0]["text_signature"] is not None
        assert pages[0]["text_signature"] == pages[1]["text_signature"]

    def test_years_stay_literal_so_pages_differing_in_year_do_not_merge(self, tmp_path):
        deck = _make_signature_deck(
            tmp_path / "years.pptx",
            [[("BUDGET PLAN 2024", "body")], [("BUDGET PLAN 2025", "body")]],
        )
        pages = index_pages(deck, "salt")["pages"]
        assert pages[0]["text_signature"] != pages[1]["text_signature"]

    def test_body_digits_stay_literal_even_when_equal_to_page_number(self, tmp_path):
        deck = _make_signature_deck(
            tmp_path / "body_digits.pptx",
            [
                [("STAGE NOTE FILLER", "body")],
                [("STAGE NOTE FILLER", "body")],
                [("STAGE NOTE", "body"), ("3", "body")],
                [("STAGE NOTE", "body"), ("4", "body")],
            ],
        )
        pages = index_pages(deck, "salt")["pages"]
        assert pages[2]["page_number"] == 3 and pages[3]["page_number"] == 4
        assert pages[2]["text_signature"] != pages[3]["text_signature"]

    def test_check_source_budget_reports_size_and_slide_dimensions(self, tmp_path):
        from types import SimpleNamespace
        from unittest import mock

        from ppt_expert_engine.distill_geometry import MAX_SOURCE_BYTES, check_source_budget

        deck = _make_signature_deck(tmp_path / "small.pptx", [[("HELLO", "body")]])
        fake_25 = SimpleNamespace(
            slides=[object()] * 25,
            slide_masters=[SimpleNamespace(slide_layouts=[object()] * 5)],
        )
        real_stat = Path.stat

        def _big_stat(path_obj, *args, **kwargs):
            st = real_stat(path_obj, *args, **kwargs)
            attrs = {k: getattr(st, k) for k in dir(st) if k.startswith("st_") and k != "st_size"}
            attrs["st_size"] = MAX_SOURCE_BYTES + 1
            return SimpleNamespace(**attrs)

        with mock.patch.object(Path, "stat", _big_stat):
            with pytest.raises(EngineError) as exc:
                check_source_budget(deck, prs=fake_25)
        detail = exc.value.detail
        dims = {d["dimension"] for d in detail["exceeded_dimensions"]}
        assert {"file_size_bytes", "slide_count"} <= dims
        assert "suggested_entry" not in detail


class TestTolerantClustering:
    def test_shifted_single_object_page_matches(self):
        boxes_a = frozenset({("title", 2, 3, 8, 1)})
        boxes_b = frozenset({("title", 3, 4, 9, 2)})
        assert _tolerant_matched_count(boxes_a, boxes_b) == 1

    def test_role_mismatch_not_matched(self):
        boxes_a = frozenset({("title", 2, 3, 8, 1)})
        boxes_b = frozenset({("body", 2, 3, 8, 1)})
        assert _tolerant_matched_count(boxes_a, boxes_b) == 0

    def test_far_shift_not_matched(self):
        boxes_a = frozenset({("title", 2, 3, 8, 1)})
        boxes_b = frozenset({("title", 5, 3, 8, 1)})
        assert _tolerant_matched_count(boxes_a, boxes_b) == 0

    def test_text_duplicate_detection(self):
        feat = {
            "role_position_key": "rp1",
            "primary_visual_carrier": "chart",
            "chart_or_table_subtype": "column",
        }
        anchor_page = {"text_signature": "abc123"}
        page = {"text_signature": "abc123"}
        assert _is_text_duplicate(anchor_page, feat, page, dict(feat))
        assert not _is_text_duplicate({"text_signature": None}, feat, page, dict(feat))
        swapped = dict(feat)
        swapped["role_position_key"] = "rp2"
        assert not _is_text_duplicate(anchor_page, feat, page, swapped)

    def test_near_duplicate_probe_threshold(self):
        assert NEAR_DUPLICATE_PROBE_THRESHOLD == pytest.approx(0.30)


def _clean_inputs(catalog_warnings):
    catalog = {
        "coverage_ratio": 1.0,
        "expression_modes": [{"expression_id": "e1"}],
        "selected_variants": [{"expression_id": "e1", "variant_id": "v1"}],
        "warnings": catalog_warnings,
    }
    s4 = {"sweep_passed": True, "clean_template_slide_count": 0}
    s5 = {"passed": True, "red_flags": [], "warnings": []}
    return catalog, s4, s5


class TestSeverityGrading:
    def test_info_severity_excluded_from_ack(self):
        catalog, s4, s5 = _clean_inputs(
            [{"code": "VARIANT_SCARCITY", "severity": "info", "message": "scarce"}]
        )
        gate = evaluate_v6_gate(catalog, s4, s5)
        assert gate["status"] == "green"
        assert "VARIANT_SCARCITY" not in gate["required_ack_codes"]

    def test_missing_severity_defaults_to_warning(self):
        catalog, s4, s5 = _clean_inputs(
            [{"code": "NEAR_DUPLICATE_MODE_SPLIT", "message": "probe 0.2"}]
        )
        gate = evaluate_v6_gate(catalog, s4, s5)
        assert gate["status"] == "yellow"
        assert gate["required_ack_codes"] == ["NEAR_DUPLICATE_MODE_SPLIT"]


class TestTrackCriteria:
    def _variant(self, **kw):
        return {"force_track": None, **kw}

    def test_raster_dominant_is_track_b(self):
        track, reason = _classify_variant_track(
            self._variant(), {"primary_visual_carrier": "image"}, {"risk_flags": []}
        )
        assert track == "B"
        assert reason.startswith("raster_dominant_carrier")

    def test_native_diagram_is_track_a(self):
        for carrier in ("diagram_connector", "grouped_diagram"):
            track, reason = _classify_variant_track(
                self._variant(), {"primary_visual_carrier": carrier}, {"risk_flags": []}
            )
            assert track == "A"
            assert reason == "native_diagram_editable"

    def test_complex_group_alone_stays_a_with_review_note(self):
        track, reason = _classify_variant_track(
            self._variant(),
            {"primary_visual_carrier": "grouped_diagram"},
            {"risk_flags": ["complex_group"]},
        )
        assert track == "A"
        assert reason == "native_diagram_editable+complex_group_review"

    def test_3d_subtype_is_track_b(self):
        track, _ = _classify_variant_track(
            self._variant(),
            {"primary_visual_carrier": "chart", "chart_or_table_subtype": "3d_column"},
            {"risk_flags": []},
        )
        assert track == "B"

    def test_uneditable_risk_is_track_b(self):
        track, reason = _classify_variant_track(
            self._variant(),
            {"primary_visual_carrier": "chart"},
            {"risk_flags": ["smartart"]},
        )
        assert track == "B"
        assert "smartart" in reason

    def test_force_track_override(self):
        track, reason = _classify_variant_track(
            {"force_track": "B"}, {"primary_visual_carrier": "text_blocks"}, {"risk_flags": []}
        )
        assert (track, reason) == ("B", "explicit_override")


class TestPreviewSeparation:
    def _write_png(self, tmp_path, name="page_03.png"):
        png = tmp_path / name
        png.write_bytes(_PNG_1PX)
        return png

    def test_preview_deck_marked_human_preview_only(self, tmp_path):
        png = self._write_png(tmp_path)
        catalog = {
            "selected_variants": [
                {
                    "variant_id": "v1",
                    "expression_id": "e1",
                    "mapped_pattern": "P03_chart_insight",
                    "page_id": "p3",
                    "page_number": 3,
                }
            ]
        }
        out = build_preview_deck(catalog, {"p3": png}, tmp_path / "preview_by_mode.pptx")
        from pptx import Presentation

        prs = Presentation(str(out))
        assert prs.core_properties.subject == "human_preview_only"
        assert len(list(prs.slides)) == 1

    def test_mode_review_manifest_sanitized(self, tmp_path):
        png = self._write_png(tmp_path)
        catalog = {
            "expression_modes": [
                {
                    "expression_id": "e1",
                    "mapped_pattern": "P03_chart_insight",
                    "geometry_family_id": "gf_deadbeef",
                    "expression_features": {"primary_visual_carrier": "chart"},
                }
            ],
            "selected_variants": [
                {
                    "variant_id": "v1",
                    "expression_id": "e1",
                    "page_id": "p3",
                    "page_number": 3,
                    "geometry_family_id": "gf_deadbeef",
                }
            ],
        }
        track_manifest = {
            "variants": [
                {
                    "variant_id": "v1",
                    "track": "A",
                    "classification_reason": "native_editable_shell",
                }
            ]
        }
        out_dir = tmp_path / "cand"
        out_dir.mkdir()
        manifest_path = build_mode_review_manifest(
            catalog,
            {"p3": png},
            out_dir / "mode_review_manifest.json",
            base_dir=out_dir,
            track_manifest=track_manifest,
        )
        raw = manifest_path.read_text(encoding="utf-8")
        data = json.loads(raw)
        assert data["purpose"] == "human_preview_only"
        assert str(tmp_path) not in raw
        mode = data["modes"][0]
        assert mode["variant_count"] == 1
        assert mode["primary_visual_carrier"] == "chart"
        v = mode["variants"][0]
        assert v["track"] == "A"
        assert v["classification_reason"] == "native_editable_shell"
        assert v["geometry_family_id"] == "gf_deadbeef"
        assert v["preview_png"] == "../page_03.png"

    def test_manifest_without_track_manifest_is_unassigned(self, tmp_path):
        png = self._write_png(tmp_path)
        catalog = {
            "expression_modes": [{"expression_id": "e1", "expression_features": {}}],
            "selected_variants": [
                {"variant_id": "v1", "expression_id": "e1", "page_id": "p3", "page_number": 3}
            ],
        }
        manifest_path = build_mode_review_manifest(
            catalog,
            {"p3": png},
            tmp_path / "mode_review_manifest.json",
            base_dir=tmp_path,
        )
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        assert data["modes"][0]["variants"][0]["track"] == "unassigned"
