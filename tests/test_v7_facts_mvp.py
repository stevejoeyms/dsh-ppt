"""V7 T6 tests: entity/timing fact types, alignment block, low-confidence gate, banned wording."""

from __future__ import annotations

import json

import pytest

from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.facts import (
    _validate_fact_base_payload,
    canonical_fact_base_sha256,
    check_banned_wording,
    confirm_fact_base,
)


def _entity_fact(**kw):
    base = {
        "fact_id": "f1",
        "kind": "entity",
        "source_ref": "s1",
        "period": "2026",
        "term": "CBW",
        "refers_to": "Customer Business Workspace",
        "entity_kind": "system",
    }
    base.update(kw)
    return base


def _timing_fact(**kw):
    base = {
        "fact_id": "f2",
        "kind": "timing",
        "source_ref": "s1",
        "period": "2026",
        "system": "AI打码",
        "trigger": "挂机之后",
    }
    base.update(kw)
    return base


class TestEntityTimingValidation:
    def test_valid_entity_timing_pass_with_default_confidence(self):
        norm = _validate_fact_base_payload(
            {"sources": ["s1"], "facts": [_entity_fact(), _timing_fact()]}
        )
        kinds = {f["fact_id"]: f["kind"] for f in norm["facts"]}
        assert kinds == {"f1": "entity", "f2": "timing"}
        assert all(f["confidence"] == "medium" for f in norm["facts"])

    def test_entity_never_say_lists_and_confidence(self):
        norm = _validate_fact_base_payload(
            {
                "sources": ["s1"],
                "facts": [_entity_fact(never=["CBW 坐席"], say=["CBW 平台"], confidence="high")],
            }
        )
        f = norm["facts"][0]
        assert f["never"] == ["CBW 坐席"]
        assert f["say"] == ["CBW 平台"]
        assert f["confidence"] == "high"

    def test_invalid_entity_kind_rejected(self):
        with pytest.raises(EngineError) as exc:
            _validate_fact_base_payload(
                {"sources": ["s1"], "facts": [_entity_fact(entity_kind="robot")]}
            )
        assert exc.value.code == "INVALID_FACT_BASE"

    def test_invalid_confidence_rejected(self):
        with pytest.raises(EngineError):
            _validate_fact_base_payload(
                {"sources": ["s1"], "facts": [_timing_fact(confidence="maybe")]}
            )

    def test_timing_missing_trigger_rejected(self):
        f = _timing_fact()
        del f["trigger"]
        with pytest.raises(EngineError):
            _validate_fact_base_payload({"sources": ["s1"], "facts": [f]})

    def test_entity_timing_period_optional(self):
        e = _entity_fact()
        t = _timing_fact()
        del e["period"]
        del t["period"]
        norm = _validate_fact_base_payload({"sources": ["s1"], "facts": [e, t]})
        assert all("period" not in f for f in norm["facts"])

    def test_legacy_v5_kinds_unchanged(self):
        norm = _validate_fact_base_payload(
            {
                "sources": ["s1"],
                "facts": [
                    {
                        "fact_id": "q1",
                        "kind": "quantitative",
                        "source_ref": "s1",
                        "period": "2026",
                        "unit": "万元",
                        "value": 12.5,
                    },
                    {
                        "fact_id": "t1",
                        "kind": "threshold",
                        "source_ref": "s1",
                        "period": "2026",
                        "unit": "%",
                        "value": 90,
                        "comparator": ">=",
                    },
                    {
                        "fact_id": "l1",
                        "kind": "qualitative",
                        "source_ref": "s1",
                        "period": "2026",
                        "statement": "客户认可方案",
                    },
                ],
            }
        )
        assert [f["kind"] for f in norm["facts"]] == ["quantitative", "threshold", "qualitative"]
        assert all("confidence" not in f for f in norm["facts"])


class TestAlignmentBlock:
    def test_alignment_valid(self):
        norm = _validate_fact_base_payload(
            {
                "sources": ["s1"],
                "facts": [_entity_fact()],
                "alignment": [
                    {"topic": "范围", "conclusion": "只做A", "fact_refs": ["f1"]}
                ],
            }
        )
        assert norm["alignment"][0]["fact_refs"] == ["f1"]

    def test_empty_alignment_is_sha_neutral(self):
        facts = [_entity_fact()]
        base_sha = canonical_fact_base_sha256({"facts": facts, "sources": ["s1"]})
        with_empty = canonical_fact_base_sha256(
            {"facts": facts, "sources": ["s1"], "alignment": []}
        )
        assert base_sha == with_empty

    def test_alignment_unknown_ref_rejected(self):
        with pytest.raises(EngineError) as exc:
            _validate_fact_base_payload(
                {
                    "sources": ["s1"],
                    "facts": [_entity_fact()],
                    "alignment": [{"topic": "t", "conclusion": "c", "fact_refs": ["nope"]}],
                }
            )
        assert exc.value.code == "INVALID_FACT_BASE"


class TestLowConfidenceGate:
    def test_confirm_rejects_low_confidence_zero_writes(self, tmp_path):
        rdir = tmp_path / ".ppt-expert" / "runs" / "run1"
        rdir.mkdir(parents=True)
        state_path = rdir / "run_state.json"
        fb_path = rdir / "fact_base.json"
        state_path.write_text(
            json.dumps({"stage": "planned", "revision": 1}), encoding="utf-8"
        )
        fb_path.write_text(
            json.dumps(
                {
                    "schema_version": "1.0",
                    "no_external_facts": False,
                    "sources": ["s1"],
                    "facts": [_entity_fact(confidence="low")],
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        state_before = state_path.read_bytes()
        fb_before = fb_path.read_bytes()
        with pytest.raises(EngineError) as exc:
            confirm_fact_base(tmp_path, "run1", "tok")
        assert exc.value.code == "FACT_LOW_CONFIDENCE"
        assert exc.value.detail["fact_ids"] == ["f1"]
        assert state_path.read_bytes() == state_before
        assert fb_path.read_bytes() == fb_before
        assert not (rdir / "fact_base_review.json").exists()


class TestBannedWording:
    def _rdir(self, tmp_path):
        rdir = tmp_path / "run"
        rdir.mkdir()
        (rdir / "fact_base.json").write_text(
            json.dumps({"facts": [_entity_fact(never=["CBW 坐席"])]}, ensure_ascii=False),
            encoding="utf-8",
        )
        return rdir

    def test_fullwidth_variant_rejected(self, tmp_path):
        rdir = self._rdir(tmp_path)
        plan = {"slides": [{"slide_id": "s03", "title": "ＣＢＷ　坐席的职责"}]}
        with pytest.raises(EngineError) as exc:
            check_banned_wording(rdir, plan)
        assert exc.value.code == "BANNED_WORDING"
        assert exc.value.detail["slide_id"] == "s03"
        assert exc.value.detail["banned_phrase"] == "CBW 坐席"

    def test_clean_plan_passes(self, tmp_path):
        rdir = self._rdir(tmp_path)
        check_banned_wording(
            rdir, {"slides": [{"slide_id": "s1", "title": "CBW 平台架构"}]}
        )

    def test_no_fact_base_noop(self, tmp_path):
        check_banned_wording(
            tmp_path, {"slides": [{"slide_id": "s1", "title": "CBW 坐席"}]}
        )
