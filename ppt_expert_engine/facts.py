"""Authoritative fact base persistence, review confirmation, and plan evidence verification."""

from __future__ import annotations

import json
import math
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .attestation import (
    generate_review_token,
    record_attestation,
    token_sha256,
    verify_attestation,
)
from .brief import render_alignment_card, validate_and_normalize_brief
from .errors import EngineError
from .run_state import (
    invalidate_build_state,
    load_run_state,
    run_dir_for,
    run_lock,
    save_run_state,
)
from .security import atomic_write_json, atomic_write_text, canonical_sha256

_VALID_FACT_KINDS = {"quantitative", "qualitative", "threshold", "entity", "timing"}
_VALID_COMPARATORS = {"<=", ">=", "==", "<", ">"}
_VALID_ENTITY_KINDS = {"person", "system", "system_of_systems", "process", "object"}
_VALID_CONFIDENCE = {"high", "medium", "low"}


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _safe_float(raw: Any, label: str) -> float:
    if isinstance(raw, bool):
        raise EngineError("INVALID_JSON", f"{label} must be a finite number, not bool.")
    try:
        val = float(raw)
    except (KeyError, TypeError, ValueError) as exc:
        raise EngineError("INVALID_JSON", f"{label} must be a valid number: {exc}") from exc
    if not math.isfinite(val):
        raise EngineError("INVALID_JSON", f"{label} must be a finite number.")
    return val


def canonical_fact_base_sha256(fact_doc: dict[str, Any]) -> str:
    """Compute canonical SHA-256 of the authoritative fact base content."""
    body: dict[str, Any] = {
        "schema_version": fact_doc.get("schema_version", "1.0"),
        "no_external_facts": bool(fact_doc.get("no_external_facts", False)),
        "sources": fact_doc.get("sources", []),
        "facts": fact_doc.get("facts", []),
    }
    alignment = fact_doc.get("alignment") or []
    if alignment:
        body["alignment"] = alignment
    brief = fact_doc.get("brief")
    if isinstance(brief, dict) and brief:
        body["brief"] = brief
    return canonical_sha256(body)


def _validated_confidence(fact: dict[str, Any], idx: int, fid: str) -> str:
    raw = fact.get("confidence")
    if raw is None:
        return "medium"
    conf = str(raw).strip().lower()
    if conf not in _VALID_CONFIDENCE:
        raise EngineError(
            "INVALID_FACT_BASE",
            f"facts[{idx}] ('{fid}') invalid confidence {raw!r}; expected one of {sorted(_VALID_CONFIDENCE)}.",
        )
    return conf


def _validate_string_list(fact: dict[str, Any], field: str, idx: int, fid: str) -> list[str]:
    items = fact[field]
    if not isinstance(items, list) or not all(isinstance(w, str) and w.strip() for w in items):
        raise EngineError(
            "INVALID_FACT_BASE",
            f"facts[{idx}] ('{fid}') {field} must be a list of non-empty strings.",
        )
    return [w.strip() for w in items]


def _validate_fact_base_payload(
    fact_base_data: Any,
    *,
    brief_required: bool = False,
    default_preset: str = "consulting-async",
) -> dict[str, Any]:
    if not isinstance(fact_base_data, dict):
        raise EngineError("INVALID_FACT_BASE", "fact_base_data must be a JSON object.")

    no_external = fact_base_data.get("no_external_facts", False)
    if not isinstance(no_external, bool):
        raise EngineError("INVALID_FACT_BASE", "no_external_facts must be a boolean.")

    sources = fact_base_data.get("sources", [])
    facts = fact_base_data.get("facts", [])
    if not isinstance(sources, list):
        raise EngineError("INVALID_FACT_BASE", "fact_base.sources must be a list.")
    if not isinstance(facts, list):
        raise EngineError("INVALID_FACT_BASE", "fact_base.facts must be a list.")

    if not no_external and (len(sources) == 0 or len(facts) == 0):
        raise EngineError(
            "INVALID_FACT_BASE",
            "fact_base requires non-empty sources[] and facts[] unless no_external_facts is true.",
        )

    norm_sources: list[Any] = []
    for idx, src in enumerate(sources):
        if isinstance(src, str):
            if not src.strip():
                raise EngineError("INVALID_FACT_BASE", f"sources[{idx}] must not be empty.")
            norm_sources.append(src.strip())
        elif isinstance(src, dict):
            if not any(isinstance(src.get(k), str) and src[k].strip() for k in ("source_ref", "source_id", "id", "title", "name")):
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"sources[{idx}] object must include a non-empty identifier/title field.",
                )
            norm_sources.append(src)
        else:
            raise EngineError("INVALID_FACT_BASE", f"sources[{idx}] must be a string or object.")

    seen_fact_ids: set[str] = set()
    norm_facts: list[dict[str, Any]] = []
    for idx, fact in enumerate(facts):
        if not isinstance(fact, dict):
            raise EngineError("INVALID_FACT_BASE", f"facts[{idx}] must be an object.")
        kind = str(fact.get("kind") or "quantitative").strip()
        if kind not in _VALID_FACT_KINDS:
            raise EngineError(
                "INVALID_FACT_BASE",
                f"facts[{idx}] invalid kind {kind!r}; expected one of {sorted(_VALID_FACT_KINDS)}.",
            )

        required_common = (
            ("fact_id", "source_ref")
            if kind in {"entity", "timing"}
            else ("fact_id", "source_ref", "period")
        )
        for req_f in required_common:
            val = fact.get(req_f)
            if not isinstance(val, str) or not val.strip():
                raise EngineError("INVALID_FACT_BASE", f"facts[{idx}] missing required non-empty '{req_f}'.")
        fid = fact["fact_id"].strip()
        if fid in seen_fact_ids:
            raise EngineError("INVALID_FACT_BASE", f"Duplicate fact_id in fact_base: {fid!r}")
        seen_fact_ids.add(fid)

        norm_fact: dict[str, Any] = {
            **fact,
            "kind": kind,
            "fact_id": fid,
            "source_ref": fact["source_ref"].strip(),
        }
        period_raw = fact.get("period")
        if period_raw is not None:
            if not isinstance(period_raw, str) or not period_raw.strip():
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"facts[{idx}] ('{fid}') 'period' must be a non-empty string when present.",
                )
            norm_fact["period"] = period_raw.strip()

        if "allowed_wording" in fact and fact["allowed_wording"] is not None:
            aw = fact["allowed_wording"]
            if not isinstance(aw, list) or not all(isinstance(w, str) and w.strip() for w in aw):
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"facts[{idx}] ('{fid}') allowed_wording must be a list of non-empty strings.",
                )
            norm_fact["allowed_wording"] = [w.strip() for w in aw]

        if "comparator" in fact and fact["comparator"] is not None:
            comp = str(fact["comparator"]).strip()
            if comp not in _VALID_COMPARATORS:
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"facts[{idx}] ('{fid}') invalid comparator {comp!r}; expected one of {sorted(_VALID_COMPARATORS)}.",
                )
            norm_fact["comparator"] = comp

        if kind in {"quantitative", "threshold"}:
            unit_val = fact.get("unit")
            if not isinstance(unit_val, str) or not unit_val.strip():
                raise EngineError("INVALID_FACT_BASE", f"facts[{idx}] missing required non-empty 'unit'.")
            raw_val = fact.get("value")
            if isinstance(raw_val, bool) or not isinstance(raw_val, (int, float)) or not math.isfinite(float(raw_val)):
                raise EngineError("INVALID_FACT_BASE", f"facts[{idx}] ('{fid}') value must be a finite number.")
            norm_fact["unit"] = unit_val.strip()
            norm_fact["value"] = raw_val
        elif kind == "entity":
            for req_f in ("term", "refers_to"):
                val = fact.get(req_f)
                if not isinstance(val, str) or not val.strip():
                    raise EngineError(
                        "INVALID_FACT_BASE",
                        f"facts[{idx}] ('{fid}') entity fact missing required non-empty '{req_f}'.",
                    )
                norm_fact[req_f] = val.strip()
            ek = str(fact.get("entity_kind") or "").strip()
            if ek not in _VALID_ENTITY_KINDS:
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"facts[{idx}] ('{fid}') invalid entity_kind {ek!r}; expected one of {sorted(_VALID_ENTITY_KINDS)}.",
                )
            norm_fact["entity_kind"] = ek
            for list_f in ("say", "never", "aliases"):
                if list_f in fact and fact[list_f] is not None:
                    norm_fact[list_f] = _validate_string_list(fact, list_f, idx, fid)
            if "relations" in fact and fact["relations"] is not None:
                rels = fact["relations"]
                if not isinstance(rels, list):
                    raise EngineError(
                        "INVALID_FACT_BASE",
                        f"facts[{idx}] ('{fid}') relations must be a list.",
                    )
                norm_rels: list[dict[str, Any]] = []
                for ridx, rel in enumerate(rels):
                    if not isinstance(rel, dict):
                        raise EngineError(
                            "INVALID_FACT_BASE",
                            f"facts[{idx}] ('{fid}') relations[{ridx}] must be an object.",
                        )
                    tgt = rel.get("target_fact_id")
                    pred = rel.get("type") or rel.get("predicate")
                    if not isinstance(tgt, str) or not tgt.strip():
                        raise EngineError(
                            "INVALID_FACT_BASE",
                            f"facts[{idx}] ('{fid}') relations[{ridx}] missing 'target_fact_id'.",
                        )
                    if not isinstance(pred, str) or not pred.strip():
                        raise EngineError(
                            "INVALID_FACT_BASE",
                            f"facts[{idx}] ('{fid}') relations[{ridx}] missing 'type'/'predicate'.",
                        )
                    entry_rel: dict[str, Any] = {
                        "type": pred.strip(),
                        "target_fact_id": tgt.strip(),
                    }
                    if isinstance(rel.get("note"), str) and rel["note"].strip():
                        entry_rel["note"] = rel["note"].strip()
                    norm_rels.append(entry_rel)
                norm_fact["relations"] = norm_rels
            norm_fact["confidence"] = _validated_confidence(fact, idx, fid)
        elif kind == "timing":
            for req_f in ("system", "trigger"):
                val = fact.get(req_f)
                if not isinstance(val, str) or not val.strip():
                    raise EngineError(
                        "INVALID_FACT_BASE",
                        f"facts[{idx}] ('{fid}') timing fact missing required non-empty '{req_f}'.",
                    )
                norm_fact[req_f] = val.strip()
            for opt_f in ("artifact", "where", "channel", "system_ref"):
                if opt_f in fact and fact[opt_f] is not None:
                    val = fact[opt_f]
                    if not isinstance(val, str) or not val.strip():
                        raise EngineError(
                            "INVALID_FACT_BASE",
                            f"facts[{idx}] ('{fid}') '{opt_f}' must be a non-empty string.",
                        )
                    norm_fact[opt_f] = val.strip()
            norm_fact["confidence"] = _validated_confidence(fact, idx, fid)
        else:
            # qualitative: unit and numeric value are optional; require allowed_wording or statement/claim/value
            if isinstance(fact.get("unit"), str):
                norm_fact["unit"] = fact["unit"].strip()
            has_wording = bool(norm_fact.get("allowed_wording"))
            has_text = any(
                isinstance(fact.get(k), str) and fact[k].strip()
                for k in ("statement", "claim", "value")
            )
            if not has_wording and not has_text:
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"facts[{idx}] ('{fid}') qualitative fact requires non-empty allowed_wording or statement/claim/value.",
                )

        norm_facts.append(norm_fact)

    # Cross-fact reference checks (entity.relations[].target_fact_id & timing.system_ref)
    for idx, nf in enumerate(norm_facts):
        fid = nf["fact_id"]
        if nf["kind"] == "entity" and nf.get("relations"):
            for rel in nf["relations"]:
                if rel["target_fact_id"] not in seen_fact_ids:
                    raise EngineError(
                        "INVALID_FACT_BASE",
                        f"facts[{idx}] ('{fid}') relation references unknown target_fact_id {rel['target_fact_id']!r}.",
                    )
        if nf["kind"] == "timing" and nf.get("system_ref"):
            if nf["system_ref"] not in seen_fact_ids:
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"facts[{idx}] ('{fid}') system_ref references unknown fact_id {nf['system_ref']!r}.",
                )

    alignment_raw = fact_base_data.get("alignment") or []
    if not isinstance(alignment_raw, list):
        raise EngineError("INVALID_FACT_BASE", "fact_base.alignment must be a list.")
    norm_alignment: list[dict[str, Any]] = []
    seen_alignment_ids: set[str] = set()
    for aidx, item in enumerate(alignment_raw):
        if not isinstance(item, dict):
            raise EngineError("INVALID_FACT_BASE", f"alignment[{aidx}] must be an object.")
        topic = item.get("topic")
        conclusion = item.get("conclusion")
        if not isinstance(topic, str) or not topic.strip():
            raise EngineError("INVALID_FACT_BASE", f"alignment[{aidx}] missing non-empty 'topic'.")
        if not isinstance(conclusion, str) or not conclusion.strip():
            raise EngineError("INVALID_FACT_BASE", f"alignment[{aidx}] missing non-empty 'conclusion'.")
        refs = item.get("fact_refs") or []
        if not isinstance(refs, list) or not all(isinstance(r, str) and r.strip() for r in refs):
            raise EngineError(
                "INVALID_FACT_BASE",
                f"alignment[{aidx}] fact_refs must be a list of fact_id strings.",
            )
        unknown = sorted({r.strip() for r in refs if r.strip() not in seen_fact_ids})
        if unknown:
            raise EngineError(
                "INVALID_FACT_BASE",
                f"alignment[{aidx}] references unknown fact_id(s): {unknown}.",
            )
        norm_entry: dict[str, Any] = {
            **item,
            "topic": topic.strip(),
            "conclusion": conclusion.strip(),
            "fact_refs": [r.strip() for r in refs],
        }
        if item.get("alignment_id") is not None:
            aid = str(item["alignment_id"]).strip()
            if not aid or aid in seen_alignment_ids:
                raise EngineError(
                    "INVALID_FACT_BASE",
                    f"alignment[{aidx}] has empty or duplicate alignment_id {aid!r}.",
                )
            seen_alignment_ids.add(aid)
            norm_entry["alignment_id"] = aid
        norm_alignment.append(norm_entry)

    raw_brief = fact_base_data.get("brief")
    norm_brief: dict[str, Any] | None = None
    if raw_brief is not None and raw_brief != {}:
        norm_brief = validate_and_normalize_brief(
            raw_brief,
            known_fact_ids=seen_fact_ids,
            default_preset=default_preset,
        )
    elif brief_required:
        raise EngineError(
            "BRIEF_REQUIRED",
            "This run requires a structured 'brief' section in fact_base.json before confirmation.",
        )

    out_payload: dict[str, Any] = {
        "schema_version": str(fact_base_data.get("schema_version", "1.0")),
        "no_external_facts": no_external,
        "sources": norm_sources,
        "facts": norm_facts,
        "alignment": norm_alignment,
    }
    if norm_brief is not None:
        out_payload["brief"] = norm_brief
    return out_payload


def _load_json_dict(path: Path, code: str, label: str) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError(code, f"Corrupt or unreadable {label}: {exc}") from exc
    if not isinstance(data, dict):
        raise EngineError(code, f"{label} must be a JSON object.")
    return data


def _write_human_review_prompt(
    rdir: Path,
    run_id: str,
    fb_sha: str,
    review_token: str,
    norm: dict[str, Any],
    *,
    card_sha: str | None = None,
) -> Path:
    prompt_path = rdir / "fact_base_review_prompt.txt"
    lines = [
        "PPT Expert Fact Base & Alignment Card Human Review Prompt",
        f"run_id: {run_id}",
        f"fact_base_sha256: {fb_sha}",
        *([f"alignment_card_sha256: {card_sha}"] if card_sha else []),
        f"no_external_facts: {norm['no_external_facts']}",
        f"source_count: {len(norm['sources'])}",
        f"fact_count: {len(norm['facts'])}",
        f"has_brief: {bool(norm.get('brief'))}",
        f"review_token: {review_token}",
        "",
        "Human reviewer: verify fact_base_alignment_card.md and fact_base.json, then run:",
        f"  confirm-fact-base --run-id {run_id} --review-token {review_token} --expected-sha256 {fb_sha[:16]}",
        "",
    ]
    atomic_write_text(prompt_path, "\n".join(lines))
    return prompt_path


def save_fact_base(
    workspace_root: str | Path,
    run_id: str,
    fact_base_data: dict[str, Any],
) -> dict[str, Any]:
    """Validate and persist fact_base.json; invalidate prior confirmation and plan confirmation on change."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        if state.get("stage") == "needs_human":
            raise EngineError(
                "REWORK_CAP_EXCEEDED",
                "Run is in 'needs_human' state; fact_base edits cannot clear the circuit breaker.",
            )

        brief_required = state.get("brief_gate") == "required" or state.get("run_schema") == "7.1"
        default_preset = str(state.get("preset_id") or "consulting-async")
        norm = _validate_fact_base_payload(
            fact_base_data,
            brief_required=brief_required,
            default_preset=default_preset,
        )
        new_sha = canonical_fact_base_sha256(norm)

        fb_path = rdir / "fact_base.json"
        review_path = rdir / "fact_base_review.json"
        prev_sha: str | None = None
        if fb_path.is_file():
            prev_doc = _load_json_dict(fb_path, "INVALID_FACT_BASE", "fact_base.json")
            prev_sha = canonical_fact_base_sha256(prev_doc)

        changed = prev_sha is None or prev_sha != new_sha
        review_token = generate_review_token()
        review_tok_sha = token_sha256(review_token)
        card_md, card_sha = render_alignment_card(run_id, norm, new_sha)
        card_path = rdir / "fact_base_alignment_card.md"
        atomic_write_text(card_path, card_md)

        fact_doc = {
            **norm,
            "run_id": run_id,
            "fact_base_sha256": new_sha,
            "alignment_card_sha256": card_sha,
            "review_token_sha256": review_tok_sha,
            "saved_at": _utc_now(),
        }
        atomic_write_json(fb_path, fact_doc)
        prompt_path = _write_human_review_prompt(
            rdir, run_id, new_sha, review_token, norm, card_sha=card_sha
        )

        invalidated_plan = False
        if changed:
            review_path.unlink(missing_ok=True)
            state.pop("confirmed_fact_base_sha256", None)
            state.pop("confirmed_alignment_card_sha256", None)
            state.pop("confirmed_plan_sha256", None)
            plan_path = rdir / "storyline_plan.json"
            if plan_path.is_file():
                try:
                    plan_doc = _load_json_dict(plan_path, "INVALID_PLAN", "storyline_plan.json")
                except EngineError:
                    plan_doc = None
                if plan_doc is not None and plan_doc.get("confirmed_at") is not None:
                    plan_doc["confirmed_at"] = None
                    atomic_write_json(plan_path, plan_doc)
                    invalidated_plan = True
                if state.get("stage") not in {"frozen", "planned"}:
                    state["stage"] = "planned"
            elif state.get("stage") != "frozen":
                state["stage"] = "frozen"
            invalidate_build_state(rdir, state)
            save_run_state(rdir, state)

        # AC-43: Never return plaintext review_token in tool JSON response.
        return {
            "ok": True,
            "run_id": run_id,
            "fact_base_path": str(fb_path),
            "fact_base_sha256": new_sha,
            "alignment_card_path": str(card_path),
            "alignment_card_sha256": card_sha,
            "review_prompt_path": str(prompt_path),
            "no_external_facts": norm["no_external_facts"],
            "has_brief": bool(norm.get("brief")),
            "source_count": len(norm["sources"]),
            "fact_count": len(norm["facts"]),
            "confirmed": False if changed else review_path.is_file(),
            "invalidated_plan_confirmation": invalidated_plan,
        }


def confirm_fact_base(
    workspace_root: str | Path,
    run_id: str,
    review_token: str,
    *,
    expected_sha256: str | None = None,
) -> dict[str, Any]:
    """Validate review_token, alignment card integrity, optional expected_sha256, and record attestation."""
    if not isinstance(review_token, str) or not review_token.strip():
        raise EngineError("INVALID_REVIEW_TOKEN", "review_token must be a non-empty string.")

    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        fb_path = rdir / "fact_base.json"
        if not fb_path.is_file():
            raise EngineError("FACT_BASE_NOT_FOUND", "fact_base.json does not exist for this run.")

        fact_doc = _load_json_dict(fb_path, "INVALID_FACT_BASE", "fact_base.json")
        brief_required = state.get("brief_gate") == "required" or state.get("run_schema") == "7.1"
        if brief_required and not (isinstance(fact_doc.get("brief"), dict) and fact_doc["brief"]):
            raise EngineError(
                "BRIEF_REQUIRED",
                "This run requires a structured 'brief' section in fact_base.json before confirmation.",
            )

        low_confidence = sorted(
            str(f.get("fact_id") or "")
            for f in fact_doc.get("facts", [])
            if isinstance(f, dict) and str(f.get("confidence") or "").strip().lower() == "low"
        )
        if low_confidence:
            raise EngineError(
                "FACT_LOW_CONFIDENCE",
                f"fact_base contains {len(low_confidence)} low-confidence fact(s): {', '.join(low_confidence)}; "
                "human-verify and raise confidence before confirming.",
                {"fact_ids": low_confidence},
            )

        brief_doc = fact_doc.get("brief")
        if isinstance(brief_doc, dict):
            blocking_oq = [
                q.get("question")
                for q in (brief_doc.get("open_questions") or [])
                if isinstance(q, dict) and q.get("blocking", True)
            ]
            if blocking_oq:
                raise EngineError(
                    "BRIEF_BLOCKING_QUESTIONS",
                    f"Brief has {len(blocking_oq)} unresolved blocking open_question(s); resolve before confirming.",
                    {"open_questions": blocking_oq},
                )

        fb_sha = canonical_fact_base_sha256(fact_doc)
        if expected_sha256 is not None:
            exp = str(expected_sha256).strip().lower()
            if len(exp) < 12 or not fb_sha.startswith(exp):
                raise EngineError(
                    "FACT_BASE_SHA_MISMATCH",
                    f"expected_sha256 {expected_sha256!r} does not match current fact_base_sha256 {fb_sha!r}.",
                    {"expected_sha256": expected_sha256, "actual_sha256": fb_sha},
                )

        stored_card_sha = fact_doc.get("alignment_card_sha256")
        card_path = rdir / "fact_base_alignment_card.md"
        if stored_card_sha:
            if not card_path.is_file():
                raise EngineError(
                    "ALIGNMENT_CARD_DRIFT",
                    "fact_base_alignment_card.md is missing; re-save fact_base before confirming.",
                )
            import hashlib

            disk_card_sha = hashlib.sha256(card_path.read_bytes()).hexdigest()
            _, recomputed_card_sha = render_alignment_card(run_id, fact_doc, fb_sha)
            if disk_card_sha != stored_card_sha or recomputed_card_sha != stored_card_sha:
                raise EngineError(
                    "ALIGNMENT_CARD_DRIFT",
                    "fact_base_alignment_card.md or fact_base.json drifted after save-fact-base; re-save and review before confirming.",
                    {
                        "stored_card_sha256": stored_card_sha,
                        "disk_card_sha256": disk_card_sha,
                        "recomputed_card_sha256": recomputed_card_sha,
                    },
                )

        expected_token_sha = str(fact_doc.get("review_token_sha256") or "")
        if not expected_token_sha and fact_doc.get("review_token"):
            expected_token_sha = token_sha256(str(fact_doc["review_token"]))

        review_path = rdir / "fact_base_review.json"
        att_doc = record_attestation(
            review_path,
            subject_kind="fact_base",
            subject_sha256=fb_sha,
            revision=str(state.get("revision", 1)),
            review_token=review_token.strip(),
            expected_token_sha256=expected_token_sha,
        )
        confirmed_at = str(att_doc.get("attested_at") or att_doc.get("confirmed_at") or _utc_now())
        state["confirmed_fact_base_sha256"] = fb_sha
        if stored_card_sha:
            state["confirmed_alignment_card_sha256"] = stored_card_sha
        save_run_state(rdir, state)

        return {
            "ok": True,
            "run_id": run_id,
            "confirmed_fact_base_sha256": fb_sha,
            **({"confirmed_alignment_card_sha256": stored_card_sha} if stored_card_sha else {}),
            "confirmed_at": confirmed_at,
            "review_path": str(review_path),
        }


def verify_plan_facts(
    rdir: Path,
    plan_doc: dict[str, Any],
    run_state: dict[str, Any] | None = None,
) -> dict[str, Any] | None:
    """Verify fact_base.json confirmation and plan evidence_refs consistency.

    In v5 runs (run_schema == '5.0' or fact_gate == 'required'), a missing fact_base.json
    raises FACT_BASE_NOT_CONFIRMED (fail-closed, AC-42). Only legacy v4 fixtures without
    the v5 marker return None when fact_base.json is absent.
    """
    state = run_state
    if state is None and (rdir / "run_state.json").is_file():
        try:
            state = load_run_state(rdir)
        except Exception:
            state = None
    is_v5_required = isinstance(state, dict) and (
        state.get("run_schema") in {"5.0", "7.1"} or state.get("fact_gate") == "required"
    )

    fb_path = rdir / "fact_base.json"
    if not fb_path.is_file():
        if is_v5_required:
            raise EngineError(
                "FACT_BASE_NOT_CONFIRMED",
                "fact_base.json is missing for v5 run; save and confirm fact_base first.",
            )
        return None

    fact_doc = _load_json_dict(fb_path, "INVALID_FACT_BASE", "fact_base.json")
    fb_sha = canonical_fact_base_sha256(fact_doc)

    review_path = rdir / "fact_base_review.json"
    if not review_path.is_file():
        raise EngineError(
            "FACT_BASE_NOT_CONFIRMED",
            "fact_base.json exists but fact_base_review.json is missing; run confirm-fact-base first.",
        )

    ok, _, err_msg = verify_attestation(review_path, subject_kind="fact_base", subject_sha256=fb_sha)
    if not ok:
        raise EngineError(
            "FACT_BASE_NOT_CONFIRMED",
            err_msg or "fact_base_review.json does not match current fact_base.json SHA-256; re-run confirm-fact-base.",
        )

    facts_by_id: dict[str, dict[str, Any]] = {}
    for fact in fact_doc.get("facts", []):
        if isinstance(fact, dict) and fact.get("fact_id"):
            facts_by_id[str(fact["fact_id"]).strip()] = fact

    for slide in plan_doc.get("slides", []):
        if not isinstance(slide, dict):
            continue
        sid = str(slide.get("slide_id") or "")
        ev_refs = slide.get("evidence_refs") or []
        if not isinstance(ev_refs, list):
            continue
        for ridx, ref in enumerate(ev_refs):
            if not isinstance(ref, dict):
                continue
            fid = str(ref.get("fact_id") or "").strip()
            fact = facts_by_id.get(fid)
            if fact is None:
                raise EngineError(
                    "EVIDENCE_MISMATCH",
                    f"Slide '{sid}' evidence_refs[{ridx}] references unknown fact_id '{fid}'.",
                    {"slide_id": sid, "fact_id": fid},
                )
            kind = str(fact.get("kind") or "quantitative").strip()

            for field in ("period", "source_ref"):
                if field == "period" and kind in {"entity", "timing"}:
                    if not ref.get("period") and not fact.get("period"):
                        continue
                p_val = str(ref.get(field) or "").strip()
                f_val = str(fact.get(field) or "").strip()
                if p_val != f_val:
                    raise EngineError(
                        "EVIDENCE_MISMATCH",
                        f"Slide '{sid}' fact '{fid}' {field} {p_val!r} != fact_base {f_val!r}.",
                        {"slide_id": sid, "fact_id": fid, "field": field, "plan": p_val, "fact_base": f_val},
                    )

            if kind in {"quantitative", "threshold"}:
                p_unit = str(ref.get("unit") or "").strip()
                f_unit = str(fact.get("unit") or "").strip()
                if p_unit != f_unit:
                    raise EngineError(
                        "EVIDENCE_MISMATCH",
                        f"Slide '{sid}' fact '{fid}' unit {p_unit!r} != fact_base {f_unit!r}.",
                        {"slide_id": sid, "fact_id": fid, "field": "unit", "plan": p_unit, "fact_base": f_unit},
                    )
                ref_val = _safe_float(ref.get("value"), f"Slide '{sid}' fact '{fid}' plan value")
                fact_val = _safe_float(fact.get("value"), f"Fact '{fid}' value")
                if abs(ref_val - fact_val) > 1e-6:
                    raise EngineError(
                        "EVIDENCE_MISMATCH",
                        f"Slide '{sid}' fact '{fid}' value {ref_val} != fact_base value {fact_val}.",
                        {"slide_id": sid, "fact_id": fid, "plan_value": ref_val, "fact_value": fact_val},
                    )
                if kind == "threshold" and fact.get("comparator") and ref.get("comparator") is not None:
                    p_comp = str(ref.get("comparator") or "").strip()
                    f_comp = str(fact.get("comparator") or "").strip()
                    if p_comp != f_comp:
                        raise EngineError(
                            "EVIDENCE_MISMATCH",
                            f"Slide '{sid}' fact '{fid}' comparator {p_comp!r} != fact_base {f_comp!r}.",
                            {"slide_id": sid, "fact_id": fid, "field": "comparator", "plan": p_comp, "fact_base": f_comp},
                        )
            else:
                # qualitative
                if fact.get("unit") and ref.get("unit") is not None:
                    p_unit = str(ref.get("unit") or "").strip()
                    f_unit = str(fact.get("unit") or "").strip()
                    if p_unit != f_unit:
                        raise EngineError(
                            "EVIDENCE_MISMATCH",
                            f"Slide '{sid}' fact '{fid}' unit {p_unit!r} != fact_base {f_unit!r}.",
                        )
                allowed_wording = fact.get("allowed_wording") or []
                if allowed_wording and ref.get("wording") is not None:
                    wording = str(ref.get("wording") or "").strip()
                    if wording not in [str(w).strip() for w in allowed_wording]:
                        raise EngineError(
                            "EVIDENCE_MISMATCH",
                            f"Slide '{sid}' fact '{fid}' wording {wording!r} not in allowed_wording.",
                            {"slide_id": sid, "fact_id": fid, "wording": wording, "allowed_wording": allowed_wording},
                        )

    return {
        "fact_base_sha256": fb_sha,
        "no_external_facts": bool(fact_doc.get("no_external_facts", False)),
        "fact_count": len(facts_by_id),
    }


def get_fact_base_status(rdir: Path) -> dict[str, Any] | None:
    """Return read-only fact_base status summary if fact_base.json exists, else None."""
    fb_path = rdir / "fact_base.json"
    if not fb_path.is_file():
        return None
    fact_doc = _load_json_dict(fb_path, "INVALID_FACT_BASE", "fact_base.json")
    fb_sha = canonical_fact_base_sha256(fact_doc)
    review_path = rdir / "fact_base_review.json"
    confirmed = False
    confirmed_at = None
    if review_path.is_file():
        try:
            ok, rev_doc, _ = verify_attestation(review_path, subject_kind="fact_base", subject_sha256=fb_sha)
            if ok and isinstance(rev_doc, dict):
                confirmed = True
                confirmed_at = rev_doc.get("attested_at") or rev_doc.get("confirmed_at")
        except EngineError:
            confirmed = False
    return {
        "exists": True,
        "confirmed": confirmed,
        "fact_base_sha256": fb_sha,
        "no_external_facts": bool(fact_doc.get("no_external_facts", False)),
        "source_count": len(fact_doc.get("sources", [])),
        "fact_count": len(fact_doc.get("facts", [])),
        **({"confirmed_at": confirmed_at} if confirmed_at else {}),
    }


def check_banned_wording(rdir: Path, plan_doc: dict[str, Any]) -> None:
    """Reject plan audience-facing text hitting entity never[] or brief banned_phrases (BANNED_WORDING).

    No-op when fact_base.json is absent (legacy v4 runs) or declares no banned phrases.
    """
    from .semantic_bindings import check_plan_banned_wording

    fb_path = rdir / "fact_base.json"
    if not fb_path.is_file():
        return
    fact_doc = _load_json_dict(fb_path, "INVALID_FACT_BASE", "fact_base.json")
    hits = check_plan_banned_wording(fact_doc, plan_doc)
    if hits:
        first = hits[0]
        raise EngineError(
            "BANNED_WORDING",
            f"Slide '{first['slide_id']}' uses banned wording '{first['banned_phrase']}' from '{first['fact_id']}'.",
            first,
        )
