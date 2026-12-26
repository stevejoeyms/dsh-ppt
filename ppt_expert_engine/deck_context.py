"""Tiered whole-deck context builder for get-slide-brief and slide semantic lineage checks.

Prevents long-session drift and stale-slide reuse after brief/fact/plan edits:
- P0 (Pinned, NEVER truncated): core_thesis, audience, out_of_scope, full banned_wording,
  page bound_facts, and binding_hints.
- P1 (Narrative): storyline_arc, adjacent slides, compact deck_outline.
- P2 (Reference): alignment_notes and global entity/timing summaries (budget-capped).
- STALE_SLIDE_CONTEXT: deterministic per-slide context_sha256 verified at build-pptx / qa-gate.
"""

from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Any

from .errors import EngineError
from .security import canonical_sha256
from .semantic_bindings import collect_banned_phrases, fact_canonical_values

CONTEXT_ALGORITHM_VERSION = "7.1.0"
DEFAULT_MAX_CONTEXT_TOKENS = 1600


def estimate_tokens(obj: Any) -> int:
    """Deterministic, zero-dependency Unicode-aware token estimator."""
    raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    cjk_or_non_ascii = 0
    ascii_chars = 0
    for ch in raw:
        if ord(ch) >= 0x2E80:
            cjk_or_non_ascii += 1
        else:
            ascii_chars += 1
    return cjk_or_non_ascii + math.ceil(ascii_chars / 4.0)


def _extract_slide_fact_ids(slide_entry: dict[str, Any]) -> list[str]:
    ordered: list[str] = []
    seen: set[str] = set()

    def _add(raw: Any) -> None:
        if isinstance(raw, str) and raw.strip():
            fid = raw.strip()
            if fid not in seen:
                seen.add(fid)
                ordered.append(fid)

    for ref in slide_entry.get("fact_refs") or []:
        if isinstance(ref, str):
            _add(ref)
        elif isinstance(ref, dict):
            _add(ref.get("fact_id"))
    for ref in slide_entry.get("evidence_refs") or []:
        if isinstance(ref, dict):
            _add(ref.get("fact_id"))
    for rb in slide_entry.get("required_bindings") or []:
        if isinstance(rb, dict):
            _add(rb.get("fact_id"))
    return ordered


def _build_binding_hints(
    slide_entry: dict[str, Any],
    facts_by_id: dict[str, dict[str, Any]],
    bound_fact_ids: list[str],
) -> list[dict[str, Any]]:
    hints: list[dict[str, Any]] = []
    seen_keys: set[tuple[str, str | None]] = set()

    def _add_hint(fid: str, field: str | None, required: bool) -> None:
        key = (fid, field)
        if key in seen_keys:
            return
        fact = facts_by_id.get(fid)
        if fact is None:
            return
        seen_keys.add(key)
        if field and isinstance(fact.get(field), str) and fact[field].strip():
            canon = [fact[field].strip()]
        else:
            canon = sorted(fact_canonical_values(fact))
        sample_val = canon[0] if canon else ""
        attrs = f'data-fact-id="{fid}"'
        if field:
            attrs += f' data-fact-field="{field}"'
        if sample_val:
            attrs += f' data-fact-value="{sample_val}"'
        hints.append(
            {
                "fact_id": fid,
                "field": field,
                "required": required,
                "canonical_values": canon[:6],
                "recommended_svg_attrs": attrs,
            }
        )

    for rb in slide_entry.get("required_bindings") or []:
        if isinstance(rb, dict) and rb.get("fact_id"):
            fid = str(rb["fact_id"]).strip()
            field = str(rb.get("field") or "").strip() or None
            _add_hint(fid, field, required=True)

    for fid in bound_fact_ids:
        fact = facts_by_id.get(fid)
        if fact is None:
            continue
        default_field: str | None = None
        if fact.get("kind") == "timing" and fact.get("trigger"):
            default_field = "trigger"
        elif fact.get("kind") == "entity" and fact.get("term"):
            default_field = "term"
        _add_hint(fid, default_field, required=False)

    return hints


def _compact_fact_summary(fact: dict[str, Any]) -> dict[str, Any]:
    kind = str(fact.get("kind") or "quantitative")
    out: dict[str, Any] = {"fact_id": fact.get("fact_id"), "kind": kind}
    if kind == "entity":
        out["term"] = fact.get("term")
        out["refers_to"] = fact.get("refers_to")
        if fact.get("say"):
            out["say"] = fact["say"]
        if fact.get("never"):
            out["never"] = fact["never"]
    elif kind == "timing":
        out["system"] = fact.get("system")
        out["trigger"] = fact.get("trigger")
        if fact.get("artifact"):
            out["artifact"] = fact["artifact"]
    elif kind in {"quantitative", "threshold"}:
        out["value"] = fact.get("value")
        out["unit"] = fact.get("unit")
        if fact.get("period"):
            out["period"] = fact["period"]
    else:
        out["statement"] = fact.get("statement") or fact.get("claim") or fact.get("value")
    return out


def _slide_summary(slide: dict[str, Any] | None) -> dict[str, Any] | None:
    if not isinstance(slide, dict):
        return None
    return {
        "slide_id": slide.get("slide_id"),
        "seq": slide.get("seq"),
        "title": slide.get("title"),
        "core_message": slide.get("core_message"),
        "arc_id": slide.get("arc_id"),
        "story_role": slide.get("story_role"),
    }


def _expand_slide_fact_ids(
    bound_ids: list[str],
    facts_by_id: dict[str, dict[str, Any]],
) -> list[str]:
    expanded = list(bound_ids)
    for fid in bound_ids:
        f = facts_by_id.get(fid)
        if not f:
            continue
        sref = f.get("system_ref")
        if isinstance(sref, str) and sref in facts_by_id and sref not in expanded:
            expanded.append(sref)
        for rel in f.get("relations") or []:
            if isinstance(rel, dict):
                tgt = rel.get("target_fact_id")
                if isinstance(tgt, str) and tgt in facts_by_id and tgt not in expanded:
                    expanded.append(tgt)
    return expanded


def compute_slide_context_sha256(
    contract: dict[str, Any],
    fact_doc: dict[str, Any] | None,
    plan_doc: dict[str, Any],
    slide_id: str,
) -> str:
    """Deterministic semantic dependency digest for one slide (drives STALE_SLIDE_CONTEXT)."""
    slides = [s for s in (plan_doc.get("slides") or []) if isinstance(s, dict)]
    ordered = sorted(slides, key=lambda s: (s.get("seq", 10**9), str(s.get("slide_id", ""))))
    idx = next((i for i, s in enumerate(ordered) if s.get("slide_id") == slide_id), -1)
    if idx < 0:
        raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{slide_id}' not found in plan.")
    slide_entry = ordered[idx]
    prev_slide = ordered[idx - 1] if idx > 0 else None
    next_slide = ordered[idx + 1] if idx + 1 < len(ordered) else None

    facts_by_id = {
        str(f["fact_id"]).strip(): f
        for f in ((fact_doc or {}).get("facts") or [])
        if isinstance(f, dict) and f.get("fact_id")
    }
    bound_ids = _extract_slide_fact_ids(slide_entry)
    expanded_ids = _expand_slide_fact_ids(bound_ids, facts_by_id)
    bound_facts = [facts_by_id[fid] for fid in expanded_ids if fid in facts_by_id]

    brief = (fact_doc or {}).get("brief") if isinstance((fact_doc or {}).get("brief"), dict) else {}
    scope = brief.get("scope") if isinstance(brief.get("scope"), dict) else {}
    claims_by_id = {
        str(c["claim_id"]).strip(): c
        for c in (brief.get("required_claims") or [])
        if isinstance(c, dict) and c.get("claim_id")
    }
    referenced_claims = [
        claims_by_id[str(cid).strip()]
        for cid in (slide_entry.get("claim_refs") or [])
        if str(cid).strip() in claims_by_id
    ]
    arcs = [a for a in (plan_doc.get("storyline_arc") or []) if isinstance(a, dict)]
    cur_arc = next((a for a in arcs if a.get("arc_id") == slide_entry.get("arc_id")), None)
    banned = [raw for _, raw, _ in collect_banned_phrases(fact_doc)]

    payload = {
        "algorithm_version": CONTEXT_ALGORITHM_VERSION,
        "contract_sha256": contract.get("contract_sha256"),
        "slide_id": slide_id,
        "brief_core": {
            "deck_purpose": brief.get("deck_purpose"),
            "language": brief.get("language"),
            "core_thesis": brief.get("core_thesis"),
            "audience": brief.get("audience"),
            "in_scope": scope.get("in_scope") or [],
            "out_of_scope": scope.get("out_of_scope")
            if scope.get("out_of_scope")
            else plan_doc.get("out_of_scope"),
            "tone": brief.get("tone"),
        },
        "banned_wording": banned,
        "slide_plan_entry": slide_entry,
        "bound_facts": bound_facts,
        "referenced_claims": referenced_claims,
        "current_arc": cur_arc,
        "prev_slide": _slide_summary(prev_slide),
        "next_slide": _slide_summary(next_slide),
    }
    return canonical_sha256(payload)


def build_slide_deck_context(
    contract: dict[str, Any],
    fact_doc: dict[str, Any] | None,
    plan_doc: dict[str, Any],
    slide_id: str,
    *,
    max_context_tokens: int = DEFAULT_MAX_CONTEXT_TOKENS,
) -> dict[str, Any]:
    """Build tiered, budget-bounded deck_context + binding_hints + context_sha256 for get-slide-brief."""
    slides = [s for s in (plan_doc.get("slides") or []) if isinstance(s, dict)]
    ordered = sorted(slides, key=lambda s: (s.get("seq", 10**9), str(s.get("slide_id", ""))))
    idx = next((i for i, s in enumerate(ordered) if s.get("slide_id") == slide_id), -1)
    if idx < 0:
        raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{slide_id}' not found in plan.")
    slide_entry = ordered[idx]
    prev_slide = ordered[idx - 1] if idx > 0 else None
    next_slide = ordered[idx + 1] if idx + 1 < len(ordered) else None

    facts_by_id = {
        str(f["fact_id"]).strip(): f
        for f in ((fact_doc or {}).get("facts") or [])
        if isinstance(f, dict) and f.get("fact_id")
    }
    bound_ids = _extract_slide_fact_ids(slide_entry)
    expanded_ids = _expand_slide_fact_ids(bound_ids, facts_by_id)

    bound_facts = [facts_by_id[fid] for fid in expanded_ids if fid in facts_by_id]
    binding_hints = _build_binding_hints(slide_entry, facts_by_id, bound_ids)
    banned_wording = [raw for _, raw, _ in collect_banned_phrases(fact_doc)]

    brief = (fact_doc or {}).get("brief") if isinstance((fact_doc or {}).get("brief"), dict) else {}
    scope = brief.get("scope") if isinstance(brief.get("scope"), dict) else {}
    tone = brief.get("tone") if isinstance(brief.get("tone"), dict) else {}
    deck_brief_core = {
        "deck_purpose": brief.get("deck_purpose"),
        "language": brief.get("language", "zh-CN"),
        "core_thesis": brief.get("core_thesis"),
        "audience": brief.get("audience"),
        "in_scope": scope.get("in_scope") or [],
        "out_of_scope": scope.get("out_of_scope") or plan_doc.get("out_of_scope") or [],
        "tone_preset": tone.get("preset", contract.get("preset_id", "consulting-async")),
        "tone_samples": (tone.get("samples") or [])[:3],
    }

    # P0 (Pinned — NEVER truncated)
    deck_context: dict[str, Any] = {
        "algorithm_version": CONTEXT_ALGORITHM_VERSION,
        "deck_brief_core": deck_brief_core,
        "banned_wording": banned_wording,
        "bound_facts": bound_facts,
        "binding_hints": binding_hints,
    }
    truncated_sections: list[str] = []

    # P1: storyline_arc + adjacent_slides + deck_outline
    arcs = [a for a in (plan_doc.get("storyline_arc") or []) if isinstance(a, dict)]
    cur_arc_id = slide_entry.get("arc_id")
    arc_view = [
        {**a, "is_current": bool(cur_arc_id and a.get("arc_id") == cur_arc_id)}
        for a in arcs
    ]
    adjacent = {
        "prev": _slide_summary(prev_slide),
        "next": _slide_summary(next_slide),
    }
    full_outline = [
        {
            "slide_id": s.get("slide_id"),
            "seq": s.get("seq"),
            "title": s.get("title"),
            "arc_id": s.get("arc_id"),
            "story_role": s.get("story_role"),
            "is_current": s.get("slide_id") == slide_id,
        }
        for s in ordered
    ]

    deck_context["storyline_arc"] = arc_view
    deck_context["adjacent_slides"] = adjacent

    if len(full_outline) > 60 and estimate_tokens({**deck_context, "deck_outline": full_outline}) > max_context_tokens:
        window_indices = set(range(0, 3)) | set(range(max(0, idx - 3), min(len(ordered), idx + 4))) | set(range(max(0, len(ordered) - 3), len(ordered)))
        deck_context["deck_outline"] = [full_outline[i] for i in sorted(window_indices)]
        truncated_sections.append("deck_outline")
    else:
        deck_context["deck_outline"] = full_outline

    # P2: alignment_notes & global_entity_timing_summary (added only within remaining budget)
    alignments = [a for a in ((fact_doc or {}).get("alignment") or []) if isinstance(a, dict)]
    bound_id_set = set(expanded_ids)
    alignments_sorted = sorted(
        alignments,
        key=lambda a: (0 if (set(a.get("fact_refs") or []) & bound_id_set) else 1),
    )
    global_summary = [
        _compact_fact_summary(f)
        for fid, f in facts_by_id.items()
        if fid not in bound_id_set and str(f.get("kind") or "") in {"entity", "timing"}
    ]

    for sec_name, sec_val in (
        ("alignment_notes", alignments_sorted),
        ("global_entity_timing_summary", global_summary),
    ):
        if not sec_val:
            deck_context[sec_name] = []
            continue
        candidate = {**deck_context, sec_name: sec_val}
        if estimate_tokens(candidate) <= max_context_tokens:
            deck_context[sec_name] = sec_val
        else:
            fitted: list[Any] = []
            for item in sec_val:
                if estimate_tokens({**deck_context, sec_name: [*fitted, item]}) <= max_context_tokens:
                    fitted.append(item)
                else:
                    break
            deck_context[sec_name] = fitted
            truncated_sections.append(sec_name)

    used_tokens = estimate_tokens(deck_context)
    ctx_sha = compute_slide_context_sha256(contract, fact_doc, plan_doc, slide_id)
    return {
        "deck_context": deck_context,
        "binding_hints": binding_hints,
        "context_sha256": ctx_sha,
        "token_budget": {
            "limit": max_context_tokens,
            "used": used_tokens,
            "truncated_sections": truncated_sections,
        },
    }


def find_stale_slides(
    rdir: Path,
    contract: dict[str, Any],
    fact_doc: dict[str, Any] | None,
    plan_doc: dict[str, Any],
    active_slides: list[tuple[str, Path]],
) -> list[dict[str, Any]]:
    """Detect compiled slides whose recorded semantic context_sha256 no longer matches current state.

    Historical pages whose meta.json does not record context_sha256 are smoothly skipped.
    """
    stale: list[dict[str, Any]] = []
    for sid, _ in active_slides:
        meta_path = rdir / "pages" / sid / "meta.json"
        if not meta_path.is_file():
            continue
        try:
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
        except Exception:
            continue
        if not isinstance(meta, dict):
            continue
        recorded_ctx = meta.get("semantic_context_sha256") or meta.get("context_sha256")
        if not recorded_ctx:
            continue
        expected_ctx = compute_slide_context_sha256(contract, fact_doc, plan_doc, sid)
        if recorded_ctx != expected_ctx:
            stale.append(
                {
                    "slide_id": sid,
                    "recorded_context_sha256": recorded_ctx,
                    "expected_context_sha256": expected_ctx,
                }
            )
    return stale
