"""Universal, domain-agnostic Deck Brief schema, One-Page Alignment Card renderer, and UI descriptor.

SSOT stored inside fact_base.json["brief"] so Brief + Facts share the single
confirm-fact-base gate and canonical_fact_base_sha256 invalidation chain.
"""

from __future__ import annotations

import hashlib
import re
from typing import Any

from .errors import EngineError
from .semantic_bindings import collect_banned_phrases

BRIEF_SCHEMA_VERSION = "1.0"
VALID_DECK_PURPOSES = frozenset(
    {"decision", "proposal", "review", "analysis", "explanatory", "pitch", "custom"}
)
VALID_KNOWLEDGE_LEVELS = frozenset({"executive", "domain_peer", "technical", "mixed"})
VALID_CLAIM_PRIORITIES = frozenset({"must", "should"})
_PACK_ID_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{0,63}$")


def _clean_str_list(raw: Any, label: str, *, allow_empty: bool = True) -> list[str]:
    if raw is None:
        if allow_empty:
            return []
        raise EngineError("INVALID_BRIEF", f"{label} must be a non-empty list of strings.")
    if not isinstance(raw, list) or not all(isinstance(x, str) and x.strip() for x in raw):
        raise EngineError("INVALID_BRIEF", f"{label} must be a list of non-empty strings.")
    out = [x.strip() for x in raw]
    if not allow_empty and not out:
        raise EngineError("INVALID_BRIEF", f"{label} must be non-empty.")
    return out


def validate_and_normalize_brief(
    raw_brief: Any,
    *,
    known_fact_ids: set[str],
    default_preset: str = "consulting-async",
) -> dict[str, Any]:
    """Validate and normalize fact_base.json['brief'] into a canonical universal structure."""
    if not isinstance(raw_brief, dict):
        raise EngineError("INVALID_BRIEF", "fact_base.brief must be a JSON object.")

    core_thesis = raw_brief.get("core_thesis") or raw_brief.get("deck_thesis")
    if not isinstance(core_thesis, str) or not core_thesis.strip():
        raise EngineError(
            "INVALID_BRIEF",
            "brief requires non-empty 'core_thesis' (single-sentence core takeaway).",
        )

    purpose = str(raw_brief.get("deck_purpose") or raw_brief.get("purpose") or "decision").strip().lower()
    if purpose not in VALID_DECK_PURPOSES:
        raise EngineError(
            "INVALID_BRIEF",
            f"brief.deck_purpose {purpose!r} must be one of {sorted(VALID_DECK_PURPOSES)}.",
        )

    language = str(raw_brief.get("language") or "zh-CN").strip() or "zh-CN"

    aud_raw = raw_brief.get("audience")
    if not isinstance(aud_raw, dict):
        raise EngineError("INVALID_BRIEF", "brief.audience must be an object with 'primary' and 'decision_needed'.")
    primary = aud_raw.get("primary")
    if isinstance(primary, list):
        primary_str = ", ".join(str(x).strip() for x in primary if isinstance(x, str) and x.strip())
    elif isinstance(primary, str):
        primary_str = primary.strip()
    else:
        primary_str = ""
    if not primary_str:
        raise EngineError("INVALID_BRIEF", "brief.audience.primary must be non-empty.")
    decision_needed = aud_raw.get("decision_needed") or raw_brief.get("desired_outcome")
    if not isinstance(decision_needed, str) or not decision_needed.strip():
        raise EngineError("INVALID_BRIEF", "brief.audience.decision_needed must be a non-empty string.")
    norm_aud: dict[str, Any] = {
        "primary": primary_str,
        "decision_needed": decision_needed.strip(),
    }
    if isinstance(aud_raw.get("context"), str) and aud_raw["context"].strip():
        norm_aud["context"] = aud_raw["context"].strip()
    if isinstance(aud_raw.get("decision_scenario"), str) and aud_raw["decision_scenario"].strip():
        norm_aud["decision_scenario"] = aud_raw["decision_scenario"].strip()
    if aud_raw.get("knowledge_level") is not None:
        kl = str(aud_raw["knowledge_level"]).strip().lower()
        if kl not in VALID_KNOWLEDGE_LEVELS:
            raise EngineError(
                "INVALID_BRIEF",
                f"brief.audience.knowledge_level {kl!r} must be one of {sorted(VALID_KNOWLEDGE_LEVELS)}.",
            )
        norm_aud["knowledge_level"] = kl

    scope_raw = raw_brief.get("scope")
    if not isinstance(scope_raw, dict):
        raise EngineError("INVALID_BRIEF", "brief.scope must be an object with 'out_of_scope'.")
    in_scope = _clean_str_list(scope_raw.get("in_scope"), "brief.scope.in_scope", allow_empty=True)
    out_of_scope = _clean_str_list(scope_raw.get("out_of_scope"), "brief.scope.out_of_scope", allow_empty=False)
    success_criteria = _clean_str_list(
        scope_raw.get("success_criteria"), "brief.scope.success_criteria", allow_empty=True
    )
    norm_scope: dict[str, Any] = {
        "in_scope": in_scope,
        "out_of_scope": out_of_scope,
    }
    if success_criteria:
        norm_scope["success_criteria"] = success_criteria

    # Tone: samples are strictly optional (0..N); default preset inherits run preset.
    tone_raw = raw_brief.get("tone")
    if tone_raw is None:
        tone_raw = {}
    if not isinstance(tone_raw, dict):
        raise EngineError("INVALID_BRIEF", "brief.tone must be an object.")
    preset_val = str(tone_raw.get("preset") or tone_raw.get("preset_ref") or default_preset).strip() or default_preset
    samples = _clean_str_list(tone_raw.get("samples"), "brief.tone.samples", allow_empty=True)
    norm_tone: dict[str, Any] = {"preset": preset_val, "samples": samples}
    if isinstance(tone_raw.get("register"), str) and tone_raw["register"].strip():
        norm_tone["register"] = tone_raw["register"].strip()
    if tone_raw.get("global_never") is not None:
        norm_tone["global_never"] = _clean_str_list(
            tone_raw.get("global_never"), "brief.tone.global_never", allow_empty=True
        )

    # Required claims
    claims_raw = raw_brief.get("required_claims") or []
    if not isinstance(claims_raw, list):
        raise EngineError("INVALID_BRIEF", "brief.required_claims must be a list.")
    norm_claims: list[dict[str, Any]] = []
    seen_claim_ids: set[str] = set()
    for cidx, cl in enumerate(claims_raw):
        if not isinstance(cl, dict):
            raise EngineError("INVALID_BRIEF", f"brief.required_claims[{cidx}] must be an object.")
        cid = cl.get("claim_id")
        stmt = cl.get("statement")
        if not isinstance(cid, str) or not cid.strip():
            raise EngineError("INVALID_BRIEF", f"brief.required_claims[{cidx}] missing non-empty 'claim_id'.")
        cid = cid.strip()
        if cid in seen_claim_ids:
            raise EngineError("INVALID_BRIEF", f"Duplicate claim_id in brief.required_claims: {cid!r}.")
        seen_claim_ids.add(cid)
        if not isinstance(stmt, str) or not stmt.strip():
            raise EngineError("INVALID_BRIEF", f"brief.required_claims[{cidx}] missing non-empty 'statement'.")
        priority = str(cl.get("priority") or "must").strip().lower()
        if priority not in VALID_CLAIM_PRIORITIES:
            raise EngineError(
                "INVALID_BRIEF",
                f"brief.required_claims[{cidx}] invalid priority {priority!r}; expected {sorted(VALID_CLAIM_PRIORITIES)}.",
            )
        frefs = _clean_str_list(cl.get("fact_refs"), f"brief.required_claims[{cidx}].fact_refs", allow_empty=True)
        unknown_refs = sorted(set(frefs) - known_fact_ids)
        if unknown_refs:
            raise EngineError(
                "INVALID_BRIEF",
                f"brief.required_claims[{cidx}] ('{cid}') references unknown fact_id(s): {unknown_refs}.",
            )
        norm_claims.append(
            {
                "claim_id": cid,
                "statement": stmt.strip(),
                "fact_refs": frefs,
                "priority": priority,
            }
        )

    # Constraints
    cons_raw = raw_brief.get("constraints") or {}
    if not isinstance(cons_raw, dict):
        raise EngineError("INVALID_BRIEF", "brief.constraints must be an object.")
    norm_cons: dict[str, Any] = {
        "banned_phrases": _clean_str_list(
            cons_raw.get("banned_phrases"), "brief.constraints.banned_phrases", allow_empty=True
        ),
        "mandatory_disclosures": _clean_str_list(
            cons_raw.get("mandatory_disclosures"), "brief.constraints.mandatory_disclosures", allow_empty=True
        ),
    }
    if isinstance(cons_raw.get("time_horizon"), str) and cons_raw["time_horizon"].strip():
        norm_cons["time_horizon"] = cons_raw["time_horizon"].strip()

    # Open questions (optional; blocking open questions block confirm-fact-base)
    oq_raw = raw_brief.get("open_questions") or []
    if not isinstance(oq_raw, list):
        raise EngineError("INVALID_BRIEF", "brief.open_questions must be a list.")
    norm_oq: list[dict[str, Any]] = []
    for qidx, q in enumerate(oq_raw):
        if isinstance(q, str) and q.strip():
            norm_oq.append({"question": q.strip(), "blocking": True})
        elif isinstance(q, dict) and isinstance(q.get("question"), str) and q["question"].strip():
            norm_oq.append(
                {
                    "question": q["question"].strip(),
                    "blocking": bool(q.get("blocking", True)),
                }
            )
        else:
            raise EngineError("INVALID_BRIEF", f"brief.open_questions[{qidx}] must be a non-empty string or object.")

    # Forward-compatibility extension slots
    packs = _clean_str_list(raw_brief.get("glossary_packs"), "brief.glossary_packs", allow_empty=True)
    for pid in packs:
        if not _PACK_ID_RE.match(pid):
            raise EngineError(
                "INVALID_BRIEF",
                f"brief.glossary_packs contains invalid pack id {pid!r}.",
            )
    extensions = raw_brief.get("extensions")
    if extensions is None:
        extensions = {}
    if not isinstance(extensions, dict):
        raise EngineError("INVALID_BRIEF", "brief.extensions must be a JSON object.")

    out: dict[str, Any] = {
        "brief_schema_version": str(raw_brief.get("brief_schema_version") or BRIEF_SCHEMA_VERSION),
        "deck_purpose": purpose,
        "language": language,
        "core_thesis": core_thesis.strip(),
        "audience": norm_aud,
        "scope": norm_scope,
        "tone": norm_tone,
        "required_claims": norm_claims,
        "constraints": norm_cons,
        "glossary_packs": packs,
        "extensions": extensions,
    }
    if isinstance(raw_brief.get("topic"), str) and raw_brief["topic"].strip():
        out["topic"] = raw_brief["topic"].strip()
    if norm_oq:
        out["open_questions"] = norm_oq
    return out


def render_alignment_card(
    run_id: str,
    fact_doc: dict[str, Any],
    fact_base_sha256: str,
) -> tuple[str, str]:
    """Render deterministic human-readable One-Page Business Alignment Card and return (markdown, sha256)."""
    brief = fact_doc.get("brief") if isinstance(fact_doc.get("brief"), dict) else {}
    facts = [f for f in (fact_doc.get("facts") or []) if isinstance(f, dict)]
    alignments = [a for a in (fact_doc.get("alignment") or []) if isinstance(a, dict)]
    banned = collect_banned_phrases(fact_doc)

    aud = brief.get("audience") if isinstance(brief.get("audience"), dict) else {}
    scope = brief.get("scope") if isinstance(brief.get("scope"), dict) else {}
    tone = brief.get("tone") if isinstance(brief.get("tone"), dict) else {}
    claims = brief.get("required_claims") if isinstance(brief.get("required_claims"), list) else []

    lines: list[str] = [
        f"# Business Alignment Card — `{run_id}`",
        "",
        "## 1. Purpose & Audience",
        f"- **Purpose**: {brief.get('deck_purpose', 'unspecified')}",
        f"- **Language**: {brief.get('language', 'zh-CN')}",
        f"- **Primary Audience**: {aud.get('primary', 'unspecified')}",
        f"- **Decision / Outcome Needed**: {aud.get('decision_needed', 'unspecified')}",
    ]
    if aud.get("context"):
        lines.append(f"- **Audience Context**: {aud['context']}")
    if brief.get("topic"):
        lines.append(f"- **Topic**: {brief['topic']}")

    lines.extend(
        [
            "",
            "## 2. Core Thesis",
            f"> {brief.get('core_thesis', '(not set)')}",
            "",
            "## 3. Scope & Boundaries",
            "- **In Scope**: " + (", ".join(scope.get("in_scope") or []) or "(none specified)"),
            "- **Out of Scope**: " + (", ".join(scope.get("out_of_scope") or []) or "(none specified)"),
        ]
    )
    if scope.get("success_criteria"):
        lines.append("- **Success Criteria**: " + "; ".join(scope["success_criteria"]))

    lines.extend(["", "## 4. Required Claims"])
    if claims:
        lines.append("| claim_id | priority | statement | fact_refs |")
        lines.append("| --- | --- | --- | --- |")
        for cl in claims:
            refs = ", ".join(cl.get("fact_refs") or []) or "-"
            lines.append(
                f"| {cl.get('claim_id', '')} | {cl.get('priority', 'must')} | {cl.get('statement', '')} | {refs} |"
            )
    else:
        lines.append("- (no explicit required claims declared)")

    lines.extend(["", "## 5. Authoritative Facts, Entities & Timings"])
    low_conf = [str(f.get("fact_id") or "") for f in facts if str(f.get("confidence") or "").lower() == "low"]
    if low_conf:
        lines.append(f"- **BLOCKING low-confidence facts**: {', '.join(sorted(low_conf))}")
    if facts:
        for f in facts:
            fid = f.get("fact_id", "")
            kind = f.get("kind", "quantitative")
            conf = f.get("confidence", "medium")
            if kind == "entity":
                desc = f"{f.get('term', '')} -> {f.get('refers_to', '')} ({f.get('entity_kind', '')})"
                if f.get("say"):
                    desc += f" | say: {', '.join(f['say'])}"
            elif kind == "timing":
                desc = f"{f.get('system', '')}: {f.get('trigger', '')}"
                if f.get("artifact"):
                    desc += f" -> {f['artifact']}"
            elif kind in {"quantitative", "threshold"}:
                comp = f"{f.get('comparator')} " if f.get("comparator") else ""
                desc = f"{comp}{f.get('value')} {f.get('unit', '')} ({f.get('period', '')})"
            else:
                desc = str(f.get("statement") or f.get("claim") or f.get("value") or "")
            lines.append(f"- `{fid}` [{kind}, conf={conf}]: {desc}")
    else:
        lines.append(f"- (no facts; no_external_facts={bool(fact_doc.get('no_external_facts', False))})")

    if alignments:
        lines.append("")
        lines.append("### Alignment Conclusions")
        for a in alignments:
            aid = f"`{a['alignment_id']}` " if a.get("alignment_id") else ""
            lines.append(f"- {aid}**{a.get('topic', '')}**: {a.get('conclusion', '')}")

    lines.extend(["", "## 6. Banned Wording (Hard Redline Across Plan / SVG / PPTX)"])
    if banned:
        for src_id, raw_phrase, _ in banned:
            lines.append(f"- `{raw_phrase}` (source: `{src_id}`)")
    else:
        lines.append("- (none)")

    lines.extend(
        [
            "",
            "## 7. Verification Fingerprint",
            f"- **fact_base_sha256**: `{fact_base_sha256}`",
            f"- **tone.preset**: `{tone.get('preset', 'consulting-async')}`",
            f"- **no_external_facts**: `{bool(fact_doc.get('no_external_facts', False))}`",
            "",
        ]
    )
    content = "\n".join(lines)
    digest = hashlib.sha256(content.encode("utf-8")).hexdigest()
    return content, digest


def get_brief_schema_descriptor() -> dict[str, Any]:
    """Return a JSON-Schema-style descriptor for future V2 DSH UI dynamic form rendering."""
    return {
        "brief_schema_version": BRIEF_SCHEMA_VERSION,
        "fields": [
            {"name": "deck_purpose", "type": "enum", "values": sorted(VALID_DECK_PURPOSES), "required": False},
            {"name": "language", "type": "string", "default": "zh-CN", "required": False},
            {"name": "core_thesis", "type": "string", "required": True},
            {"name": "audience.primary", "type": "string", "required": True},
            {"name": "audience.decision_needed", "type": "string", "required": True},
            {"name": "audience.knowledge_level", "type": "enum", "values": sorted(VALID_KNOWLEDGE_LEVELS), "required": False},
            {"name": "scope.in_scope", "type": "string[]", "required": False},
            {"name": "scope.out_of_scope", "type": "string[]", "required": True},
            {"name": "tone.preset", "type": "string", "default": "consulting-async", "required": False},
            {"name": "tone.samples", "type": "string[]", "required": False},
            {"name": "required_claims", "type": "object[]", "required": False},
            {"name": "constraints.banned_phrases", "type": "string[]", "required": False},
            {"name": "glossary_packs", "type": "string[]", "required": False},
            {"name": "extensions", "type": "object", "required": False},
        ],
    }
