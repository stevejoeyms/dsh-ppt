"""SSOT for declarative semantic bindings, visible-text matching, and full-pipeline banned wording.

Domain-agnostic and extensible:
- Pluggable fact-kind handlers via register_fact_kind_handler()
- Numeric/word-boundary visible-text matching with bilingual (ZH/EN) negation guard
- Unified banned-wording adjudication across Plan (audience fields only), SVG, and PPTX
"""

from __future__ import annotations

import re
import unicodedata
import zipfile
from pathlib import Path
from typing import Any, Callable

from .security import parse_xml_safe

SEMANTIC_RULES_VERSION = "7.1.0"

_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}

_NON_VISUAL_SVG_TAGS = {"defs", "metadata", "title", "desc", "style", "clippath", "mask", "pattern", "symbol"}

_ZH_NEGATION_RE = re.compile(
    r"(?:并非|不是|非|不|未|勿|禁止|不得|切勿|无需|不再|无)\s*$"
)
_EN_NEGATION_RE = re.compile(
    r"(?:\b(?:not|no|never|without|except|unlike)\b(?:\s+[a-z0-9_-]+){0,1}\s*$|\bnon-\s*$)"
)
_ZH_NEGATION_PREFIX_RE = re.compile(r"^(?:并非|不是|非|不|未|勿|禁止|不得|切勿|无需|不再|无)")
_EN_NEGATION_PREFIX_RE = re.compile(r"^(?:not|no|never|without|except|unlike|non-)\b")

_PLAN_TOP_AUDIENCE_FIELDS = ("deck_title", "deck_thesis", "subtitle")
_PLAN_ARC_AUDIENCE_FIELDS = ("title", "summary", "claim", "intent", "label")
_PLAN_SLIDE_AUDIENCE_FIELDS = (
    "title",
    "subtitle",
    "core_message",
    "key_points",
    "bullets",
    "body",
    "summary",
    "takeaway",
    "headline",
    "caption",
    "callout",
    "speaker_notes",
    "claim_served",
    "footer",
)


def normalize_binding_value(text: str) -> str:
    """NFKC + lowercase + whitespace collapse for declarative binding comparison."""
    return " ".join(unicodedata.normalize("NFKC", str(text)).lower().split())


def normalize_wording(text: str) -> str:
    """NFKC + lowercase normalization for banned-wording comparison."""
    return unicodedata.normalize("NFKC", str(text)).lower()


def _canonical_entity(fact: dict[str, Any]) -> set[str]:
    vals: set[str] = set()
    for k in ("term", "refers_to"):
        if isinstance(fact.get(k), str) and fact[k].strip():
            vals.add(normalize_binding_value(fact[k]))
    for list_k in ("aliases", "say"):
        for item in fact.get(list_k) or []:
            if isinstance(item, str) and item.strip():
                vals.add(normalize_binding_value(item))
    return vals


def _canonical_timing(fact: dict[str, Any]) -> set[str]:
    vals: set[str] = set()
    for k in ("system", "trigger", "artifact", "where", "channel"):
        if isinstance(fact.get(k), str) and fact[k].strip():
            vals.add(normalize_binding_value(fact[k]))
    return vals


def _canonical_numeric(fact: dict[str, Any]) -> set[str]:
    vals: set[str] = set()
    v = fact.get("value")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        s = str(int(v)) if float(v).is_integer() else str(v)
        vals.add(s)
        unit = normalize_binding_value(fact.get("unit") or "")
        if unit:
            vals.add(f"{s}{unit}")
            vals.add(f"{s} {unit}")
    return vals


def _canonical_qualitative(fact: dict[str, Any]) -> set[str]:
    vals: set[str] = set()
    for k in ("statement", "claim", "value"):
        if isinstance(fact.get(k), str) and fact[k].strip():
            vals.add(normalize_binding_value(fact[k]))
    return vals


FactKindHandler = Callable[[dict[str, Any]], set[str]]

_FACT_KIND_REGISTRY: dict[str, tuple[FactKindHandler, set[str]]] = {
    "entity": (_canonical_entity, {"term", "refers_to", "entity_kind", "aliases", "say"}),
    "timing": (_canonical_timing, {"system", "system_ref", "trigger", "artifact", "where", "channel"}),
    "quantitative": (_canonical_numeric, {"value", "unit", "period", "comparator"}),
    "threshold": (_canonical_numeric, {"value", "unit", "period", "comparator"}),
    "qualitative": (_canonical_qualitative, {"statement", "claim", "value"}),
}


def register_fact_kind_handler(
    kind: str,
    canonical_fn: FactKindHandler,
    known_fields: set[str],
) -> None:
    """Extension hook: register a custom fact kind handler and its valid field names."""
    k = str(kind).strip()
    if not k:
        raise ValueError("kind must be a non-empty string.")
    _FACT_KIND_REGISTRY[k] = (canonical_fn, set(known_fields))


def fact_known_fields(fact: dict[str, Any]) -> set[str]:
    kind = str(fact.get("kind") or "").strip()
    entry = _FACT_KIND_REGISTRY.get(kind)
    return set(entry[1]) if entry is not None else set()


def fact_canonical_values(fact: dict[str, Any]) -> set[str]:
    """Per-kind canonical value set for declarative binding comparison."""
    vals: set[str] = set()
    for w in fact.get("allowed_wording") or []:
        if isinstance(w, str) and w.strip():
            vals.add(normalize_binding_value(w))
    kind = str(fact.get("kind") or "").strip()
    entry = _FACT_KIND_REGISTRY.get(kind)
    if entry is not None:
        vals |= entry[0](fact)
    else:
        vals |= _canonical_qualitative(fact)
    return vals


def visible_text_matches_binding(
    bound_value: str,
    visible_text: str,
) -> tuple[bool, str | None]:
    """Verify visible SVG text genuinely reflects bound_value without boundary or negation bypass.

    Blocks:
    - Empty visible text
    - Reverse substring bypass (e.g. visible '1' vs bound '10%')
    - Numeric boundary bypass (e.g. visible '110%' or '10.5%' vs bound '10%')
    - Bilingual negation prefix (e.g. '并非挂机之后' or 'not after hangup')
    """
    nv = normalize_binding_value(bound_value)
    nt = normalize_binding_value(visible_text)
    if not nt:
        return False, "empty_visible_text"
    if not nv:
        return False, "empty_bound_value"

    prefix_guard = ""
    first = nv[0]
    if first in "0123456789+-":
        prefix_guard = r"(?<![0-9.,+\-])"
    elif "a" <= first <= "z":
        prefix_guard = r"(?<![a-z0-9_])"

    suffix_guard = ""
    last = nv[-1]
    if last in "0123456789":
        suffix_guard = r"(?![0-9.])"
    elif last in "%‰" or ("a" <= last <= "z"):
        suffix_guard = r"(?![0-9a-z_])"

    pattern = re.compile(f"{prefix_guard}{re.escape(nv)}{suffix_guard}")
    matches = list(pattern.finditer(nt))
    if not matches:
        return False, "value_not_found"

    val_starts_neg_zh = bool(_ZH_NEGATION_PREFIX_RE.search(nv))
    val_starts_neg_en = bool(_EN_NEGATION_PREFIX_RE.search(nv))

    for m in matches:
        window = nt[max(0, m.start() - 16) : m.start()]
        neg_zh = (not val_starts_neg_zh) and bool(_ZH_NEGATION_RE.search(window[-8:]))
        neg_en = (not val_starts_neg_en) and bool(_EN_NEGATION_RE.search(window))
        if not neg_zh and not neg_en:
            return True, None
    return False, "negated_in_visible_text"


def binding_group_sort_key(item: tuple[tuple[str, str | None], Any]) -> tuple[str, bool, str]:
    """Safe Python 3 sort key for (fact_id, field_or_none) cross-page binding groups."""
    fid, field = item[0]
    return (str(fid), field is not None, str(field or ""))


def collect_banned_phrases(fact_doc: dict[str, Any] | None) -> list[tuple[str, str, str]]:
    """Collect deduplicated (source_id, raw_phrase, norm_phrase) from entity.never[] and brief constraints."""
    if not isinstance(fact_doc, dict):
        return []
    out: list[tuple[str, str, str]] = []
    seen_norm: set[str] = set()

    def _add(source_id: str, raw: Any) -> None:
        if not isinstance(raw, str) or not raw.strip():
            return
        clean = raw.strip()
        norm = normalize_wording(clean)
        if norm and norm not in seen_norm:
            seen_norm.add(norm)
            out.append((source_id, clean, norm))

    for fact in fact_doc.get("facts") or []:
        if isinstance(fact, dict) and str(fact.get("kind") or "").strip() == "entity":
            fid = str(fact.get("fact_id") or "")
            for phrase in fact.get("never") or []:
                _add(fid, phrase)

    brief = fact_doc.get("brief")
    if isinstance(brief, dict):
        constraints = brief.get("constraints")
        if isinstance(constraints, dict):
            for phrase in constraints.get("banned_phrases") or []:
                _add("brief.constraints.banned_phrases", phrase)
        tone = brief.get("tone")
        if isinstance(tone, dict):
            for phrase in tone.get("global_never") or []:
                _add("brief.tone.global_never", phrase)

    return out


def text_contains_banned_phrase(norm_text: str, norm_phrase: str) -> bool:
    """Match banned phrase: word-bounded for pure ASCII tokens, substring for CJK/mixed."""
    if not norm_text or not norm_phrase:
        return False
    is_ascii = all(ord(ch) < 128 for ch in norm_phrase)
    if is_ascii and norm_phrase[0].isalnum() and norm_phrase[-1].isalnum():
        pat = re.compile(rf"(?<![a-z0-9_]){re.escape(norm_phrase)}(?![a-z0-9_])")
        return bool(pat.search(norm_text))
    return norm_phrase in norm_text


def _collect_strings(obj: Any, out: list[str]) -> None:
    if isinstance(obj, str):
        if obj.strip():
            out.append(obj)
    elif isinstance(obj, dict):
        for v in obj.values():
            _collect_strings(v, out)
    elif isinstance(obj, list):
        for v in obj:
            _collect_strings(v, out)


def _extract_slide_audience_text(slide: dict[str, Any]) -> str:
    chunks: list[str] = []
    for field in _PLAN_SLIDE_AUDIENCE_FIELDS:
        if field in slide and slide[field] is not None:
            _collect_strings(slide[field], chunks)
    for tbl in slide.get("native_tables") or []:
        if isinstance(tbl, dict):
            for tf in ("title", "headers", "rows", "caption"):
                if tf in tbl and tbl[tf] is not None:
                    _collect_strings(tbl[tf], chunks)
    return " ".join(chunks)


def check_plan_banned_wording(
    fact_doc: dict[str, Any] | None,
    plan_doc: dict[str, Any],
) -> list[dict[str, Any]]:
    """Check only audience-facing plan fields against the unified banned-wording pool."""
    banned = collect_banned_phrases(fact_doc)
    if not banned:
        return []
    hits: list[dict[str, Any]] = []

    top_chunks: list[str] = []
    for f in _PLAN_TOP_AUDIENCE_FIELDS:
        if plan_doc.get(f) is not None:
            _collect_strings(plan_doc[f], top_chunks)
    for arc in plan_doc.get("storyline_arc") or []:
        if isinstance(arc, dict):
            for af in _PLAN_ARC_AUDIENCE_FIELDS:
                if arc.get(af) is not None:
                    _collect_strings(arc[af], top_chunks)
    if top_chunks:
        top_norm = normalize_wording(" ".join(top_chunks))
        for sid_src, raw_phrase, norm_phrase in banned:
            if text_contains_banned_phrase(top_norm, norm_phrase):
                hits.append(
                    {
                        "slide_id": "deck",
                        "fact_id": sid_src,
                        "banned_phrase": raw_phrase,
                    }
                )

    for slide in plan_doc.get("slides") or []:
        if not isinstance(slide, dict):
            continue
        sid = str(slide.get("slide_id") or "")
        slide_norm = normalize_wording(_extract_slide_audience_text(slide))
        for sid_src, raw_phrase, norm_phrase in banned:
            if text_contains_banned_phrase(slide_norm, norm_phrase):
                hits.append(
                    {
                        "slide_id": sid,
                        "fact_id": sid_src,
                        "banned_phrase": raw_phrase,
                    }
                )
    return hits


def _is_hidden_svg_elem(elem: Any) -> bool:
    vis = str(elem.attrib.get("visibility") or "").strip().lower()
    disp = str(elem.attrib.get("display") or "").strip().lower()
    op = str(elem.attrib.get("opacity") or "").strip()
    if vis == "hidden" or disp == "none" or op in {"0", "0.0"}:
        return True
    style = str(elem.attrib.get("style") or "").lower()
    if "display:none" in style.replace(" ", "") or "visibility:hidden" in style.replace(" ", ""):
        return True
    return False


def check_svg_banned_wording(
    root: Any,
    page_id: str,
    fact_doc: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    """Scan visible SVG <text>/<tspan> elements against the unified banned-wording pool."""
    banned = collect_banned_phrases(fact_doc)
    if not banned:
        return []

    visible_chunks: list[str] = []

    def _walk(node: Any, in_text: bool = False) -> None:
        tag = node.tag.split("}")[-1].lower() if isinstance(node.tag, str) else ""
        if tag in _NON_VISUAL_SVG_TAGS or _is_hidden_svg_elem(node):
            return
        if tag == "text":
            parts: list[str] = []
            _collect_visible_text(node, parts)
            joined = "".join(parts).strip()
            if joined:
                visible_chunks.append(joined)
            return
        if tag == "tspan" and not in_text:
            parts = []
            _collect_visible_text(node, parts)
            joined = "".join(parts).strip()
            if joined:
                visible_chunks.append(joined)
            return
        for child in node:
            _walk(child, in_text=in_text)

    def _collect_visible_text(node: Any, out: list[str]) -> None:
        tag = node.tag.split("}")[-1].lower() if isinstance(node.tag, str) else ""
        if tag in _NON_VISUAL_SVG_TAGS or _is_hidden_svg_elem(node):
            return
        if node.text:
            out.append(node.text)
        for child in node:
            _collect_visible_text(child, out)
            if child.tail:
                out.append(child.tail)

    _walk(root)
    norm_text = normalize_wording("\n".join(visible_chunks))
    findings: list[dict[str, Any]] = []
    for sid_src, raw_phrase, norm_phrase in banned:
        if text_contains_banned_phrase(norm_text, norm_phrase):
            findings.append(
                {
                    "page_id": page_id,
                    "rule_id": "BANNED_WORDING",
                    "message": (
                        f"Visible SVG text on '{page_id}' uses banned wording "
                        f"'{raw_phrase}' (from '{sid_src}')."
                    ),
                    "fact_id": sid_src,
                    "banned_phrase": raw_phrase,
                }
            )
    return findings


def check_pptx_banned_wording(
    pptx_path: Path,
    fact_doc: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    """Scan visible PPTX slides (shapes/groups/tables) and charts against banned wording."""
    banned = collect_banned_phrases(fact_doc)
    if not banned:
        return []

    findings: list[dict[str, Any]] = []
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = zf.namelist()
        slide_names = sorted(n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n))
        chart_names = sorted(n for n in names if re.match(r"^ppt/charts/chart\d+\.xml$", n))

        def _extract_paragraphs(xml_root: Any) -> list[str]:
            paras: list[str] = []
            seen_t: set[int] = set()
            for p_elem in xml_root.findall(".//a:p", _NS):
                runs = [t.text for t in p_elem.findall(".//a:t", _NS) if t.text]
                for t in p_elem.findall(".//a:t", _NS):
                    seen_t.add(id(t))
                joined = "".join(runs).strip()
                if joined:
                    paras.append(joined)
            for t in xml_root.findall(".//a:t", _NS):
                if id(t) not in seen_t and t.text and t.text.strip():
                    paras.append(t.text.strip())
            return paras

        for sname in slide_names:
            root = parse_xml_safe(zf.read(sname))
            show_attr = str(root.attrib.get("show") or "1").strip().lower()
            if show_attr in {"0", "false"}:
                continue
            texts = _extract_paragraphs(root)
            if not texts:
                continue
            norm_text = normalize_wording("\n".join(texts))
            page_id = Path(sname).stem
            for sid_src, raw_phrase, norm_phrase in banned:
                if text_contains_banned_phrase(norm_text, norm_phrase):
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "BANNED_WORDING",
                            "message": (
                                f"PPTX slide '{page_id}' uses banned wording "
                                f"'{raw_phrase}' (from '{sid_src}')."
                            ),
                            "fact_id": sid_src,
                            "banned_phrase": raw_phrase,
                        }
                    )

        for cname in chart_names:
            croot = parse_xml_safe(zf.read(cname))
            texts = _extract_paragraphs(croot) + [
                el.text.strip()
                for el in croot.findall(".//c:v", _NS)
                if el.text and el.text.strip()
            ]
            if not texts:
                continue
            norm_text = normalize_wording("\n".join(texts))
            cid = Path(cname).stem
            for sid_src, raw_phrase, norm_phrase in banned:
                if text_contains_banned_phrase(norm_text, norm_phrase):
                    findings.append(
                        {
                            "page_id": cid,
                            "rule_id": "BANNED_WORDING",
                            "message": (
                                f"PPTX chart '{cid}' uses banned wording "
                                f"'{raw_phrase}' (from '{sid_src}')."
                            ),
                            "fact_id": sid_src,
                            "banned_phrase": raw_phrase,
                        }
                    )
    return findings
