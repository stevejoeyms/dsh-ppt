"""Deterministic Pre-Compile SVG & Post-Compile OOXML QA Gates."""

from __future__ import annotations

import json
import math
import re
import tempfile
import unicodedata
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation

from .errors import EngineError
from .security import atomic_write_json, canonical_sha256, parse_xml_safe, validate_pptx_archive
from .theme_validator import _parse_hex, bt709_luma_255, contrast_ratio
from .vendor import run_ppt_master_script, verify_vendor_integrity
from .workflow import (
    canonical_plan_sha256,
    file_sha256,
    load_run_state,
    require_confirmed_plan,
    resolve_active_slides,
    run_dir_for,
    run_lock,
    save_run_state,
    verify_contract_integrity,
)

_PLACEHOLDER_RE = re.compile(r"\bTBD\b|\bLorem(?:\s+ipsum)?\b|\{\{[^}]+\}\}", re.IGNORECASE)
_HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]")

_NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
}


def _parse_px(raw: str | None, default: float | None = None) -> float | None:
    if raw is None:
        return default
    cleaned = str(raw).strip().lower()
    scale = 1.0
    if cleaned.endswith("pt"):
        cleaned = cleaned[:-2].strip()
        scale = 96.0 / 72.0
    elif cleaned.endswith("px"):
        cleaned = cleaned[:-2].strip()
    if not cleaned:
        return default
    try:
        val = float(cleaned)
    except ValueError:
        return default
    return (val * scale) if math.isfinite(val) else default


def _estimate_text_width_px(text: str, font_size: float) -> float:
    w = 0.0
    for ch in text:
        if _CJK_RE.match(ch):
            w += font_size * 1.0
        elif ch.isspace():
            w += font_size * 0.30
        else:
            w += font_size * 0.56
    return w


def _parse_bounds(raw: str | None) -> tuple[float, float, float, float] | None:
    if not raw:
        return None
    parts = [p.strip() for p in raw.split(",")]
    if len(parts) != 4:
        return None
    try:
        vals = tuple(float(p) for p in parts)
    except ValueError:
        return None
    if not all(math.isfinite(v) for v in vals) or vals[2] < 0 or vals[3] < 0:
        return None
    return vals[0], vals[1], vals[2], vals[3]


_ALLOWED_FILTER_PRIMITIVES = frozenset({
    "feDropShadow",
    "feGaussianBlur",
    "feOffset",
    "feFlood",
    "feComposite",
    "feMerge",
    "feMergeNode",
    "feColorMatrix",
})
_EFFECT_FILTER_PRIMITIVES = frozenset({"feDropShadow", "feGaussianBlur"})
_LOCAL_FILTER_URL_RE = re.compile(r"^url\(#([^)\s]+)\)$")
_CARD_GUARDED_CARRIERS = frozenset({"chart", "flow", "topology", "table"})
_NATIVE_REPLACE_VALUES = frozenset({"chart", "table", "native-chart"})


def _validate_svg_filters(root: Any, page_id: str, findings: list[dict[str, Any]]) -> None:
    """Validate <mask> (always forbidden) and <filter> against ppt-master DrawingML allowlist."""
    filters_by_id: dict[str, Any] = {}
    for elem in root.iter():
        tag = elem.tag.split("}")[-1]
        if tag.lower() == "mask":
            findings.append(
                {"page_id": page_id, "rule_id": "SVG_FORBIDDEN_EFFECT", "message": "Forbidden <mask> element."}
            )
        elif tag.lower() == "filter":
            fid = (elem.attrib.get("id") or "").strip()
            if fid:
                filters_by_id[fid] = elem
            punits = elem.attrib.get("primitiveUnits")
            if punits not in (None, "userSpaceOnUse"):
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "SVG_FORBIDDEN_EFFECT",
                        "message": f"<filter id='{fid}'> primitiveUnits={punits!r} must be 'userSpaceOnUse'.",
                    }
                )
            prims = [d.tag.split("}")[-1] for d in elem.iter() if d is not elem]
            unsupported = sorted(set(prims) - _ALLOWED_FILTER_PRIMITIVES)
            if unsupported:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "SVG_FORBIDDEN_EFFECT",
                        "message": f"<filter id='{fid}'> uses unsupported primitive(s): {', '.join(unsupported)}.",
                    }
                )
            eff = [p for p in prims if p in _EFFECT_FILTER_PRIMITIVES]
            if not eff or len(eff) > 1:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "SVG_FORBIDDEN_EFFECT",
                        "message": f"<filter id='{fid}'> must contain exactly one feDropShadow or feGaussianBlur.",
                    }
                )

    for elem in root.iter():
        raw_filter = elem.attrib.get("filter")
        if raw_filter is None:
            continue
        m = _LOCAL_FILTER_URL_RE.match(raw_filter.strip())
        if not m or m.group(1) not in filters_by_id:
            findings.append(
                {
                    "page_id": page_id,
                    "rule_id": "SVG_FORBIDDEN_EFFECT",
                    "message": f"Invalid or external filter reference {raw_filter!r}; must reference local <filter id='...'>.",
                }
            )


def _canvas_area(root: Any) -> float:
    vb = (root.attrib.get("viewBox") or "").strip()
    if vb:
        parts = [p for p in re.split(r"[\s,]+", vb) if p]
        if len(parts) == 4:
            try:
                w = float(parts[2])
                h = float(parts[3])
                if math.isfinite(w) and math.isfinite(h) and w > 0 and h > 0:
                    return w * h
            except ValueError:
                pass
    w = _parse_px(root.attrib.get("width"), 1920.0) or 1920.0
    h = _parse_px(root.attrib.get("height"), 1080.0) or 1080.0
    return max(1.0, w * h)


_STAGED_SVG_NAME_RE = re.compile(r"^\d+_([A-Za-z0-9_-]+)\.svg$")


def _load_slide_visual_carrier(svg_path: Path, page_id: str, plan_cache: dict[Path, dict[str, str]]) -> str | None:
    if svg_path.name == "slide.svg" and svg_path.parent.parent.name == "pages":
        rdir = svg_path.parent.parent.parent
        slide_id = svg_path.parent.name or page_id
    elif svg_path.parent.name == "svg_output" and (
        svg_path.parent.parent.name == "staging" or svg_path.parent.parent.name.startswith(".build_staging.")
    ):
        m = _STAGED_SVG_NAME_RE.match(svg_path.name)
        if not m:
            return None
        rdir = svg_path.parent.parent.parent
        slide_id = m.group(1)
    else:
        return None
    if rdir not in plan_cache:
        mapping: dict[str, str] = {}
        plan_path = rdir / "storyline_plan.json"
        if plan_path.is_file():
            try:
                plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
                for sl in plan_doc.get("slides", []):
                    if isinstance(sl, dict) and sl.get("slide_id") and sl.get("visual_carrier"):
                        mapping[str(sl["slide_id"])] = str(sl["visual_carrier"]).strip().lower()
            except Exception:
                pass
        plan_cache[rdir] = mapping
    return plan_cache[rdir].get(slide_id)


def _load_slide_fact_refs(
    svg_path: Path, page_id: str, ref_cache: dict[Path, dict[str, list[str]]]
) -> list[str]:
    """Read plan-level fact_refs[] for the slide owning this SVG (AC-53 declaration side)."""
    if svg_path.name == "slide.svg" and svg_path.parent.parent.name == "pages":
        rdir = svg_path.parent.parent.parent
        slide_id = svg_path.parent.name or page_id
    elif svg_path.parent.name == "svg_output" and (
        svg_path.parent.parent.name == "staging"
        or svg_path.parent.parent.name.startswith(".build_staging.")
    ):
        m = _STAGED_SVG_NAME_RE.match(svg_path.name)
        if not m:
            return []
        rdir = svg_path.parent.parent.parent
        slide_id = m.group(1)
    else:
        return []
    if rdir not in ref_cache:
        mapping: dict[str, list[str]] = {}
        plan_path = rdir / "storyline_plan.json"
        if plan_path.is_file():
            try:
                plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
                for sl in plan_doc.get("slides", []):
                    if not isinstance(sl, dict) or not sl.get("slide_id"):
                        continue
                    refs: list[str] = []
                    for ref in sl.get("fact_refs") or []:
                        if isinstance(ref, str) and ref.strip():
                            refs.append(ref.strip())
                        elif isinstance(ref, dict) and str(ref.get("fact_id") or "").strip():
                            refs.append(str(ref["fact_id"]).strip())
                    mapping[str(sl["slide_id"])] = refs
            except Exception:
                pass
        ref_cache[rdir] = mapping
    return ref_cache[rdir].get(slide_id, [])


def _check_carrier_degradation(
    root: Any,
    page_id: str,
    visual_carrier: str | None,
    findings: list[dict[str, Any]],
) -> None:
    if not visual_carrier or visual_carrier not in _CARD_GUARDED_CARRIERS:
        return
    c_area = _canvas_area(root)
    has_native_marker = False
    has_data_or_flow = False
    axis_line_count = 0
    card_rect_count = 0
    rects_info: list[tuple[float, float, float, float, float, float, int]] = []
    text_points: list[tuple[float, float]] = []

    def _walk(node: Any, in_defs: bool) -> None:
        nonlocal has_native_marker, has_data_or_flow, axis_line_count, card_rect_count
        if (node.attrib.get("data-pptx-layer") or "").strip().lower() in {"master", "layout"}:
            return
        tag = node.tag.split("}")[-1].lower()
        now_in_defs = in_defs or tag in {"defs", "clippath", "mask", "pattern", "marker", "symbol"}
        if now_in_defs:
            return
        replace_with = (node.attrib.get("data-pptx-replace-with") or "").strip().lower()
        if replace_with in _NATIVE_REPLACE_VALUES or tag == "table":
            has_native_marker = True
        if tag in {"path", "polyline", "polygon", "circle"}:
            has_data_or_flow = True
        elif tag in {"text", "tspan"}:
            tx = _parse_px(node.attrib.get("x"))
            ty = _parse_px(node.attrib.get("y"))
            if tx is not None and ty is not None:
                text_points.append((tx, ty))
        elif tag == "line":
            x1 = _parse_px(node.attrib.get("x1"))
            y1 = _parse_px(node.attrib.get("y1"))
            x2 = _parse_px(node.attrib.get("x2"))
            y2 = _parse_px(node.attrib.get("y2"))
            if x1 is not None and y1 is not None and x2 is not None and y2 is not None:
                dx = abs(x2 - x1)
                dy = abs(y2 - y1)
                if (dx >= 120.0 and dy <= 2.0) or (dy >= 120.0 and dx <= 2.0):
                    axis_line_count += 1
        elif tag == "rect":
            rw = _parse_px(node.attrib.get("width"), 0.0) or 0.0
            rh = _parse_px(node.attrib.get("height"), 0.0) or 0.0
            area = rw * rh
            if area >= 0.85 * c_area:
                return
            if rw >= 80.0 and rh >= 60.0:
                card_rect_count += 1
            rx0 = _parse_px(node.attrib.get("x"), 0.0) or 0.0
            ry0 = _parse_px(node.attrib.get("y"), 0.0) or 0.0
            rx = _parse_px(node.attrib.get("rx"), 0.0) or 0.0
            ry = _parse_px(node.attrib.get("ry"), 0.0) or 0.0
            nested_text_count = sum(
                1 for d in node.iter() if d is not node and d.tag.split("}")[-1].lower() in {"text", "tspan"}
            )
            rects_info.append((rx0, ry0, rw, rh, rx, ry, nested_text_count))
        for child in node:
            _walk(child, now_in_defs)

    _walk(root, False)
    if not has_native_marker and not has_data_or_flow and visual_carrier == "chart":
        bar_candidates = [
            (rw, rh)
            for rx0, ry0, rw, rh, rx, ry, nested_text_count in rects_info
            if rw > 0.0
            and rh > 0.0
            and rx < 6.0
            and ry < 6.0
            and nested_text_count < 2
            and sum(1 for tx, ty in text_points if rx0 <= tx <= rx0 + rw and ry0 <= ty <= ry0 + rh) < 2
        ]
        if len(bar_candidates) >= 4:
            narrow_count = sum(1 for rw, _ in bar_candidates if rw < 140.0)
            distinct_heights = len({round(rh, 1) for _, rh in bar_candidates})
            if narrow_count >= 4 or (axis_line_count >= 1 and distinct_heights >= 2):
                has_data_or_flow = True
    if not has_native_marker and not has_data_or_flow and card_rect_count >= 2:
        findings.append(
            {
                "page_id": page_id,
                "rule_id": "CARRIER_DEGRADATION_CARDS",
                "message": (
                    f"Slide '{page_id}' declares visual_carrier='{visual_carrier}' "
                    f"but rendered {card_rect_count} card <rect>s without native chart/table markers or data/flow primitives."
                ),
            }
        )


_LAYOUT_DEFAULT_VERTICAL_VOID_PX = 150.0
_LAYOUT_DEFAULT_CONCLUSION_BAND_PX = 4.0
_STRUCTURED_CARRIERS = {"timeline", "swimlane", "matrix", "table"}


def _is_blocking(finding: dict[str, Any]) -> bool:
    return str(finding.get("severity") or "error").lower() != "warning"


from .semantic_bindings import (
    binding_group_sort_key,
    check_pptx_banned_wording,
    check_svg_banned_wording,
    fact_canonical_values as _fact_canonical_values,
    fact_known_fields as _fact_known_fields,
    normalize_binding_value as _norm_binding_value,
    visible_text_matches_binding,
)


def _rdir_for_svg(svg_path: Path) -> Path | None:
    if svg_path.name == "slide.svg" and svg_path.parent.parent.name == "pages":
        return svg_path.parent.parent.parent
    if svg_path.parent.name == "svg_output" and (
        svg_path.parent.parent.name == "staging"
        or svg_path.parent.parent.name.startswith(".build_staging.")
    ):
        return svg_path.parent.parent.parent
    return None


def _load_fact_base_for_rdir(
    rdir: Path, cache: dict[Path, dict[str, Any] | None]
) -> dict[str, Any] | None:
    if rdir in cache:
        return cache[rdir]
    doc: dict[str, Any] | None = None
    fb = rdir / "fact_base.json"
    if fb.is_file():
        try:
            loaded = json.loads(fb.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                doc = loaded
        except Exception:
            doc = None
    cache[rdir] = doc
    return doc


def _collect_fact_bindings(
    root: Any,
    page_id: str,
    svg_path: Path,
    fact_cache: dict[Path, dict[str, Any] | None],
    findings: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], bool]:
    """Collect data-fact-id/value/field bindings; check refs and per-page value consistency."""
    rdir = _rdir_for_svg(svg_path)
    if rdir is None:
        return [], False
    fact_doc = _load_fact_base_for_rdir(rdir, fact_cache)
    if fact_doc is None:
        return [], False
    facts_by_id = {
        str(f.get("fact_id") or "").strip(): f
        for f in fact_doc.get("facts", [])
        if isinstance(f, dict) and f.get("fact_id")
    }
    bindings: list[dict[str, Any]] = []
    for elem in root.iter():
        fid_raw = elem.attrib.get("data-fact-id")
        if not fid_raw or not fid_raw.strip():
            continue
        fid = fid_raw.strip()
        val = elem.attrib.get("data-fact-value")
        field = (elem.attrib.get("data-fact-field") or "").strip() or None
        fact = facts_by_id.get(fid)
        if fact is None:
            findings.append(
                {
                    "page_id": page_id,
                    "rule_id": "UNKNOWN_FACT_REF",
                    "message": f"data-fact-id='{fid}' does not exist in the confirmed fact_base.",
                }
            )
            continue
        if field and field not in _fact_known_fields(fact):
            findings.append(
                {
                    "page_id": page_id,
                    "rule_id": "UNKNOWN_FACT_FIELD",
                    "message": (
                        f"data-fact-field='{field}' is not a known field of fact '{fid}' "
                        f"(kind={fact.get('kind')}); field-scoped comparison disabled."
                    ),
                }
            )
            field = None
        canonical: set[str] | None = None
        if field and isinstance(fact.get(field), str) and fact[field].strip():
            canonical = {_norm_binding_value(fact[field])}
        if canonical is None:
            canonical = _fact_canonical_values(fact)
        vis_text = " ".join("".join(elem.itertext()).split())
        effective_val = val
        if val is not None:
            if canonical and _norm_binding_value(val) not in canonical:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "FACT_BINDING_CONFLICT",
                        "message": (
                            f"data-fact-value={val!r} for fact '{fid}'"
                            + (f" field '{field}'" if field else "")
                            + " does not match fact_base canonical value/allowed_wording."
                        ),
                    }
                )
            else:
                tag = elem.tag.split("}")[-1].lower() if isinstance(elem.tag, str) else ""
                binding_mode = str(elem.attrib.get("data-fact-binding-mode") or "").strip().lower()
                if not vis_text and binding_mode == "metadata-only" and tag not in {"text", "tspan"}:
                    pass
                else:
                    matched, reason = visible_text_matches_binding(val, vis_text)
                    if not matched:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "FACT_BINDING_TEXT_MISMATCH",
                                "message": (
                                    f"Visible text {vis_text!r} on page does not match bound "
                                    f"data-fact-value={val!r} for fact '{fid}' ({reason})."
                                ),
                            }
                        )
        else:
            if vis_text:
                if canonical and _norm_binding_value(vis_text) not in canonical:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "FACT_BINDING_CONFLICT",
                            "message": (
                                f"Visible text {vis_text!r} bound to fact '{fid}'"
                                + (f" field '{field}'" if field else "")
                                + " does not match fact_base canonical value/allowed_wording."
                            ),
                        }
                    )
                else:
                    effective_val = vis_text
            else:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "FACT_BINDING_MISSING_VALUE",
                        "message": (
                            f"Binding for fact '{fid}' carries neither data-fact-value "
                            "nor visible text; nothing verifiable was declared."
                        ),
                    }
                )
        bindings.append({"page_id": page_id, "fact_id": fid, "field": field, "value": effective_val})
    return bindings, True


def _extract_title_text(root: Any) -> str:
    for elem in root.iter():
        eid = str(elem.attrib.get("id") or "")
        if eid in {"zone_title_band", "title_band", "title"}:
            txt = " ".join("".join(elem.itertext()).split())
            if txt:
                return txt
    return ""


_SVG_NON_VISUAL_TAGS = {"defs", "clippath", "mask", "pattern", "symbol", "metadata", "title", "desc", "style"}
_PATH_TOKEN_RE = re.compile(r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def _svg_canvas_dims(root: Any) -> tuple[float, float]:
    vb = str(root.attrib.get("viewBox") or "").strip()
    if vb:
        parts = [p for p in re.split(r"[\s,]+", vb) if p]
        if len(parts) == 4:
            try:
                return float(parts[2]), float(parts[3])
            except ValueError:
                pass
    w = _parse_px(root.attrib.get("width"), 1280.0) or 1280.0
    h = _parse_px(root.attrib.get("height"), 720.0) or 720.0
    return w, h


def _is_background_rect(elem: Any, canvas_w: float, canvas_h: float) -> bool:
    role = str(elem.attrib.get("data-role") or "").strip().lower()
    eid = str(elem.attrib.get("id") or "").strip().lower()
    if role == "background" or eid.startswith("bg_"):
        return True
    w = _parse_px(elem.attrib.get("width"), None)
    h = _parse_px(elem.attrib.get("height"), None)
    if w is None or h is None or canvas_w <= 0 or canvas_h <= 0:
        return False
    if w >= 0.85 * canvas_w and h >= 0.85 * canvas_h:
        return True
    if (w * h) >= 0.85 * (canvas_w * canvas_h):
        return True
    return False


def _path_y_span(d_attr: str) -> tuple[float, float] | None:
    tokens = _PATH_TOKEN_RE.findall(d_attr or "")
    if not tokens:
        return None
    ys: list[float] = []
    idx = 0
    cmd = ""
    cx = cy = sx = sy = 0.0

    def _num() -> float | None:
        nonlocal idx
        if idx >= len(tokens) or tokens[idx].isalpha():
            return None
        val = float(tokens[idx])
        idx += 1
        return val

    while idx < len(tokens):
        if tokens[idx].isalpha():
            cmd = tokens[idx]
            idx += 1
        if not cmd:
            break
        if cmd in ("Z", "z"):
            cx, cy = sx, sy
            ys.append(cy)
            cmd = ""
        elif cmd in ("M", "m", "L", "l", "T", "t"):
            x = _num()
            y = _num()
            if x is None or y is None:
                break
            if cmd.islower():
                cx += x
                cy += y
            else:
                cx, cy = x, y
            if cmd in ("M", "m"):
                sx, sy = cx, cy
                cmd = "l" if cmd == "m" else "L"
            ys.append(cy)
        elif cmd in ("H", "h"):
            x = _num()
            if x is None:
                break
            cx = cx + x if cmd == "h" else x
            ys.append(cy)
        elif cmd in ("V", "v"):
            y = _num()
            if y is None:
                break
            cy = cy + y if cmd == "v" else y
            ys.append(cy)
        elif cmd in ("C", "c"):
            vals = [_num() for _ in range(6)]
            if any(v is None for v in vals):
                break
            if cmd == "c":
                ys.extend([cy + vals[1], cy + vals[3], cy + vals[5]])  # type: ignore[operator]
                cx += vals[4]  # type: ignore[operator]
                cy += vals[5]  # type: ignore[operator]
            else:
                ys.extend([vals[1], vals[3], vals[5]])  # type: ignore[list-item]
                cx, cy = vals[4], vals[5]  # type: ignore[assignment]
        elif cmd in ("S", "s", "Q", "q"):
            vals = [_num() for _ in range(4)]
            if any(v is None for v in vals):
                break
            if cmd.islower():
                ys.extend([cy + vals[1], cy + vals[3]])  # type: ignore[operator]
                cx += vals[2]  # type: ignore[operator]
                cy += vals[3]  # type: ignore[operator]
            else:
                ys.extend([vals[1], vals[3]])  # type: ignore[list-item]
                cx, cy = vals[2], vals[3]  # type: ignore[assignment]
        elif cmd in ("A", "a"):
            vals = [_num() for _ in range(7)]
            if any(v is None for v in vals):
                break
            if cmd == "a":
                cx += vals[5]  # type: ignore[operator]
                cy += vals[6]  # type: ignore[operator]
            else:
                cx, cy = vals[5], vals[6]  # type: ignore[assignment]
            ys.append(cy)
        else:
            break
    return (min(ys), max(ys)) if ys else None


def _element_y_span(elem: Any) -> tuple[float, float] | None:
    tag = elem.tag.split("}")[-1].lower() if isinstance(elem.tag, str) else ""
    if tag == "rect":
        y = _parse_px(elem.attrib.get("y"), 0.0) or 0.0
        h = _parse_px(elem.attrib.get("height"), 0.0) or 0.0
        return (y, y + h)
    if tag == "line":
        y1 = _parse_px(elem.attrib.get("y1"), None)
        y2 = _parse_px(elem.attrib.get("y2"), None)
        if y1 is None and y2 is None:
            return None
        a = y1 if y1 is not None else y2
        b = y2 if y2 is not None else y1
        assert a is not None and b is not None
        return (min(a, b), max(a, b))
    if tag == "path":
        return _path_y_span(str(elem.attrib.get("d") or ""))
    return None


def _lint_page_layout(
    root: Any,
    page_id: str,
    layout_checks: dict[str, Any],
    findings: list[dict[str, Any]],
) -> None:
    """Rule family B (yellow, non-blocking): vertical void, orphan conclusion line, sibling style drift."""
    void_threshold = float(layout_checks.get("vertical_void_px", _LAYOUT_DEFAULT_VERTICAL_VOID_PX))
    threshold_source = "contract" if "vertical_void_px" in layout_checks else "default"
    conclusion_band = float(
        layout_checks.get("conclusion_band_px", _LAYOUT_DEFAULT_CONCLUSION_BAND_PX)
    )
    conclusion_band_source = (
        "contract" if "conclusion_band_px" in layout_checks else "default"
    )
    canvas_w, canvas_h = _svg_canvas_dims(root)

    intervals: list[tuple[float, float]] = []
    visible_nodes: list[Any] = []
    visible_parents: list[Any] = []

    def _walk_visual(node: Any) -> None:
        tag = node.tag.split("}")[-1].lower() if isinstance(node.tag, str) else ""
        if tag in _SVG_NON_VISUAL_TAGS:
            return
        layer = str(node.attrib.get("data-pptx-layer") or "").strip().lower()
        if layer in {"master", "layout"}:
            return
        vis = str(node.attrib.get("visibility") or "").strip().lower()
        disp = str(node.attrib.get("display") or "").strip().lower()
        if vis == "hidden" or disp == "none":
            return
        visible_nodes.append(node)
        visible_parents.append(node)
        if tag in {"text", "tspan"}:
            if "".join(node.itertext()).strip():
                y = _parse_px(node.attrib.get("y"), None)
                if y is not None:
                    intervals.append((y - 14.0, y + 4.0))
        elif tag == "rect":
            if not _is_background_rect(node, canvas_w, canvas_h):
                y = _parse_px(node.attrib.get("y"), None)
                h = _parse_px(node.attrib.get("height"), None)
                if y is not None and h is not None and h > 0:
                    intervals.append((y, y + h))
        elif tag == "image":
            y = _parse_px(node.attrib.get("y"), None)
            h = _parse_px(node.attrib.get("height"), None)
            if y is not None and h is not None and h > 0:
                intervals.append((y, y + h))
        for child in node:
            _walk_visual(child)

    _walk_visual(root)

    max_gap = 0.0
    if len(intervals) >= 2:
        intervals.sort()
        merged: list[list[float]] = []
        for a, b in intervals:
            if merged and a <= merged[-1][1]:
                merged[-1][1] = max(merged[-1][1], b)
            else:
                merged.append([a, b])
        for prev, cur in zip(merged, merged[1:]):
            max_gap = max(max_gap, cur[0] - prev[1])
    if max_gap > void_threshold:
        findings.append(
            {
                "page_id": page_id,
                "rule_id": "LAYOUT_VERTICAL_VOID",
                "severity": "warning",
                "message": f"Content band vertical void {max_gap:.0f}px exceeds threshold {void_threshold:.0f}px.",
                "threshold": void_threshold,
                "threshold_source": threshold_source,
            }
        )

    for elem in visible_nodes:
        role = str(elem.attrib.get("data-role") or "")
        eid = str(elem.attrib.get("id") or "")
        if "conclusion" not in role and "conclusion" not in eid:
            continue
        tag = elem.tag.split("}")[-1].lower()
        if tag not in {"rect", "line", "path"}:
            continue
        span = _element_y_span(elem)
        if span is None:
            continue
        band_lo, band_hi = span[0] - conclusion_band, span[1] + conclusion_band
        has_text = False
        for t in visible_nodes:
            if t.tag.split("}")[-1].lower() not in {"text", "tspan"}:
                continue
            if not "".join(t.itertext()).strip():
                continue
            ty = _parse_px(t.attrib.get("y"), None)
            if ty is not None and band_lo <= ty <= band_hi:
                has_text = True
                break
        if not has_text:
            findings.append(
                {
                    "page_id": page_id,
                    "rule_id": "LAYOUT_ORPHAN_CONCLUSION_LINE",
                    "severity": "warning",
                    "message": f"Conclusion line element '{eid or role}' has no conclusion text within its band.",
                    "threshold": conclusion_band,
                    "threshold_source": conclusion_band_source,
                }
            )

    def _style_value(r: Any, prop: str) -> str:
        direct = str(r.attrib.get(prop) or "").strip().lower()
        if direct:
            return direct
        style = str(r.attrib.get("style") or "")
        for decl in style.split(";"):
            if ":" not in decl:
                continue
            k, v = decl.split(":", 1)
            if k.strip().lower() == prop:
                return v.strip().lower()
        return ""

    for parent in visible_parents:
        rects = [
            c
            for c in parent
            if isinstance(c.tag, str)
            and c.tag.split("}")[-1].lower() == "rect"
            and not _is_background_rect(c, canvas_w, canvas_h)
        ]
        if len(rects) < 3:
            continue
        role_groups: dict[tuple[str, int, int], list[Any]] = {}
        for r in rects:
            w = _parse_px(r.attrib.get("width"), 0.0) or 0.0
            h = _parse_px(r.attrib.get("height"), 0.0) or 0.0
            role = str(r.attrib.get("data-role") or "").strip().lower()
            role_groups.setdefault((role, round(w / 2.0), round(h / 2.0)), []).append(r)
        for (role_name, _, _), group in role_groups.items():
            if len(group) < 3:
                continue
            fills = {
                _style_value(r, "fill")
                for r in group
                if _style_value(r, "fill") not in {"", "none", "inherit"}
            }
            strokes = {
                _style_value(r, "stroke")
                for r in group
                if _style_value(r, "stroke") not in {"", "none", "inherit"}
            }
            if len(fills) >= 2 or len(strokes) >= 2:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "LAYOUT_SIBLING_STYLE_DRIFT",
                        "severity": "warning",
                        "message": (
                            f"{len(group)} same-size sibling rects (role '{role_name or 'unassigned'}') "
                            f"differ in fill families {sorted(fills)[:4]} / stroke families {sorted(strokes)[:4]}."
                        ),
                        "threshold_source": threshold_source,
                    }
                )


def _load_slide_required_bindings(
    svg_path: Path, page_id: str, cache: dict[Path, dict[str, list[dict[str, Any]]]]
) -> list[dict[str, Any]]:
    if svg_path.name == "slide.svg" and svg_path.parent.parent.name == "pages":
        rdir = svg_path.parent.parent.parent
        slide_id = svg_path.parent.name or page_id
    elif svg_path.parent.name == "svg_output" and (
        svg_path.parent.parent.name == "staging"
        or svg_path.parent.parent.name.startswith(".build_staging.")
    ):
        m = _STAGED_SVG_NAME_RE.match(svg_path.name)
        if not m:
            return []
        rdir = svg_path.parent.parent.parent
        slide_id = m.group(1)
    else:
        return []
    if rdir not in cache:
        mapping: dict[str, list[dict[str, Any]]] = {}
        plan_path = rdir / "storyline_plan.json"
        if plan_path.is_file():
            try:
                pdoc = json.loads(plan_path.read_text(encoding="utf-8"))
                for sl in pdoc.get("slides", []):
                    if isinstance(sl, dict) and sl.get("slide_id"):
                        rbs = [rb for rb in (sl.get("required_bindings") or []) if isinstance(rb, dict) and rb.get("fact_id")]
                        mapping[str(sl["slide_id"])] = rbs
            except Exception:
                pass
        cache[rdir] = mapping
    return cache[rdir].get(slide_id, [])


def lint_pre_svgs(
    svg_paths: list[Path],
    contract: dict[str, Any],
    run_vendor_checker: bool = True,
    require_6zones: bool | None = None,
) -> dict[str, Any]:
    """Run deterministic pre-compile checks on SVG files."""
    if require_6zones is None:
        require_6zones = bool(contract.get("legacy_6zone") is True)
    findings: list[dict[str, Any]] = []
    carriers_diagnostic: dict[str, Any] = {}
    plan_cache: dict[Path, dict[str, str]] = {}
    plan_ref_cache: dict[Path, dict[str, list[str]]] = {}
    plan_req_bind_cache: dict[Path, dict[str, list[dict[str, Any]]]] = {}
    fact_cache: dict[Path, dict[str, Any] | None] = {}
    all_bindings: list[dict[str, Any]] = []
    titles_by_page: dict[str, str] = {}
    layout_checks = contract.get("layout_checks") or {}
    zones_6 = contract.get("zones_6", {})
    zone_id_map = {
        "zone_nav_bar": "nav_bar",
        "zone_status_badge": "status_badge",
        "zone_title_band": "title_band",
        "zone_subtitle_scope": "subtitle_scope",
        "zone_canvas_body": "canvas_body",
        "zone_footer_source": "footer_source",
    }
    margin_ratio = float(contract.get("typography", {}).get("text_margin_buffer_ratio", 0.12))
    banned_charts = {str(c).lower() for c in contract.get("l1_locks", {}).get("banned_charts", [])}

    if not svg_paths:
        findings.append({"page_id": "deck", "rule_id": "EMPTY_SVG_COLLECTION", "message": "No SVG slides provided."})
        return {"ok": False, "stage": "pre", "findings": findings, "carriers_diagnostic": carriers_diagnostic}

    for svg_path in svg_paths:
        page_id = svg_path.parent.name if svg_path.name == "slide.svg" else svg_path.stem
        raw_text = svg_path.read_text(encoding="utf-8")
        try:
            root = parse_xml_safe(raw_text)
        except EngineError as exc:
            findings.append({"page_id": page_id, "rule_id": exc.code, "message": exc.message})
            continue

        # 1. Validated <filter> allowlist & forbidden <mask>
        _validate_svg_filters(root, page_id, findings)
        carrier = _load_slide_visual_carrier(svg_path, page_id, plan_cache)
        _check_carrier_degradation(root, page_id, carrier, findings)

        # V7: declarative semantic bindings + SVG banned wording + layout integrity (yellow family)
        page_bindings, has_fact_base = _collect_fact_bindings(
            root, page_id, svg_path, fact_cache, findings
        )
        all_bindings.extend(page_bindings)
        rdir_for_page = _rdir_for_svg(svg_path)
        fact_doc_for_page = (
            _load_fact_base_for_rdir(rdir_for_page, fact_cache)
            if rdir_for_page is not None
            else None
        )
        if fact_doc_for_page is not None:
            findings.extend(check_svg_banned_wording(root, page_id, fact_doc_for_page))
        for ref_id in _load_slide_fact_refs(svg_path, page_id, plan_ref_cache):
            known_ids = {
                str(f.get("fact_id") or "").strip()
                for f in (fact_doc_for_page or {}).get("facts", [])
                if isinstance(f, dict) and f.get("fact_id")
            }
            if ref_id not in known_ids:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "UNKNOWN_FACT_REF",
                        "message": f"Plan fact_refs references fact_id '{ref_id}' not present in confirmed fact_base.",
                    }
                )
        if has_fact_base and not page_bindings and carrier in _STRUCTURED_CARRIERS:
            findings.append(
                {
                    "page_id": page_id,
                    "rule_id": "UNBOUND_STRUCTURED_PAGE",
                    "severity": "warning",
                    "message": f"Structured page (visual_carrier='{carrier}') declares zero data-fact-id bindings.",
                }
            )
        req_bindings = _load_slide_required_bindings(svg_path, page_id, plan_req_bind_cache)
        if req_bindings:
            present_pairs = {(b["fact_id"], b["field"]) for b in page_bindings}
            present_fids = {b["fact_id"] for b in page_bindings}
            for rb in req_bindings:
                rb_fid = str(rb["fact_id"]).strip()
                rb_field = str(rb.get("field") or "").strip() or None
                satisfied = (rb_fid, rb_field) in present_pairs if rb_field else (rb_fid in present_fids)
                if not satisfied:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "REQUIRED_BINDING_MISSING",
                            "message": (
                                f"Slide '{page_id}' is missing required declarative SVG binding for "
                                f"fact '{rb_fid}'" + (f" field '{rb_field}'" if rb_field else "") + "."
                            ),
                        }
                    )
        _lint_page_layout(root, page_id, layout_checks, findings)
        title_text = _extract_title_text(root)
        if title_text:
            titles_by_page[page_id] = title_text

        seen_zones: set[str] = set()
        for elem in root.iter():
            tag = elem.tag.split("}")[-1].lower()

            # 2. G6 placeholder hygiene
            if tag in {"text", "tspan"}:
                txt = "".join(elem.itertext()).strip()
                if txt and _PLACEHOLDER_RE.search(txt):
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "G6_HYGIENE_PLACEHOLDER",
                            "message": f"Unreplaced placeholder text found: {txt[:60]!r}",
                        }
                    )

            # 3. 6-zone 0-jitter & finite bounds check
            raw_bounds = elem.attrib.get("data-pptx-bounds")
            if raw_bounds is not None and _parse_bounds(raw_bounds) is None:
                findings.append(
                    {
                        "page_id": page_id,
                        "rule_id": "INVALID_ZONE_BOUNDS",
                        "message": f"Non-finite or malformed data-pptx-bounds={raw_bounds!r} on id={elem.attrib.get('id', '')!r}.",
                    }
                )
            eid = elem.attrib.get("id", "")
            if require_6zones and eid in zone_id_map:
                seen_zones.add(eid)
                zkey = zone_id_map[eid]
                expected = zones_6.get(zkey)
                actual = _parse_bounds(raw_bounds)
                if expected and actual:
                    for idx, dim in enumerate(("x", "y", "w", "h")):
                        if abs(actual[idx] - float(expected[dim])) > 0.5:
                            findings.append(
                                {
                                    "page_id": page_id,
                                    "rule_id": "ZONE_6_JITTER",
                                    "message": f"{eid}.{dim}={actual[idx]} drifts > 0.5px from {expected[dim]}",
                                }
                            )

            # 4. G2 0-baseline check on native chart metadata or annotated SVG chart groups
            if tag == "metadata" and elem.attrib.get("type") == "application/json":
                try:
                    meta = json.loads((elem.text or "").strip())
                    ctype = str(meta.get("chart_type") or meta.get("type") or "").lower()
                    if ctype and ctype in banned_charts:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "L1_BANNED_CHART",
                                "message": f"Banned chart type '{ctype}' in metadata.",
                            }
                        )
                    if any(k in ctype for k in ("bar", "column", "area")):
                        axes_val_min = ((meta.get("axes") or {}).get("value") or {}).get("minimum")
                        y_axis_min = (meta.get("y_axis") or {}).get("min")
                        y_min = meta.get("y_min")
                        for cand_min in (y_min, y_axis_min, axes_val_min):
                            if isinstance(cand_min, (int, float)) and not isinstance(cand_min, bool) and cand_min > 0:
                                findings.append(
                                    {
                                        "page_id": page_id,
                                        "rule_id": "G2_ZERO_BASELINE",
                                        "message": f"Chart '{ctype}' truncates zero baseline (min={cand_min}).",
                                    }
                                )
                                break
                except Exception:
                    pass
            if "data-y-min" in elem.attrib:
                try:
                    ymin = float(elem.attrib["data-y-min"])
                    if ymin > 0:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "G2_ZERO_BASELINE",
                                "message": f"SVG chart truncates zero baseline (data-y-min={ymin}).",
                            }
                        )
                except ValueError:
                    pass

            # 5. BT.709 grayscale delta on inline series colors
            if "data-chart-series-colors" in elem.attrib and elem.attrib.get("data-dual-encoded") != "true":
                cols = [c.strip() for c in elem.attrib["data-chart-series-colors"].split(",") if _HEX_RE.match(c.strip())]
                for i in range(len(cols) - 1):
                    d = abs(bt709_luma_255(_parse_hex(cols[i], "s")) - bt709_luma_255(_parse_hex(cols[i + 1], "s")))
                    if d < 12.0:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "GRAYSCALE_FAIL",
                                "message": f"Inline series[{i}] vs [{i+1}] luma delta={d:.1f} < 12 without dual encoding.",
                            }
                        )

        # 6. WCAG contrast (innermost enclosing background rect) & 12% text width headroom
        rects: list[tuple[float, float, float, float, str]] = []
        for elem in root.iter():
            if elem.tag.split("}")[-1].lower() == "rect":
                f = elem.attrib.get("fill", "").strip()
                if _HEX_RE.match(f):
                    rx = _parse_px(elem.attrib.get("x"), 0.0) or 0.0
                    ry = _parse_px(elem.attrib.get("y"), 0.0) or 0.0
                    rw = _parse_px(elem.attrib.get("width"), 0.0) or 0.0
                    rh = _parse_px(elem.attrib.get("height"), 0.0) or 0.0
                    if rw > 0 and rh > 0:
                        rects.append((rx, ry, rw, rh, f))

        def _enclosing_bg(px: float | None, py: float | None, fallback: str = "#FFFFFF") -> str:
            if px is None or py is None:
                return fallback
            chosen = fallback
            for rx, ry, rw, rh, fill_hex in rects:
                if rx <= px <= (rx + rw) and ry <= py <= (ry + rh):
                    chosen = fill_hex
            return chosen

        def _check_text_node(t: Any, bounds: tuple[float, float, float, float] | None, group_bg: str) -> None:
            fsize = _parse_px(t.attrib.get("font-size"), 16.0) or 16.0
            is_bold = str(t.attrib.get("font-weight", "")).lower() in {"bold", "700", "800", "900"}
            anchor = str(t.attrib.get("text-anchor", "start")).strip().lower()
            parent_x = _parse_px(t.attrib.get("x"))
            parent_y = _parse_px(t.attrib.get("y"))

            tspans = [c for c in t if c.tag.split("}")[-1].lower() == "tspan"]
            # Each line entry: (lx, ly, lanchor, segments: list[tuple[raw_txt, fill, fsize, bold]])
            line_groups: list[tuple[float | None, float | None, str, list[tuple[str, str, float, bool]]]] = []
            if tspans:
                cur_y = parent_y
                cur_group: tuple[float | None, float | None, str, list[tuple[str, str, float, bool]]] | None = None
                head_raw = t.text or ""
                if head_raw.strip():
                    cur_group = (
                        parent_x,
                        parent_y,
                        anchor,
                        [(head_raw, (t.attrib.get("fill") or "").strip(), fsize, is_bold)],
                    )
                for sp in tspans:
                    ltxt_raw = "".join(sp.itertext())
                    tail_raw = sp.tail or ""
                    has_x = "x" in sp.attrib
                    has_y = "y" in sp.attrib
                    dy_val = _parse_px(sp.attrib.get("dy"), 0.0) or 0.0 if "dy" in sp.attrib else 0.0
                    repositioned = has_x or has_y or abs(dy_val) > 1e-6
                    lx = _parse_px(sp.attrib.get("x"), parent_x)
                    if has_y:
                        cur_y = _parse_px(sp.attrib.get("y"), cur_y)
                    elif "dy" in sp.attrib:
                        cur_y = (cur_y if cur_y is not None else 0.0) + dy_val

                    lfill = (sp.attrib.get("fill") or t.attrib.get("fill") or "").strip()
                    lfsize = _parse_px(sp.attrib.get("font-size"), fsize) or fsize
                    lbold = (
                        str(sp.attrib.get("font-weight", "")).lower() in {"bold", "700", "800", "900"}
                        if "font-weight" in sp.attrib
                        else is_bold
                    )
                    lanchor = str(sp.attrib.get("text-anchor", anchor)).strip().lower()

                    if cur_group is None or repositioned:
                        if cur_group is not None:
                            line_groups.append(cur_group)
                        cur_group = (lx, cur_y, lanchor, [])
                    if ltxt_raw.strip() or (cur_group[3] and ltxt_raw):
                        cur_group[3].append((ltxt_raw, lfill, lfsize, lbold))
                    if tail_raw.strip() or (cur_group[3] and tail_raw):
                        cur_group[3].append((tail_raw, (t.attrib.get("fill") or "").strip(), fsize, is_bold))
                if cur_group is not None and cur_group[3]:
                    line_groups.append(cur_group)
            else:
                txt = "".join(t.itertext()).strip()
                if txt:
                    line_groups.append(
                        (parent_x, parent_y, anchor, [(txt, (t.attrib.get("fill") or "").strip(), fsize, is_bold)])
                    )

            for lx, ly, lanchor, segs in line_groups:
                if not segs:
                    continue
                bg_hex = _enclosing_bg(lx, ly, group_bg)
                bg_rgb = _parse_hex(bg_hex, "bg")
                for seg_txt, seg_fill, seg_fsize, seg_bold in segs:
                    if not seg_txt.strip():
                        continue
                    if _HEX_RE.match(seg_fill):
                        cr = contrast_ratio(_parse_hex(seg_fill, "text"), bg_rgb)
                        is_large = seg_fsize >= 24.0 or (seg_bold and seg_fsize >= 18.66)
                        req = 3.0 if is_large else 4.5
                        if cr < req:
                            findings.append(
                                {
                                    "page_id": page_id,
                                    "rule_id": "WCAG_CONTRAST_FAIL",
                                    "message": f"Text {seg_txt.strip()[:25]!r} contrast {cr:.2f}:1 < {req}:1 against {bg_hex}.",
                                }
                            )
                full_line_txt = "".join(s[0] for s in segs).strip()
                if bounds is not None and lx is not None and full_line_txt:
                    raw_w = sum(_estimate_text_width_px(s[0], s[2]) for s in segs)
                    est_w = raw_w * (1.0 + margin_ratio)
                    if lanchor == "middle":
                        left_edge, right_edge = lx - est_w / 2.0, lx + est_w / 2.0
                    elif lanchor == "end":
                        left_edge, right_edge = lx - est_w, lx
                    else:
                        left_edge, right_edge = lx, lx + est_w
                    bound_left, bound_right = bounds[0], bounds[0] + bounds[2]
                    if right_edge > bound_right or left_edge < (bound_left - 1.0):
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "TEXT_HEADROOM_OVERFLOW",
                                "message": (
                                    f"Text {full_line_txt[:25]!r} with {int(margin_ratio*100)}% buffer "
                                    f"[{left_edge:.1f}..{right_edge:.1f}] exceeds bound [{bound_left:.1f}..{bound_right:.1f}]."
                                ),
                            }
                        )

        checked_text_ids: set[int] = set()
        for g in root.iter():
            if g.tag.split("}")[-1].lower() != "g":
                continue
            bounds = _parse_bounds(g.attrib.get("data-pptx-bounds"))
            group_bg = "#FFFFFF"
            for child in g:
                if child.tag.split("}")[-1].lower() == "rect":
                    f = child.attrib.get("fill", "").strip()
                    if _HEX_RE.match(f):
                        group_bg = f
                        break
            for t in g:
                if t.tag.split("}")[-1].lower() == "text" and id(t) not in checked_text_ids:
                    checked_text_ids.add(id(t))
                    _check_text_node(t, bounds, group_bg)
        for t in root.iter():
            if t.tag.split("}")[-1].lower() == "text" and id(t) not in checked_text_ids:
                checked_text_ids.add(id(t))
                _check_text_node(t, None, "#FFFFFF")

        if require_6zones and zones_6:
            for zid, zkey in zone_id_map.items():
                if zkey in zones_6 and zid not in seen_zones:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "ZONE_6_MISSING",
                            "message": f"Required 6-zone container '{zid}' is missing.",
                        }
                    )

    if run_vendor_checker and svg_paths:
        with tempfile.TemporaryDirectory() as vtmp:
            vtmp_path = Path(vtmp)
            for sp in svg_paths:
                page_id = sp.parent.name if sp.name == "slide.svg" else sp.stem
                proc = run_ppt_master_script(
                    "svg_quality_checker.py",
                    [str(sp), "--canonical-authoring", "--stage", "final", "--json"],
                    cwd=vtmp_path,
                    check_attribution=False,
                )
                try:
                    qc_json = json.loads(proc.stdout) if proc.stdout.strip().startswith("{") else {}
                except Exception:
                    qc_json = {}
                receipt = qc_json.get("carrier_receipt")
                if receipt is None and isinstance(qc_json.get("files"), list) and qc_json["files"]:
                    receipt = (qc_json["files"][0].get("info") or {}).get("carrier_receipt")
                if receipt is not None:
                    carriers_diagnostic[page_id] = receipt
                if proc.returncode != 0:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "PPT_MASTER_SVG_CHECK",
                            "message": proc.stdout.strip()[-300:] or proc.stderr.strip()[-300:],
                        }
                    )

    # V7 deck-scope checks: cross-page binding consistency and duplicate titles
    grouped_bindings: dict[tuple[str, str | None], list[tuple[str, str]]] = {}
    for b in all_bindings:
        if b["value"] is None:
            continue
        grouped_bindings.setdefault((b["fact_id"], b["field"]), []).append(
            (b["page_id"], _norm_binding_value(b["value"]))
        )
    for (fid, field), entries in sorted(grouped_bindings.items(), key=binding_group_sort_key):
        distinct = {v for _, v in entries}
        if len(distinct) > 1:
            detail = ", ".join(f"{p}={v!r}" for p, v in entries)
            findings.append(
                {
                    "page_id": "deck",
                    "rule_id": "FACT_BINDING_CONFLICT",
                    "message": (
                        f"Fact '{fid}'"
                        + (f" field '{field}'" if field else "")
                        + f" bound with conflicting values across pages: {detail}."
                    ),
                }
            )

    titles_grouped: dict[str, list[str]] = {}
    for pid, txt in titles_by_page.items():
        titles_grouped.setdefault(_norm_binding_value(txt), []).append(pid)
    for _, pids in sorted(titles_grouped.items()):
        if len(pids) > 1:
            findings.append(
                {
                    "page_id": "deck",
                    "rule_id": "LAYOUT_DUPLICATE_TITLE",
                    "severity": "warning",
                    "message": f"Identical page title across pages: {', '.join(sorted(pids))}.",
                }
            )

    blocking = [f for f in findings if _is_blocking(f)]
    return {
        "ok": len(blocking) == 0,
        "stage": "pre",
        "findings": findings,
        "blocking_count": len(blocking),
        "carriers_diagnostic": carriers_diagnostic,
    }


def lint_post_pptx(
    pptx_path: Path,
    expected_slide_count: int | None = None,
    *,
    fact_doc: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Run deterministic post-compile OOXML + pptx_delivery_check.py checks."""
    ext_media = validate_pptx_archive(pptx_path, error_code="POST_GATE_FAILED", collect_external_media=True)
    if ext_media:
        findings = [
            {
                "page_id": Path(item["member"]).stem.split(".")[0],
                "rule_id": "POST_EXTERNAL_MEDIA_FORBIDDEN",
                "message": f"External media reference in {item['member']}: {item['target']}",
            }
            for item in ext_media
        ]
        return {"ok": False, "stage": "post", "findings": findings}
    verify_vendor_integrity()
    findings = []

    # 1. Wrap ppt-master pptx_delivery_check.py (inside temp cwd so no side-effect artifacts)
    with tempfile.TemporaryDirectory() as dtmp:
        dc_proc = run_ppt_master_script(
            "pptx_delivery_check.py",
            [str(pptx_path)],
            cwd=Path(dtmp),
            check_attribution=False,
        )
    if dc_proc.returncode != 0:
        findings.append(
            {
                "page_id": "deck",
                "rule_id": "POST_DELIVERY_CHECK_FAIL",
                "message": dc_proc.stdout.strip()[-300:] or dc_proc.stderr.strip()[-300:],
            }
        )
    else:
        try:
            dc_json = json.loads(dc_proc.stdout)
        except Exception as exc:
            findings.append(
                {
                    "page_id": "deck",
                    "rule_id": "POST_DELIVERY_CHECK_FAIL",
                    "message": f"pptx_delivery_check.py returned non-JSON output: {exc}",
                }
            )
        else:
            for adv in dc_json.get("advisories", []):
                if adv.get("category") == "external_media" or "external_media" in str(adv):
                    findings.append(
                        {
                            "page_id": "deck",
                            "rule_id": "POST_EXTERNAL_MEDIA_FORBIDDEN",
                            "message": str(adv),
                        }
                    )

    prs = Presentation(str(pptx_path))
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    if expected_slide_count is not None and len(prs.slides) != expected_slide_count:
        findings.append(
            {
                "page_id": "deck",
                "rule_id": "SLIDE_COUNT_MISMATCH",
                "message": f"Expected {expected_slide_count} slides, got {len(prs.slides)}.",
            }
        )

    with zipfile.ZipFile(pptx_path, "r") as zf:
        rels_names = sorted(n for n in zf.namelist() if n.endswith(".rels"))
        for rname in rels_names:
            rroot = parse_xml_safe(zf.read(rname))
            for rel in rroot:
                if rel.attrib.get("TargetMode", "").lower() == "external":
                    rtype = rel.attrib.get("Type", "").lower()
                    if any(k in rtype for k in ("image", "media", "video", "audio")):
                        findings.append(
                            {
                                "page_id": Path(rname).stem,
                                "rule_id": "POST_EXTERNAL_MEDIA_FORBIDDEN",
                                "message": f"External media relationship forbidden in {rname}: {rel.attrib.get('Target', '')}",
                            }
                        )

        slide_names = sorted(n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n))
        chart_names = sorted(n for n in zf.namelist() if re.match(r"^ppt/charts/chart\d+\.xml$", n))

        for sname in slide_names:
            root = parse_xml_safe(zf.read(sname))
            page_id = Path(sname).stem

            # Check <a:rPr> in runs (covers shapes and <a:tbl> cells)
            for r in root.findall(".//a:r", _NS):
                rpr = r.find("a:rPr", _NS)
                if rpr is None or rpr.find("a:latin", _NS) is None or rpr.find("a:ea", _NS) is None:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "OOXML_MISSING_FONT_TAG",
                            "message": f"Text run in {sname} missing explicit <a:latin> or <a:ea>.",
                        }
                    )

            # Check normAutofit outside <a14:m> formula containers
            for nf in root.findall(".//a:normAutofit", _NS):
                # Walk ancestors via parent map
                parent_map = {c: p for p in root.iter() for c in p}
                cur = nf
                in_formula = False
                while cur in parent_map:
                    cur = parent_map[cur]
                    if cur.tag == f"{{{_NS['a14']}}}m":
                        in_formula = True
                        break
                if not in_formula:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "OOXML_NORMAUTOFIT_FORBIDDEN",
                            "message": f"Forbidden <a:normAutofit> outside <a14:m> in {sname}.",
                        }
                    )

            # Check table <a:gridCol> widths
            for tbl in root.findall(".//a:tbl", _NS):
                cols = tbl.findall("./a:tblGrid/a:gridCol", _NS)
                if not cols or any(int(c.attrib.get("w", "0")) <= 0 for c in cols):
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "OOXML_TABLE_COL_WIDTH_MISSING",
                            "message": f"Table missing explicit positive <a:gridCol w='...'> in {sname}.",
                        }
                    )

            # Check top-level <p:spTree> shape bounds (p:sp, p:pic, p:graphicFrame)
            sp_tree = root.find("./p:cSld/p:spTree", _NS)
            if sp_tree is not None:
                for tag_name in ("p:sp", "p:pic", "p:graphicFrame"):
                    for sp in sp_tree.findall(f"./{tag_name}", _NS):
                        xfrm = sp.find("./p:spPr/a:xfrm", _NS)
                        if xfrm is None:
                            xfrm = sp.find("./p:xfrm", _NS)
                        if xfrm is None:
                            continue
                        off = xfrm.find("a:off", _NS)
                        ext = xfrm.find("a:ext", _NS)
                        if off is None or ext is None:
                            continue
                        try:
                            x, y = int(off.attrib.get("x", "0")), int(off.attrib.get("y", "0"))
                            cx, cy = int(ext.attrib.get("cx", "0")), int(ext.attrib.get("cy", "0"))
                        except ValueError:
                            findings.append(
                                {
                                    "page_id": page_id,
                                    "rule_id": "OOXML_INVALID_GEOMETRY",
                                    "message": f"Non-integer shape geometry in {sname}.",
                                }
                            )
                            continue
                        tol = 12700  # 1pt tolerance
                        if x < -tol or y < -tol or (x + cx) > (slide_w + tol) or (y + cy) > (slide_h + tol):
                            findings.append(
                                {
                                    "page_id": page_id,
                                    "rule_id": "OOXML_SHAPE_OUT_OF_BOUNDS",
                                    "message": f"Shape out of slide bounds in {sname}: ({x},{y},{cx},{cy}).",
                                }
                            )

        for cname in chart_names:
            croot = parse_xml_safe(zf.read(cname))
            for rpr in croot.findall(".//a:defRPr", _NS) + croot.findall(".//a:rPr", _NS):
                if rpr.find("a:latin", _NS) is None or rpr.find("a:ea", _NS) is None:
                    findings.append(
                        {
                            "page_id": Path(cname).stem,
                            "rule_id": "OOXML_MISSING_FONT_TAG",
                            "message": f"Chart text properties in {cname} missing <a:latin> or <a:ea>.",
                        }
                    )

    if fact_doc is not None:
        findings.extend(check_pptx_banned_wording(pptx_path, fact_doc))
    return {"ok": len(findings) == 0, "stage": "post", "findings": findings}


def run_qa_gate(
    workspace_root: str | Path,
    run_id: str,
    *,
    candidate_state: dict[str, Any] | None = None,
    candidate_manifest: dict[str, Any] | None = None,
    candidate_pptx: Path | None = None,
    commit: bool = True,
) -> dict[str, Any]:
    """Run full deterministic pre + post QA gate on a run and persist qa_report.json when commit=True."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = dict(candidate_state) if candidate_state is not None else load_run_state(rdir)
        contract = verify_contract_integrity(rdir)
        plan_doc = require_confirmed_plan(rdir, state, check_circuit_breaker=True)

        if candidate_manifest is not None:
            manifest = dict(candidate_manifest)
        else:
            bm_path = rdir / "build_manifest.json"
            if not bm_path.is_file():
                raise EngineError(
                    "STALE_BUILD_ARTIFACT",
                    "Missing build_manifest.json; run build-pptx before qa-gate.",
                )
            manifest = json.loads(bm_path.read_text(encoding="utf-8"))
        if manifest.get("stale") is True:
            raise EngineError(
                "STALE_BUILD_ARTIFACT",
                "Build manifest is stale after slide/plan changes; rebuild via build-pptx before qa-gate.",
            )
        if manifest.get("revision") != state.get("revision") or state.get(
            "last_build_manifest_sha256"
        ) != canonical_sha256(manifest):
            raise EngineError(
                "STALE_BUILD_ARTIFACT",
                "Build manifest revision/digest mismatch against run_state.json; rebuild via build-pptx.",
            )
        if manifest.get("contract_sha256") != state.get("contract_sha256") or manifest.get(
            "confirmed_plan_sha256"
        ) != canonical_plan_sha256(plan_doc):
            raise EngineError(
                "STALE_BUILD_ARTIFACT",
                "Build manifest contract/plan digest mismatch; rebuild via build-pptx.",
            )

        active_slides = resolve_active_slides(rdir, state, plan_doc)
        expected_slides = [{"slide_id": sid, "svg_sha256": file_sha256(sp)} for sid, sp in active_slides]
        if manifest.get("ordered_slides") != expected_slides:
            raise EngineError(
                "STALE_BUILD_ARTIFACT",
                "Active slide SVG hashes do not match build_manifest.json; rebuild via build-pptx.",
            )

        pptx_path = candidate_pptx or Path(
            manifest.get("export_path") or state.get("export_pptx", rdir / "exports" / f"{run_id}.pptx")
        )
        if not pptx_path.is_file() or file_sha256(pptx_path) != manifest.get("export_sha256"):
            raise EngineError(
                "STALE_BUILD_ARTIFACT",
                "Exported PPTX is missing or modified since build_manifest.json was recorded.",
            )

        svg_paths = [sp for _, sp in active_slides]
        is_rt = manifest.get("authoritative_mode") == "pptx_roundtrip"
        fb_for_post = _load_fact_base_for_rdir(rdir, {})
        if not is_rt:
            from .deck_context import find_stale_slides

            stale_slides = find_stale_slides(rdir, contract, fb_for_post, plan_doc, active_slides)
            if stale_slides:
                raise EngineError(
                    "STALE_SLIDE_CONTEXT",
                    f"{len(stale_slides)} compiled slide(s) are stale relative to current brief/fact/plan context: "
                    f"{[s['slide_id'] for s in stale_slides]}.",
                    {
                        "stale_slide_ids": [s["slide_id"] for s in stale_slides],
                        "stale_slides": stale_slides,
                    },
                )
        pre_res = lint_pre_svgs(
            svg_paths,
            contract,
            run_vendor_checker=not is_rt,
            require_6zones=(not is_rt) and bool(contract.get("legacy_6zone") is True),
        )
        if is_rt and state.get("active_roundtrip_dir"):
            qc_rt = run_ppt_master_script(
                "svg_quality_checker.py",
                [str(state["active_roundtrip_dir"]), "--roundtrip", "--json"],
                cwd=rdir,
                check_attribution=False,
            )
            if qc_rt.returncode != 0:
                pre_res["findings"].append(
                    {
                        "page_id": "roundtrip",
                        "rule_id": "PPT_MASTER_SVG_CHECK",
                        "message": qc_rt.stdout.strip()[-300:] or qc_rt.stderr.strip()[-300:],
                    }
                )
                pre_res["ok"] = False
        post_res = lint_post_pptx(
            pptx_path,
            expected_slide_count=len(active_slides),
            fact_doc=fb_for_post,
        )
        expected_native = manifest.get("expected_native_objects") or {}
        if expected_native:
            from .compiler import verify_compiled_native_objects

            try:
                verify_compiled_native_objects(
                    pptx_path,
                    expected_native,
                    ordered_slide_ids=[sid for sid, _ in active_slides],
                )
            except EngineError as exc:
                post_res["findings"].append(
                    {"page_id": "deck", "rule_id": exc.code, "message": exc.message}
                )
                post_res["ok"] = False

        all_findings = pre_res["findings"] + post_res["findings"]
        blocking_findings = [f for f in all_findings if _is_blocking(f)]
        status = "PASS" if len(blocking_findings) == 0 else "BLOCK"
        report = {
            "schema_version": "1.0",
            "run_id": run_id,
            "revision": manifest.get("revision"),
            "authoritative_mode": manifest.get("authoritative_mode"),
            "export_sha256": manifest.get("export_sha256"),
            "contract_sha256": contract["contract_sha256"],
            "round": state.get("rework_round", 0),
            "status": status,
            "pre_gate": pre_res,
            "post_gate": post_res,
            "carriers_diagnostic": pre_res.get("carriers_diagnostic", {}),
            "findings": all_findings,
            "blocking_count": len(blocking_findings),
        }
        if commit:
            atomic_write_json(rdir / "qa_report.json", report)
            state["stage"] = "ready" if status == "PASS" else "qa_blocked"
            state["qa_passed"] = status == "PASS"
            save_run_state(rdir, state)
        if status != "PASS":
            raise EngineError("QA_GATE_BLOCKED", f"QA gate blocked with {len(blocking_findings)} blocking finding(s).", report)
        return {"ok": True, **report}
