"""Multi-client color theme schema, WCAG 2.2, 75-20-5, and BT.709 grayscale validator."""

from __future__ import annotations

import json
import math
import re
from pathlib import Path
from typing import Any

from .errors import EngineError
from .security import canonical_sha256, project_root, resolve_contained_path

_HEX_COLOR_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")

REQUIRED_COLOR_SLOTS = (
    "bg",
    "surface",
    "text_primary",
    "text_muted",
    "accent",
    "ibcs_pos",
    "ibcs_neg",
    "ibcs_neutral",
    "series",
)


def _themes_dir() -> Path:
    return project_root() / "themes"


def _parse_hex(color: Any, slot: str) -> tuple[int, int, int]:
    if not isinstance(color, str) or not _HEX_COLOR_RE.match(color.strip()):
        raise EngineError(
            "THEME_VALIDATION_FAILED",
            f"Invalid hex color for slot '{slot}': {color!r}",
            {"slot": slot, "value": color},
        )
    h = color.strip()[1:]
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _srgb_channel(c: int) -> float:
    s = c / 255.0
    return s / 12.92 if s <= 0.04045 else ((s + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb: tuple[int, int, int]) -> float:
    r, g, b = rgb
    return 0.2126 * _srgb_channel(r) + 0.7152 * _srgb_channel(g) + 0.0722 * _srgb_channel(b)


def contrast_ratio(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> float:
    l1 = relative_luminance(c1)
    l2 = relative_luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def bt709_luma_255(rgb: tuple[int, int, int]) -> float:
    r, g, b = rgb
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def normalize_theme_data(raw: dict[str, Any]) -> dict[str, Any]:
    """Return canonicalized theme dict (uppercase #RRGGBB) for hashing & validation."""
    if not isinstance(raw, dict):
        raise EngineError("THEME_VALIDATION_FAILED", "Theme payload must be a JSON object.")
    slots = raw.get("color_slots")
    if not isinstance(slots, dict):
        raise EngineError("THEME_VALIDATION_FAILED", "Missing 'color_slots' object.")

    missing = [k for k in REQUIRED_COLOR_SLOTS if k not in slots]
    if missing:
        raise EngineError(
            "THEME_VALIDATION_FAILED",
            f"Missing required color_slots: {missing}",
            {"missing_slots": missing},
        )

    norm_slots: dict[str, Any] = {}
    for k in REQUIRED_COLOR_SLOTS:
        if k == "series":
            series = slots["series"]
            if not isinstance(series, list) or len(series) < 2 or len(series) > 6:
                raise EngineError(
                    "THEME_VALIDATION_FAILED",
                    "color_slots.series must be a list of 2 to 6 hex colors.",
                )
            norm_series = []
            for idx, item in enumerate(series):
                _parse_hex(item, f"series[{idx}]")
                norm_series.append(item.strip().upper())
            norm_slots["series"] = norm_series
        else:
            _parse_hex(slots[k], k)
            norm_slots[k] = slots[k].strip().upper()

    theme_id = str(raw.get("theme_id", "")).strip()
    if not theme_id or not re.fullmatch(r"[a-z0-9][a-z0-9_-]*", theme_id):
        raise EngineError(
            "THEME_VALIDATION_FAILED",
            f"Invalid or missing 'theme_id': {theme_id!r}",
        )
    raw_bc = raw.get("brand_compliance")
    if raw_bc is None:
        norm_bc = {
            "color_status": "generic",
            "source_reference": None,
            "logo_policy": "none",
            "rights_note": "",
        }
    elif not isinstance(raw_bc, dict):
        raise EngineError("THEME_VALIDATION_FAILED", "brand_compliance must be a JSON object.")
    else:
        color_status = str(raw_bc.get("color_status", "generic")).strip()
        if color_status not in {"generic", "approx", "verified"}:
            raise EngineError(
                "THEME_VALIDATION_FAILED",
                f"Invalid brand_compliance.color_status: {color_status!r}",
            )
        logo_policy = str(raw_bc.get("logo_policy", "none")).strip()
        if logo_policy not in {"none", "official_only", "user_provided"}:
            raise EngineError(
                "THEME_VALIDATION_FAILED",
                f"Invalid brand_compliance.logo_policy: {logo_policy!r}",
            )
        src_ref_raw = raw_bc.get("source_reference")
        if src_ref_raw is None:
            src_ref = None
        elif isinstance(src_ref_raw, str):
            src_ref = src_ref_raw.strip() or None
        else:
            raise EngineError(
                "THEME_VALIDATION_FAILED",
                "brand_compliance.source_reference must be a string or null.",
            )
        if color_status == "verified" and not src_ref:
            raise EngineError(
                "THEME_VALIDATION_FAILED",
                "brand_compliance.color_status='verified' requires a non-empty string source_reference.",
            )
        norm_bc = {
            "color_status": color_status,
            "source_reference": src_ref,
            "logo_policy": logo_policy,
            "rights_note": str(raw_bc.get("rights_note") or "").strip(),
        }
    norm = {
        "theme_id": theme_id,
        "display_name": str(raw.get("display_name", "")).strip(),
        "color_slots": norm_slots,
        "budget_ratio": raw.get("budget_ratio", {}),
        "dual_encoding": raw.get("dual_encoding", {}),
        "brand_compliance": norm_bc,
    }
    return norm


def validate_theme_dict(raw: dict[str, Any]) -> dict[str, Any]:
    """Validate theme against 75-20-5, WCAG 2.2, and BT.709 grayscale rules."""
    norm = normalize_theme_data(raw)
    slots = norm["color_slots"]
    budget = norm["budget_ratio"]
    dual = norm["dual_encoding"] if isinstance(norm["dual_encoding"], dict) else {}

    errors: list[str] = []

    # 1. 75-20-5 budget check
    if not isinstance(budget, dict):
        errors.append("Missing budget_ratio object.")
    else:
        bg_n = budget.get("bg_neutral")
        neu = budget.get("neutral")
        acc = budget.get("accent")
        if not all(
            isinstance(x, (int, float)) and not isinstance(x, bool) and math.isfinite(float(x))
            for x in (bg_n, neu, acc)
        ):
            errors.append("budget_ratio must contain finite numeric bg_neutral, neutral, accent.")
        else:
            if any(x < 0 or x > 100 for x in (bg_n, neu, acc)):
                errors.append("75-20-5 violation: budget_ratio components must each be within [0, 100].")
            if bg_n < 75:
                errors.append(f"75-20-5 violation: bg_neutral={bg_n} < 75.")
            if neu > 25:
                errors.append(f"75-20-5 violation: neutral={neu} > 25.")
            if acc > 10:
                errors.append(f"75-20-5 violation: accent={acc} > 10.")
            if abs((bg_n + neu + acc) - 100) > 1e-6:
                errors.append(f"75-20-5 violation: sum={bg_n + neu + acc} != 100.")

    # 2. WCAG 2.2 contrast checks
    rgb = {k: _parse_hex(slots[k], k) for k in REQUIRED_COLOR_SLOTS if k != "series"}
    series_rgb = [_parse_hex(c, f"series[{i}]") for i, c in enumerate(slots["series"])]

    for fg_name in ("text_primary", "text_muted"):
        for bg_name in ("bg", "surface"):
            cr = contrast_ratio(rgb[fg_name], rgb[bg_name])
            if cr < 4.5:
                errors.append(f"WCAG normal text fail: {fg_name} on {bg_name} = {cr:.2f}:1 (< 4.5:1).")

    cr_accent_bg = contrast_ratio(rgb["accent"], rgb["bg"])
    if cr_accent_bg < 3.0:
        errors.append(f"WCAG large/UI fail: accent on bg = {cr_accent_bg:.2f}:1 (< 3.0:1).")

    # 3. BT.709 grayscale distinguishability + dual encoding
    pos_sym = dual.get("ibcs_pos_symbol")
    neg_sym = dual.get("ibcs_neg_symbol")
    has_ibcs_dual = (
        isinstance(pos_sym, str)
        and isinstance(neg_sym, str)
        and bool(pos_sym.strip())
        and bool(neg_sym.strip())
        and pos_sym.strip() != neg_sym.strip()
    )
    pos_neg_delta = abs(bt709_luma_255(rgb["ibcs_pos"]) - bt709_luma_255(rgb["ibcs_neg"]))
    if pos_neg_delta < 12.0 and not has_ibcs_dual:
        errors.append(
            f"Grayscale fail: ibcs_pos vs ibcs_neg luma delta={pos_neg_delta:.1f} < 12 without dual encoding."
        )

    raw_series_dual = dual.get("series_patterns_or_markers", False)
    if not isinstance(raw_series_dual, bool):
        errors.append("dual_encoding.series_patterns_or_markers must be a strict boolean.")
    has_series_dual = raw_series_dual is True
    for i in range(len(series_rgb) - 1):
        delta = abs(bt709_luma_255(series_rgb[i]) - bt709_luma_255(series_rgb[i + 1]))
        if delta < 12.0 and not has_series_dual:
            errors.append(
                f"Grayscale fail: series[{i}] vs series[{i+1}] luma delta={delta:.1f} < 12 without dual encoding."
            )

    if errors:
        raise EngineError(
            "THEME_VALIDATION_FAILED",
            "; ".join(errors),
            {"theme_id": norm["theme_id"], "violations": errors},
        )

    return {
        "theme": norm,
        "theme_sha256": canonical_sha256(norm),
        "metrics": {
            "text_primary_on_bg": round(contrast_ratio(rgb["text_primary"], rgb["bg"]), 2),
            "text_muted_on_surface": round(contrast_ratio(rgb["text_muted"], rgb["surface"]), 2),
            "accent_on_bg": round(cr_accent_bg, 2),
            "ibcs_pos_neg_luma_delta": round(pos_neg_delta, 1),
        },
    }


def load_and_validate_theme(
    theme_id_or_path: str | Path,
    allowed_roots: list[Path] | None = None,
) -> dict[str, Any]:
    """Load theme by ID from themes/ or contained file path, then validate."""
    raw_str = str(theme_id_or_path)
    if raw_str.endswith(".json") or "/" in raw_str or "\\" in raw_str:
        roots = allowed_roots or [project_root(), Path.cwd()]
        path = resolve_contained_path(raw_str, roots)
    else:
        path = _themes_dir() / f"{raw_str}.json"
    if not path.exists():
        raise EngineError("UNKNOWN_THEME", f"Theme not found: {theme_id_or_path}")
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise EngineError("THEME_VALIDATION_FAILED", f"Invalid JSON in theme: {exc}") from exc
    return validate_theme_dict(raw)


def list_themes() -> list[dict[str, Any]]:
    """List built-in validated themes with palette summaries."""
    tdir = _themes_dir()
    items: list[dict[str, Any]] = []
    if not tdir.exists():
        return items
    for p in sorted(tdir.glob("*.json")):
        res = load_and_validate_theme(p.stem)
        t = res["theme"]
        items.append(
            {
                "theme_id": t["theme_id"],
                "display_name": t["display_name"],
                "accent": t["color_slots"]["accent"],
                "bg": t["color_slots"]["bg"],
                "surface": t["color_slots"]["surface"],
                "ibcs_pos": t["color_slots"]["ibcs_pos"],
                "ibcs_neg": t["color_slots"]["ibcs_neg"],
                "series": t["color_slots"]["series"],
                "brand_compliance": t["brand_compliance"],
                "theme_sha256": res["theme_sha256"],
            }
        )
    return items
