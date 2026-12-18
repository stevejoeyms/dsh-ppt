"""Deterministic 0-Token OOXML color resolution, WCAG contrast checks, and font fallback analysis."""

from __future__ import annotations

import colorsys
import re
from typing import Any

from pptx import Presentation

from .security import parse_xml_safe
from .theme_validator import bt709_luma_255, contrast_ratio

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")

# Safe Win/Mac/WPS font fallback mapping
FONT_FALLBACK_MAP: dict[str, dict[str, str]] = {
    "pingfang sc": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "hiragino sans gb": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "source han sans cn": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "noto sans sc": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "microsoft yahei": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "simhei": {"latin": "Arial", "ea_win": "SimHei", "ea_mac": "Heiti SC"},
    "calibri": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "arial": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "segoe ui": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
    "simsun": {"latin": "Arial", "ea_win": "SimSun", "ea_mac": "Songti SC"},
    "dengxian": {"latin": "Arial", "ea_win": "DengXian", "ea_mac": "PingFang SC"},
    "微软雅黑": {"latin": "Arial", "ea_win": "Microsoft YaHei", "ea_mac": "PingFang SC"},
}

_DEFAULT_SCHEME_FALLBACK: dict[str, str] = {
    "dk1": "#000000",
    "lt1": "#FFFFFF",
    "dk2": "#1F497D",
    "lt2": "#EEECE1",
    "accent1": "#4F81BD",
    "accent2": "#C0504D",
    "accent3": "#9BBB59",
    "accent4": "#8064A2",
    "accent5": "#4BACC6",
    "accent6": "#F79646",
    "hlink": "#0000FF",
    "folHlink": "#800080",
}


def _local_tag(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    h = hex_color.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _apply_ooxml_color_transforms(rgb: tuple[int, int, int], color_elem: Any) -> tuple[int, int, int]:
    """Apply OOXML DrawingML tint, shade, lumMod, and lumOff transforms in HLS space."""
    transforms = []
    for child in color_elem:
        tag = _local_tag(child.tag)
        if tag in {"tint", "shade", "lumMod", "lumOff"}:
            raw_val = child.attrib.get("val")
            if raw_val is not None:
                try:
                    transforms.append((tag, float(raw_val) / 100000.0))
                except ValueError:
                    continue
    if not transforms:
        return rgb

    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    for tag, factor in transforms:
        if tag == "tint":
            l = l * factor + (1.0 - factor)
        elif tag == "shade":
            l = l * factor
        elif tag == "lumMod":
            l = l * factor
        elif tag == "lumOff":
            l = l + factor
        l = max(0.0, min(1.0, l))
    nr, ng, nb = colorsys.hls_to_rgb(h, l, s)
    return (
        max(0, min(255, int(round(nr * 255.0)))),
        max(0, min(255, int(round(ng * 255.0)))),
        max(0, min(255, int(round(nb * 255.0)))),
    )


def extract_theme_scheme_colors(prs: Presentation) -> dict[str, str]:
    """Extract a:clrScheme colors from the presentation's first slide master theme part."""
    scheme = dict(_DEFAULT_SCHEME_FALLBACK)
    if not prs.slide_masters:
        return scheme

    master = prs.slide_masters[0]
    theme_part = None
    for rel in master.part.rels.values():
        if "theme" in str(rel.reltype).lower():
            theme_part = rel.target_part
            break

    if theme_part is not None:
        try:
            root = parse_xml_safe(theme_part.blob)
            for elem in root.iter():
                if _local_tag(elem.tag) == "clrScheme":
                    for slot_elem in elem:
                        slot_name = _local_tag(slot_elem.tag)
                        for child in slot_elem:
                            ctag = _local_tag(child.tag)
                            if ctag == "srgbClr":
                                val = str(child.attrib.get("val", "")).strip()
                                if _HEX6_RE.match(val):
                                    scheme[slot_name] = f"#{val.upper()}"
                                    break
                            elif ctag == "sysClr":
                                val = str(child.attrib.get("lastClr") or child.attrib.get("val") or "").strip()
                                if _HEX6_RE.match(val):
                                    scheme[slot_name] = f"#{val.upper()}"
                                    break
                    break
        except Exception:
            pass

    scheme["bg1"] = scheme.get("lt1", "#FFFFFF")
    scheme["bg2"] = scheme.get("lt2", "#EEECE1")
    scheme["tx1"] = scheme.get("dk1", "#000000")
    scheme["tx2"] = scheme.get("dk2", "#1F497D")
    return scheme


def resolve_ooxml_color_elem(
    color_elem: Any,
    scheme_colors: dict[str, str],
) -> tuple[str | None, str | None]:
    """Resolve an OOXML srgbClr or schemeClr element (with transforms) to (#RRGGBB, scheme_slot)."""
    tag = _local_tag(color_elem.tag)
    base_hex: str | None = None
    slot_name: str | None = None

    if tag == "srgbClr":
        val = str(color_elem.attrib.get("val", "")).strip()
        if _HEX6_RE.match(val):
            base_hex = f"#{val.upper()}"
    elif tag == "schemeClr":
        slot_name = str(color_elem.attrib.get("val", "")).strip()
        base_hex = scheme_colors.get(slot_name)

    if base_hex is None:
        return None, slot_name

    rgb = _apply_ooxml_color_transforms(_hex_to_rgb(base_hex), color_elem)
    return _rgb_to_hex(rgb), slot_name


def _resolve_solid_fill_xml(solid_fill_elem: Any, scheme_colors: dict[str, str]) -> tuple[str | None, str | None]:
    for child in solid_fill_elem:
        if _local_tag(child.tag) in {"srgbClr", "schemeClr"}:
            return resolve_ooxml_color_elem(child, scheme_colors)
    return None, None


def observe_colors(prs: Presentation, scheme_colors: dict[str, str] | None = None) -> list[dict[str, Any]]:
    """Measure observed fill, stroke, background, and text colors with frequency and area weighting."""
    scheme = scheme_colors or extract_theme_scheme_colors(prs)
    sw = float(getattr(prs, "slide_width", 0) or 12192000)
    sh = float(getattr(prs, "slide_height", 0) or 6858000)
    slide_area = max(1.0, sw * sh)

    containers: list[Any] = list(prs.slides) if prs.slides else list(prs.slide_masters[:1])
    stats: dict[str, dict[str, Any]] = {}

    def _record(hex_color: str | None, role: str, weight: float, slot: str | None) -> None:
        if not hex_color:
            return
        entry = stats.setdefault(
            hex_color,
            {
                "hex": hex_color,
                "count": 0,
                "area_weight": 0.0,
                "roles": set(),
                "theme_slot": slot,
            },
        )
        entry["count"] += 1
        entry["area_weight"] += max(0.0, weight)
        entry["roles"].add(role)
        if entry["theme_slot"] is None and slot is not None:
            entry["theme_slot"] = slot

    num_containers = max(1, len(containers))
    for container in containers:
        c_elem = getattr(container, "_element", None)
        if c_elem is not None:
            for elem in c_elem.iter():
                if _local_tag(elem.tag) == "bgPr":
                    for child in elem:
                        if _local_tag(child.tag) == "solidFill":
                            hx, sl = _resolve_solid_fill_xml(child, scheme)
                            _record(hx, "bg", 1.0 / num_containers, sl)

        for shape in getattr(container, "shapes", []):
            w = float(getattr(shape, "width", 0) or 0)
            h = float(getattr(shape, "height", 0) or 0)
            area_frac = min(1.0, max(0.0, (w * h) / slide_area)) / num_containers

            sp_elem = getattr(shape, "_element", None)
            if sp_elem is None:
                continue

            for elem in sp_elem.iter():
                ltag = _local_tag(elem.tag)
                if ltag == "spPr":
                    for child in elem:
                        ctag = _local_tag(child.tag)
                        if ctag == "solidFill":
                            hx, sl = _resolve_solid_fill_xml(child, scheme)
                            _record(hx, "fill", area_frac, sl)
                        elif ctag == "ln":
                            for ln_child in child:
                                if _local_tag(ln_child.tag) == "solidFill":
                                    hx, sl = _resolve_solid_fill_xml(ln_child, scheme)
                                    _record(hx, "stroke", max(0.005 / num_containers, area_frac * 0.05), sl)
                elif ltag in {"rPr", "defRPr"}:
                    for child in elem:
                        if _local_tag(child.tag) == "solidFill":
                            hx, sl = _resolve_solid_fill_xml(child, scheme)
                            _record(hx, "text", max(0.01 / num_containers, area_frac * 0.2), sl)

    results = [
        {
            "hex": item["hex"],
            "count": item["count"],
            "area_weight": round(item["area_weight"], 4),
            "roles": sorted(item["roles"]),
            "theme_slot": item["theme_slot"],
        }
        for item in stats.values()
    ]
    results.sort(key=lambda x: (-x["area_weight"], -x["count"], x["hex"]))
    return results


def extract_observed_fonts(prs: Presentation) -> list[str]:
    """Collect sorted unique font names from masters, layouts, and slides."""
    fonts: set[str] = set()

    def _scan_shapes(shapes: Any) -> None:
        for shape in shapes:
            if getattr(shape, "has_text_frame", False):
                for p in shape.text_frame.paragraphs:
                    if p.font.name:
                        fonts.add(p.font.name)
                    for run in p.runs:
                        if run.font.name:
                            fonts.add(run.font.name)

    for master in prs.slide_masters:
        _scan_shapes(master.shapes)
        for layout in master.slide_layouts:
            _scan_shapes(layout.shapes)
    for slide in prs.slides:
        _scan_shapes(slide.shapes)
    return sorted(fonts)


def build_safe_font_stack(observed: list[str]) -> dict[str, Any]:
    """Select the cross-platform safe font stack from observed source fonts."""
    mapped = FONT_FALLBACK_MAP["arial"]
    for f in observed:
        key = f.strip().lower()
        if key in FONT_FALLBACK_MAP:
            mapped = FONT_FALLBACK_MAP[key]
            break
    return {
        "latin": mapped["latin"],
        "ea_win": mapped["ea_win"],
        "ea_mac": mapped["ea_mac"],
        "svg_font_family": f"{mapped['latin']}, {mapped['ea_win']}, sans-serif",
        "observed_source_fonts": observed,
        "text_margin_buffer_ratio": 0.12,
    }


def compute_font_downgrades(observed: list[str], safe_stack: dict[str, Any]) -> list[dict[str, Any]]:
    """Report observed fonts that require fallback or cross-platform substitution."""
    downgrades: list[dict[str, Any]] = []
    for f in observed:
        key = f.strip().lower()
        if key in FONT_FALLBACK_MAP:
            mapped = FONT_FALLBACK_MAP[key]
            safe_names = {
                mapped["latin"].lower(),
                mapped["ea_win"].lower(),
                mapped["ea_mac"].lower(),
            }
            if key not in safe_names:
                downgrades.append(
                    {
                        "source_font": f,
                        "fallback_latin": mapped["latin"],
                        "fallback_ea_win": mapped["ea_win"],
                        "fallback_ea_mac": mapped["ea_mac"],
                        "reason": "cross_platform_substitution",
                    }
                )
        else:
            downgrades.append(
                {
                    "source_font": f,
                    "fallback_latin": safe_stack["latin"],
                    "fallback_ea_win": safe_stack["ea_win"],
                    "fallback_ea_mac": safe_stack["ea_mac"],
                    "reason": "unmapped_font_fallback",
                }
            )
    return downgrades


def check_native_wcag(native_theme: dict[str, Any]) -> dict[str, Any]:
    """Compute WCAG 2.2 contrast ratios and BT.709 grayscale delta for native_theme without failing."""
    slots = native_theme.get("color_slots") or {}
    bg = _hex_to_rgb(slots.get("bg", "#FFFFFF"))
    surface = _hex_to_rgb(slots.get("surface", "#F4F6F9"))
    text_primary = _hex_to_rgb(slots.get("text_primary", "#1A202C"))
    text_muted = _hex_to_rgb(slots.get("text_muted", "#4A5568"))
    accent = _hex_to_rgb(slots.get("accent", "#1B4B8A"))
    ibcs_pos = _hex_to_rgb(slots.get("ibcs_pos", "#1E6F50"))
    ibcs_neg = _hex_to_rgb(slots.get("ibcs_neg", "#B83227"))

    ratios = {
        "text_primary_on_bg": round(contrast_ratio(text_primary, bg), 2),
        "text_primary_on_surface": round(contrast_ratio(text_primary, surface), 2),
        "text_muted_on_bg": round(contrast_ratio(text_muted, bg), 2),
        "text_muted_on_surface": round(contrast_ratio(text_muted, surface), 2),
        "accent_on_bg": round(contrast_ratio(accent, bg), 2),
        "ibcs_pos_neg_luma_delta": round(abs(bt709_luma_255(ibcs_pos) - bt709_luma_255(ibcs_neg)), 1),
    }
    warnings: list[dict[str, str]] = []
    for k in ("text_primary_on_bg", "text_primary_on_surface", "text_muted_on_bg", "text_muted_on_surface"):
        if ratios[k] < 4.5:
            warnings.append(
                {
                    "code": "WCAG_CONTRAST_LOW",
                    "message": f"{k}={ratios[k]}:1 (< 4.5:1)",
                }
            )
    if ratios["accent_on_bg"] < 3.0:
        warnings.append(
            {
                "code": "WCAG_ACCENT_CONTRAST_LOW",
                "message": f"accent_on_bg={ratios['accent_on_bg']}:1 (< 3.0:1)",
            }
        )
    return {
        "ok": len(warnings) == 0,
        "ratios": ratios,
        "warnings": warnings,
    }


def analyze_template_style(
    prs: Presentation,
    native_theme: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Run full 0-Token style analysis: scheme colors, observed colors, fonts, downgrades, WCAG."""
    scheme_colors = extract_theme_scheme_colors(prs)
    observed_colors = observe_colors(prs, scheme_colors)
    observed_fonts = extract_observed_fonts(prs)
    typography = build_safe_font_stack(observed_fonts)
    font_downgrades = compute_font_downgrades(observed_fonts, typography)
    wcag_report = check_native_wcag(native_theme) if native_theme else {"ok": True, "ratios": {}, "warnings": []}

    return {
        "scheme_colors": scheme_colors,
        "observed_colors": observed_colors,
        "observed_fonts": observed_fonts,
        "typography": typography,
        "font_downgrades": font_downgrades,
        "wcag_report": wcag_report,
    }
