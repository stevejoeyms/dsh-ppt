"""PPT Master staging bridge and native PPTX compiler wrapper."""

from __future__ import annotations

import copy
import json
import os
import posixpath
import re
import shutil
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE

from .distill import resolve_template_dir
from .distill_tracks import assert_editable_variant
from .errors import EngineError
from .qa_lint import lint_pre_svgs
from .security import (
    atomic_write_bytes,
    atomic_write_json,
    atomic_write_text,
    canonical_sha256,
    parse_xml_safe,
    resolve_writable_workspace_path,
)
from .vendor import run_ppt_master_script, verify_vendor_integrity
from .workflow import (
    canonical_plan_sha256,
    file_sha256,
    invalidate_downstream_artifacts,
    load_run_state,
    require_confirmed_plan,
    resolve_active_slides,
    run_dir_for,
    run_lock,
    save_run_state,
    verify_contract_integrity,
    verify_v6_run_bundle,
)


_SVG_NS = "http://www.w3.org/2000/svg"
_XLINK_NS = "http://www.w3.org/1999/xlink"
_LOCK_ROW_RE = re.compile(r"^-\s+([^:]+):\s*(.*)$")
_PATH_TOKEN_RE = re.compile(r"[A-Za-z]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?")
_STRIP_ROUNDTRIP_ATTRS = frozenset({
    "data-pptx-object",
    "data-pptx-shape-id",
    "data-pptx-shape-scope",
    "data-pptx-frame",
    "data-pptx-shape-name",
    "data-name",
    "data-pptx-prst",
    "data-pptx-preview-sha256",
    "data-pptx-part",
    "data-pptx-placeholder-local-geometry",
    "data-ph-type",
    "visibility",
    "pointer-events",
    "data-pptx-text-baseline",
})


def _resolve_structure_mode(contract: dict[str, Any]) -> tuple[str, str | None, Path]:
    """Determine compilation structure mode (structured vs flat) and explicit fallback_reason."""
    tdir = resolve_template_dir(contract["template_alias"])
    layout_mode = str((contract.get("rule_pack") or {}).get("layout_mode") or "").strip().lower()
    has_structured_specs = (
        (tdir / "design_spec.md").is_file()
        and (tdir / "spec_lock.md").is_file()
        and (tdir / "layout_catalog.yaml").is_file()
    )
    if layout_mode == "flat":
        return "flat", "legacy_flat_mode", tdir
    if not has_structured_specs:
        return "flat", "missing_structured_template_specs", tdir
    return "structured", None, tdir


def _spec_lock_common_sections(
    contract: dict[str, Any],
    primary_language: str,
    deck_title: str = "Executive Presentation",
) -> str:
    w = contract["canvas"]["width_px"]
    h = contract["canvas"]["height_px"]
    typo = contract["typography"]
    profile = contract.get("profile", {})
    colors = contract["color_slots"]
    ff = typo["svg_font_family"]
    body_pt = int(profile.get("body_font_pt_min", 14) or 14)
    body_px = round(body_pt / 0.75)
    title_px = round(max(24, body_pt + 10) / 0.75)
    sub_px = round(max(12, body_pt - 2) / 0.75)
    foot_px = round(max(10, body_pt - 4) / 0.75)
    return f"""## communication
- primary_language: {primary_language}
- audience: Executive Stakeholders
- objective: Present structured evidence with clear takeaway and visual hierarchy.
- core_message: {deck_title}

## canvas
- format: 16:9
- viewBox: 0 0 {w} {h}

## typography
- font_family: {ff}
- title_family: {ff}
- body_family: {ff}
- title: {title_px}
- subtitle: {sub_px}
- body: {body_px}
- footnote: {foot_px}

## colors
- bg: {colors['bg']}
- secondary_bg: {colors['surface']}
- text: {colors['text_primary']}
- text_secondary: {colors['text_muted']}
- primary: {colors['accent']}
- accent: {colors['accent']}"""


def _build_flat_spec_lock(
    contract: dict[str, Any],
    primary_language: str = "zh-CN",
    deck_title: str = "Executive Presentation",
) -> str:
    common = _spec_lock_common_sections(contract, primary_language, deck_title=deck_title)
    return f"""# Spec Lock ({contract['template_alias']} / {contract['theme_id']})

{common}

## pptx_structure
- mode: flat
"""


def _collect_slide_native_marker_keys(svg_path: Path) -> list[str]:
    root = parse_xml_safe(svg_path.read_text(encoding="utf-8"))
    keys: list[str] = []
    for elem in root.iter():
        val = (elem.attrib.get("data-pptx-replace-with") or "").strip().lower()
        if val in {"chart", "table"}:
            key = (elem.attrib.get("id") or "").strip()
            if not key:
                meta_raw = elem.attrib.get("data-pptx-chart") or elem.attrib.get("data-pptx-table") or ""
                if meta_raw:
                    try:
                        key = str(json.loads(meta_raw).get("name") or "").strip()
                    except json.JSONDecodeError:
                        key = ""
            if key:
                keys.append(key)
    return keys


def _build_content_outline_ix(plan_doc: dict[str, Any], staged_svgs: list[Path]) -> str:
    ordered_plan = sorted(
        plan_doc.get("slides", []),
        key=lambda s: (s.get("seq", 10**9), str(s.get("slide_id", ""))),
    )
    blocks: list[str] = []
    for idx, svg_path in enumerate(staged_svgs, start=1):
        sl = ordered_plan[idx - 1] if idx - 1 < len(ordered_plan) else {}
        title = str(sl.get("title") or f"Slide {idx}").strip()
        audience_move = str(sl.get("audience_move") or "Inform executive decision").strip()
        relationships = str(sl.get("relationships") or "structured evidence summary").strip()
        lines = [
            f"### Slide {idx:02d} - {title}",
            f"- **Audience move**: {audience_move}",
            f"- **Relationships**: {relationships}",
        ]
        marker_keys = _collect_slide_native_marker_keys(svg_path)
        if marker_keys:
            lines.append("- **Native-ready**: " + "; ".join(f"{k}=yes" for k in marker_keys))
        blocks.append("\n".join(lines))
    return "## IX. Content Outline\n\n" + "\n\n".join(blocks) + "\n"


def _parse_template_masters(tdir: Path, alias: str) -> list[tuple[str, str]]:
    """Extract (master_key, master_name) pairs from template spec_lock.md."""
    lock_path = tdir / "spec_lock.md"
    masters: list[tuple[str, str]] = []
    if lock_path.is_file():
        in_masters = False
        for raw_line in lock_path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if line.startswith("## "):
                in_masters = line[3:].strip() == "pptx_masters"
                continue
            if in_masters:
                m = _LOCK_ROW_RE.fullmatch(line)
                if m and m.group(1).strip() and m.group(2).strip():
                    masters.append((m.group(1).strip(), m.group(2).strip()))
    if not masters:
        masters.append(("master-0", f"{alias} Master"))
    return masters


def _is_full_canvas_rect_elem(elem: ET.Element, width: int, height: int) -> bool:
    tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
    if tag != "rect":
        return False
    x = (elem.get("x") or "0").strip().removesuffix("px")
    y = (elem.get("y") or "0").strip().removesuffix("px")
    w = (elem.get("width") or "").strip().removesuffix("px")
    h = (elem.get("height") or "").strip().removesuffix("px")
    try:
        x_ok = float(x) == 0.0
        y_ok = float(y) == 0.0
        w_ok = w == "100%" or abs(float(w) - float(width)) <= 1.0
        h_ok = h == "100%" or abs(float(h) - float(height)) <= 1.0
        return x_ok and y_ok and w_ok and h_ok
    except ValueError:
        return False


def _parse_svg_viewbox(root: ET.Element, default_w: float, default_h: float) -> tuple[float, float]:
    vb = (root.get("viewBox") or "").strip()
    if vb:
        parts = [p for p in re.split(r"[\s,]+", vb) if p]
        if len(parts) == 4:
            try:
                w, h = float(parts[2]), float(parts[3])
                if w > 0 and h > 0:
                    return w, h
            except ValueError:
                pass
    try:
        w = float((root.get("width") or "").removesuffix("px"))
        h = float((root.get("height") or "").removesuffix("px"))
        if w > 0 and h > 0:
            return w, h
    except ValueError:
        pass
    return default_w, default_h


def _scale_num_str(raw: str | None, factor: float) -> str | None:
    if raw is None:
        return None
    s = raw.strip()
    suffix = "px" if s.endswith("px") else ""
    num_s = s[:-2] if suffix else s
    try:
        val = float(num_s) * factor
        return f"{val:.2f}".rstrip("0").rstrip(".") + suffix
    except ValueError:
        return raw


def _scale_svg_path_d(d: str, sx: float, sy: float) -> str:
    tokens = _PATH_TOKEN_RE.findall(d)
    out: list[str] = []
    cmd = ""
    i = 0
    while i < len(tokens):
        tok = tokens[i]
        if tok.isalpha():
            cmd = tok
            out.append(tok)
            i += 1
            continue
        upper = cmd.upper()
        if upper in {"M", "L", "T"} and i + 1 < len(tokens):
            out.append(f"{float(tokens[i]) * sx:.2f}".rstrip("0").rstrip("."))
            out.append(f"{float(tokens[i + 1]) * sy:.2f}".rstrip("0").rstrip("."))
            i += 2
        elif upper == "H":
            out.append(f"{float(tokens[i]) * sx:.2f}".rstrip("0").rstrip("."))
            i += 1
        elif upper == "V":
            out.append(f"{float(tokens[i]) * sy:.2f}".rstrip("0").rstrip("."))
            i += 1
        elif upper in {"S", "Q"} and i + 3 < len(tokens):
            for k in range(2):
                out.append(f"{float(tokens[i + 2 * k]) * sx:.2f}".rstrip("0").rstrip("."))
                out.append(f"{float(tokens[i + 2 * k + 1]) * sy:.2f}".rstrip("0").rstrip("."))
            i += 4
        elif upper == "C" and i + 5 < len(tokens):
            for k in range(3):
                out.append(f"{float(tokens[i + 2 * k]) * sx:.2f}".rstrip("0").rstrip("."))
                out.append(f"{float(tokens[i + 2 * k + 1]) * sy:.2f}".rstrip("0").rstrip("."))
            i += 6
        elif upper == "A" and i + 6 < len(tokens):
            out.append(f"{float(tokens[i]) * sx:.2f}".rstrip("0").rstrip("."))
            out.append(f"{float(tokens[i + 1]) * sy:.2f}".rstrip("0").rstrip("."))
            out.extend(tokens[i + 2 : i + 5])
            out.append(f"{float(tokens[i + 5]) * sx:.2f}".rstrip("0").rstrip("."))
            out.append(f"{float(tokens[i + 6]) * sy:.2f}".rstrip("0").rstrip("."))
            i += 7
        else:
            out.append(tok)
            i += 1
    return " ".join(out)


def _scale_svg_atom(elem: ET.Element, sx: float, sy: float) -> None:
    if abs(sx - 1.0) <= 1e-4 and abs(sy - 1.0) <= 1e-4:
        return
    s_avg = (sx + sy) / 2.0
    for attr in ("x", "width", "x1", "x2", "cx", "rx"):
        if attr in elem.attrib:
            elem.set(attr, _scale_num_str(elem.get(attr), sx) or "")
    for attr in ("y", "height", "y1", "y2", "cy", "ry"):
        if attr in elem.attrib:
            elem.set(attr, _scale_num_str(elem.get(attr), sy) or "")
    for attr in ("r", "font-size", "stroke-width"):
        if attr in elem.attrib:
            elem.set(attr, _scale_num_str(elem.get(attr), s_avg) or "")
    if "d" in elem.attrib:
        elem.set("d", _scale_svg_path_d(elem.get("d") or "", sx, sy))
    if "points" in elem.attrib:
        pts = [p for p in re.split(r"[\s,]+", (elem.get("points") or "").strip()) if p]
        scaled_pts: list[str] = []
        for idx in range(0, len(pts) - 1, 2):
            try:
                scaled_pts.append(f"{float(pts[idx]) * sx:.2f},{float(pts[idx + 1]) * sy:.2f}")
            except ValueError:
                scaled_pts.append(f"{pts[idx]},{pts[idx + 1]}")
        elem.set("points", " ".join(scaled_pts))
    for child in elem:
        ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if ctag == "tspan":
            for attr in ("x", "dx"):
                if attr in child.attrib:
                    child.set(attr, _scale_num_str(child.get(attr), sx) or "")
            for attr in ("y", "dy"):
                if attr in child.attrib:
                    child.set(attr, _scale_num_str(child.get(attr), sy) or "")
            if "font-size" in child.attrib:
                child.set("font-size", _scale_num_str(child.get("font-size"), s_avg) or "")


def _clean_layer_atom(elem: ET.Element, layer: str, sx: float, sy: float, root_font: str) -> ET.Element:
    atom = copy.deepcopy(elem)
    for k in list(atom.attrib):
        if k in _STRIP_ROUNDTRIP_ATTRS:
            del atom.attrib[k]
    xlink_href = atom.attrib.pop(f"{{{_XLINK_NS}}}href", None)
    if xlink_href and "href" not in atom.attrib:
        atom.set("href", xlink_href)
    _scale_svg_atom(atom, sx, sy)
    atom.set("data-pptx-layer", layer)
    tag = atom.tag.split("}")[-1] if "}" in atom.tag else atom.tag
    if tag == "text" and not atom.get("font-family") and root_font:
        atom.set("font-family", root_font)
    return atom


def _extract_layer_atoms_from_svg(
    svg_path: Path,
    layer: str,
    canvas_w: int,
    canvas_h: int,
) -> list[ET.Element]:
    root = parse_xml_safe(svg_path.read_bytes())
    src_w, src_h = _parse_svg_viewbox(root, float(canvas_w), float(canvas_h))
    sx = float(canvas_w) / src_w
    sy = float(canvas_h) / src_h
    root_font = (root.get("font-family") or "Arial, sans-serif").strip()
    atoms: list[ET.Element] = []
    visual_tags = {"image", "rect", "path", "line", "circle", "ellipse", "polygon", "polyline", "text"}

    def _collect(node: ET.Element) -> None:
        tag = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if tag in {"defs", "metadata", "title", "desc", "style", "namedview"}:
            return
        if (
            node.get("data-ph-type") is not None
            or node.get("data-pptx-placeholder") is not None
            or node.get("data-pptx-placeholder-local-geometry") is not None
            or node.get("visibility") == "hidden"
        ):
            return
        if _is_full_canvas_rect_elem(node, round(src_w), round(src_h)):
            return
        if tag == "g":
            for child in list(node):
                _collect(child)
            return
        if tag not in visual_tags:
            return
        if tag == "path":
            fill_val = (node.get("fill") or "").strip().lower()
            stroke_val = (node.get("stroke") or "").strip().lower()
            if fill_val == "none" and stroke_val in {"", "none"}:
                return
        atoms.append(_clean_layer_atom(node, layer, sx, sy, root_font))

    for child in list(root):
        _collect(child)
    return atoms


def _extract_layer_atoms_from_clean_pptx(
    clean_pptx: Path,
    staging: Path,
    canvas_w: int,
    canvas_h: int,
) -> tuple[list[ET.Element], list[ET.Element]]:
    prs = Presentation(str(clean_pptx))
    sw = float(getattr(prs, "slide_width", 0) or 1)
    sh = float(getattr(prs, "slide_height", 0) or 1)
    img_dir = staging / "images"

    def _extract_container(shapes: Any, layer: str) -> list[ET.Element]:
        out: list[ET.Element] = []
        for idx, shape in enumerate(shapes, start=1):
            if getattr(shape, "is_placeholder", False):
                continue
            x = (float(getattr(shape, "left", 0) or 0) / sw) * canvas_w
            y = (float(getattr(shape, "top", 0) or 0) / sh) * canvas_h
            w = (float(getattr(shape, "width", 0) or 0) / sw) * canvas_w
            h = (float(getattr(shape, "height", 0) or 0) / sh) * canvas_h
            if w <= 0 or h <= 0:
                continue
            if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
                img_dir.mkdir(parents=True, exist_ok=True)
                ext = getattr(shape.image, "ext", "png") or "png"
                fname = f"client_{layer}_{idx}.{ext}"
                (img_dir / fname).write_bytes(shape.image.blob)
                el = ET.Element(f"{{{_SVG_NS}}}image", {
                    "data-pptx-layer": layer,
                    "href": f"../images/{fname}",
                    "x": f"{x:.2f}",
                    "y": f"{y:.2f}",
                    "width": f"{w:.2f}",
                    "height": f"{h:.2f}",
                    "preserveAspectRatio": "none",
                })
                out.append(el)
                continue
            fill_hex = None
            try:
                if getattr(shape.fill, "type", None) == MSO_FILL.SOLID:
                    fc = shape.fill.fore_color
                    if fc.type == MSO_COLOR_TYPE.RGB and fc.rgb is not None:
                        fill_hex = f"#{fc.rgb}"
            except Exception:
                fill_hex = None
            if fill_hex:
                out.append(ET.Element(f"{{{_SVG_NS}}}rect", {
                    "data-pptx-layer": layer,
                    "x": f"{x:.2f}",
                    "y": f"{y:.2f}",
                    "width": f"{w:.2f}",
                    "height": f"{h:.2f}",
                    "fill": fill_hex,
                }))
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                txt = shape.text_frame.text.strip()
                t_el = ET.Element(f"{{{_SVG_NS}}}text", {
                    "data-pptx-layer": layer,
                    "x": f"{x + 8:.2f}",
                    "y": f"{y + min(h * 0.7, 24.0):.2f}",
                    "font-family": "Arial, sans-serif",
                    "font-size": "16",
                    "fill": "#1A202C",
                })
                t_el.text = txt
                out.append(t_el)
        return out

    m_atoms = _extract_container(prs.slide_masters[0].shapes, "master") if prs.slide_masters else []
    l_atoms = _extract_container(prs.slide_layouts[0].shapes, "layout") if prs.slide_layouts else []
    return m_atoms, l_atoms


def _collect_client_layer_atoms(
    tdir: Path,
    staging: Path,
    canvas_w: int,
    canvas_h: int,
) -> tuple[list[ET.Element], list[ET.Element]]:
    master_svgs = sorted((tdir / "svg").glob("master_*.svg")) or sorted((tdir / "templates").glob("master_*.svg"))
    layout_svgs = sorted((tdir / "svg").glob("layout_*.svg")) or sorted((tdir / "templates").glob("layout_*.svg"))
    if master_svgs or layout_svgs:
        m_atoms = _extract_layer_atoms_from_svg(master_svgs[0], "master", canvas_w, canvas_h) if master_svgs else []
        l_atoms = _extract_layer_atoms_from_svg(layout_svgs[0], "layout", canvas_w, canvas_h) if layout_svgs else []
        return m_atoms, l_atoms
    clean_pptx = tdir / "clean_template.pptx"
    if clean_pptx.is_file():
        return _extract_layer_atoms_from_clean_pptx(clean_pptx, staging, canvas_w, canvas_h)
    return [], []


def _inject_structured_layer_atoms(
    svg_bytes: bytes,
    master_atoms: list[ET.Element],
    layout_atoms: list[ET.Element],
    width: int,
    height: int,
) -> bytes:
    if not master_atoms and not layout_atoms:
        return svg_bytes
    root = parse_xml_safe(svg_bytes)
    existing_layers = {
        (el.get("data-pptx-layer") or "").strip().lower()
        for el in root
        if el.get("data-pptx-layer")
    }
    to_inject: list[tuple[str, ET.Element]] = []
    if "master" not in existing_layers:
        to_inject.extend(("master", copy.deepcopy(a)) for a in master_atoms)
    if "layout" not in existing_layers:
        to_inject.extend(("layout", copy.deepcopy(a)) for a in layout_atoms)
    if not to_inject:
        return svg_bytes

    used_ids = {el.get("id") for el in root.iter() if el.get("id")}
    insert_idx = 0
    for idx, child in enumerate(list(root)):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag in {"defs", "metadata", "title", "desc", "style", "namedview"}:
            insert_idx = idx + 1
            continue
        if _is_full_canvas_rect_elem(child, width, height):
            insert_idx = idx + 1
            continue
        break

    counters = {"master": 0, "layout": 0}
    for layer, atom in to_inject:
        counters[layer] += 1
        cand = f"client_{layer}_{counters[layer]}"
        while cand in used_ids:
            counters[layer] += 1
            cand = f"client_{layer}_{counters[layer]}"
        atom.set("id", cand)
        used_ids.add(cand)
        root.insert(insert_idx, atom)
        insert_idx += 1

    ET.register_namespace("", _SVG_NS)
    serialized = ET.tostring(root, encoding="unicode")
    if not serialized.lstrip().startswith("<?xml"):
        serialized = '<?xml version="1.0" encoding="UTF-8"?>\n' + serialized
    return serialized.encode("utf-8")


def _ensure_structured_svg_attrs(
    svg_bytes: bytes,
    *,
    width: int,
    height: int,
    default_master_key: str,
    default_master_name: str,
    default_layout_key: str,
    default_layout_name: str,
) -> tuple[bytes, str, str, str, str]:
    """Ensure staged SVG root declares structured Master/Layout metadata and background id."""
    root = parse_xml_safe(svg_bytes)
    cur_m_key = (root.get("data-pptx-master") or "").strip()
    cur_m_name = (root.get("data-pptx-master-name") or "").strip()
    cur_l_key = (root.get("data-pptx-layout") or "").strip()
    cur_l_name = (root.get("data-pptx-layout-name") or "").strip()

    m_key = cur_m_key or default_master_key
    m_name = cur_m_name or default_master_name
    l_key = cur_l_key or default_layout_key
    l_name = cur_l_name or default_layout_name

    changed = not (cur_m_key and cur_m_name and cur_l_key and cur_l_name)
    if not cur_m_key:
        root.set("data-pptx-master", m_key)
    if not cur_m_name:
        root.set("data-pptx-master-name", m_name)
    if not cur_l_key:
        root.set("data-pptx-layout", l_key)
    if not cur_l_name:
        root.set("data-pptx-layout-name", l_name)

    used_ids = {el.get("id") for el in root.iter() if el.get("id")}
    bg_counter = 0
    for child in list(root):
        if _is_full_canvas_rect_elem(child, width, height) and not (child.get("id") or "").strip():
            cand = "bg_canvas" if bg_counter == 0 else f"bg_canvas_{bg_counter}"
            while cand in used_ids:
                bg_counter += 1
                cand = f"bg_canvas_{bg_counter}"
            child.set("id", cand)
            used_ids.add(cand)
            changed = True

    if not changed:
        return svg_bytes, m_key, m_name, l_key, l_name

    ET.register_namespace("", _SVG_NS)
    serialized = ET.tostring(root, encoding="unicode")
    if not serialized.lstrip().startswith("<?xml"):
        serialized = '<?xml version="1.0" encoding="UTF-8"?>\n' + serialized
    return serialized.encode("utf-8"), m_key, m_name, l_key, l_name


def _project_structured_design_spec(
    tdir: Path,
    contract: dict[str, Any],
    primary_language: str,
    outline_ix: str = "",
) -> str:
    base_spec = (tdir / "design_spec.md").read_text(encoding="utf-8").rstrip()
    colors = contract["color_slots"]
    bp = contract.get("brand_projection") or {}
    color_source = ((bp.get("template_shell") or {}).get("color_source")) or contract["theme_id"]
    projected = (
        f"{base_spec}\n\n"
        "## Brand Projection (Compiled)\n"
        f"- **primary_language**: `{primary_language}`\n"
        f"- **theme_id**: `{contract['theme_id']}` (`{color_source}`)\n"
        f"- **projected_colors**: bg `{colors['bg']}`, surface `{colors['surface']}`, "
        f"text `{colors['text_primary']}`, muted `{colors['text_muted']}`, accent `{colors['accent']}`\n"
    )
    if "## IX. Content Outline" not in projected and outline_ix:
        projected += "\n" + outline_ix
    return projected


def _project_structured_spec_lock(
    contract: dict[str, Any],
    primary_language: str,
    page_bindings: list[tuple[int, str, str, str, str]],
    deck_title: str = "Executive Presentation",
) -> str:
    common = _spec_lock_common_sections(contract, primary_language, deck_title=deck_title)
    masters_ordered: list[tuple[str, str]] = []
    seen_masters: set[str] = set()
    layouts_ordered: list[tuple[str, str, str, int]] = []
    seen_layouts: set[str] = set()
    page_lines: list[str] = []

    for slide_idx, m_key, m_name, l_key, l_name in page_bindings:
        if m_key not in seen_masters:
            seen_masters.add(m_key)
            masters_ordered.append((m_key, m_name))
        if l_key not in seen_layouts:
            seen_layouts.add(l_key)
            layouts_ordered.append((l_key, m_key, l_name, slide_idx))
        page_lines.append(f"- P{slide_idx:02d}: {l_key}")

    master_lines = "\n".join(f"- {mk}: {mn}" for mk, mn in masters_ordered)
    layout_lines = "\n".join(f"- {lk}: {mk} | {ln} | P{sidx:02d}" for lk, mk, ln, sidx in layouts_ordered)
    page_layout_lines = "\n".join(page_lines)
    return f"""<!-- ppt-master-schema: spec-lock/v1 -->
# Spec Lock ({contract['template_alias']} / {contract['theme_id']})

{common}

## pptx_structure
- mode: structured

## pptx_masters
{master_lines}

## pptx_layouts
{layout_lines}

## page_pptx_layouts
{page_layout_lines}
"""


def detect_expected_native_objects(slide_pairs: list[tuple[str, Path]]) -> dict[str, list[str]]:
    """Parse SVGs via defusedxml to collect expected native charts/tables per slide_id."""
    expected: dict[str, list[str]] = {}
    for sid, sf in slide_pairs:
        root = parse_xml_safe(sf.read_text(encoding="utf-8"))
        kinds: list[str] = []
        for elem in root.iter():
            val = (elem.attrib.get("data-pptx-replace-with") or "").strip().lower()
            if val in {"chart", "table"}:
                kinds.append(val)
        if kinds:
            expected[sid] = kinds
    return expected


def verify_compiled_native_objects(
    pptx_path: Path,
    expected: dict[str, list[str]],
    ordered_slide_ids: list[str] | None = None,
) -> dict[str, int]:
    """Verify compiled PPTX contains per-slide referenced OOXML chart/table parts when expected."""
    if not expected:
        return {"charts": 0, "tables": 0}
    total_charts = 0
    total_tables = 0
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        slide_id_to_idx: dict[str, int] = {}
        if ordered_slide_ids:
            slide_id_to_idx = {sid: i for i, sid in enumerate(ordered_slide_ids, start=1)}

        def _slide_chart_count(s_idx: int) -> int:
            sname = f"ppt/slides/slide{s_idx}.xml"
            rels_name = f"ppt/slides/_rels/slide{s_idx}.xml.rels"
            if sname not in names or rels_name not in names:
                return 0
            r_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
            cx_ns = "http://schemas.microsoft.com/office/drawing/2014/chartex"
            rel_chart = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
            rel_chart_ex = "http://schemas.microsoft.com/office/2014/relationships/chartEx"

            sroot = parse_xml_safe(zf.read(sname))
            chart_rids_std: set[str] = set()
            chart_rids_ex: set[str] = set()
            for elem in sroot.iter():
                if elem.tag == f"{{{c_ns}}}chart" and r_id_attr in elem.attrib:
                    chart_rids_std.add(elem.attrib[r_id_attr])
                elif elem.tag == f"{{{cx_ns}}}chart" and r_id_attr in elem.attrib:
                    chart_rids_ex.add(elem.attrib[r_id_attr])
            if not chart_rids_std and not chart_rids_ex:
                return 0

            rroot = parse_xml_safe(zf.read(rels_name))
            cnt = 0
            for elem in rroot.iter():
                if elem.tag.split("}")[-1].lower() != "relationship":
                    continue
                rid = str(elem.attrib.get("Id", ""))
                rtype = str(elem.attrib.get("Type", "")).strip()
                target = str(elem.attrib.get("Target", "")).strip()
                expected_root_tag: str | None = None
                if rid in chart_rids_std and rtype == rel_chart:
                    expected_root_tag = f"{{{c_ns}}}chartSpace"
                elif rid in chart_rids_ex and rtype == rel_chart_ex:
                    expected_root_tag = f"{{{cx_ns}}}chartSpace"
                if expected_root_tag is None:
                    continue
                resolved = (
                    target.lstrip("/")
                    if target.startswith("/")
                    else posixpath.normpath(posixpath.join("ppt/slides", target))
                )
                if resolved in names and resolved.startswith("ppt/charts/") and resolved.endswith(".xml"):
                    croot = parse_xml_safe(zf.read(resolved))
                    if croot.tag == expected_root_tag:
                        cnt += 1
            return cnt

        def _slide_table_count(s_idx: int) -> int:
            sname = f"ppt/slides/slide{s_idx}.xml"
            if sname not in names:
                return 0
            sroot = parse_xml_safe(zf.read(sname))
            dml_tbl = "{http://schemas.openxmlformats.org/drawingml/2006/main}tbl"
            return sum(1 for elem in sroot.iter() if elem.tag == dml_tbl)

        for sid, kinds in expected.items():
            need_charts = sum(1 for k in kinds if k == "chart")
            need_tables = sum(1 for k in kinds if k == "table")
            if sid in slide_id_to_idx:
                s_idx = slide_id_to_idx[sid]
                got_c = _slide_chart_count(s_idx)
                got_t = _slide_table_count(s_idx)
            else:
                # Fallback when caller omits ordered_slide_ids: check total referenced charts/tables across slides
                slide_indices = sorted(
                    int(n.removeprefix("ppt/slides/slide").removesuffix(".xml"))
                    for n in names
                    if n.startswith("ppt/slides/slide") and n.endswith(".xml")
                    and n.removeprefix("ppt/slides/slide").removesuffix(".xml").isdigit()
                )
                got_c = sum(_slide_chart_count(i) for i in slide_indices)
                got_t = sum(_slide_table_count(i) for i in slide_indices)
            total_charts += got_c
            total_tables += got_t
            if need_charts > 0 and got_c < need_charts:
                raise EngineError(
                    "NATIVE_OBJECT_DEGRADED",
                    f"Slide '{sid}' expected {need_charts} referenced native chart(s), got {got_c}.",
                    {"slide_id": sid, "expected": expected, "actual_charts": got_c},
                )
            if need_tables > 0 and got_t < need_tables:
                raise EngineError(
                    "NATIVE_OBJECT_DEGRADED",
                    f"Slide '{sid}' expected {need_tables} native table(s), got {got_t}.",
                    {"slide_id": sid, "expected": expected, "actual_tables": got_t},
                )
    return {"charts": total_charts, "tables": total_tables}


_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_SHELL_SKIP_RELTYPES = frozenset({
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
})


def _assemble_onto_clean_shell(
    compiled_pptx: Path,
    clean_template_pptx: Path,
    out_pptx: Path,
) -> None:
    """Assemble compiled slides onto clean_template.pptx shell preserving masters, layouts, and logos."""
    if not clean_template_pptx.is_file():
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Missing clean_template.pptx shell at {clean_template_pptx}.",
        )
    try:
        shell_prs = Presentation(str(clean_template_pptx))
        comp_prs = Presentation(str(compiled_pptx))
    except Exception as exc:
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Failed to open clean_template.pptx or compiled PPTX: {exc}",
        ) from exc

    if not shell_prs.slide_layouts:
        raise EngineError("SHELL_BINDING_FAILED", "clean_template.pptx has no slide layouts.")
    target_layout = shell_prs.slide_layouts[6] if len(shell_prs.slide_layouts) > 6 else shell_prs.slide_layouts[0]

    for src_slide in comp_prs.slides:
        dst_slide = shell_prs.slides.add_slide(target_layout)
        dst_sp_tree = dst_slide._element.cSld.spTree
        for child in list(dst_sp_tree):
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag not in ("nvGrpSpPr", "grpSpPr"):
                dst_sp_tree.remove(child)

        rid_map: dict[str, str] = {}
        for rel in src_slide.part.rels.values():
            if rel.reltype in _SHELL_SKIP_RELTYPES:
                continue
            if rel.is_external:
                new_rid = dst_slide.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
            else:
                new_rid = dst_slide.part.relate_to(rel.target_part, rel.reltype)
            rid_map[rel.rId] = new_rid

        src_sp_tree = src_slide._element.cSld.spTree
        for child in list(src_sp_tree):
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag in ("nvGrpSpPr", "grpSpPr"):
                continue
            cloned = copy.deepcopy(child)
            for elem in cloned.iter():
                for attr in (f"{{{_REL_NS}}}id", f"{{{_REL_NS}}}embed", f"{{{_REL_NS}}}link"):
                    val = elem.attrib.get(attr)
                    if val and val in rid_map:
                        elem.set(attr, rid_map[val])
            dst_sp_tree.append(cloned)

    shell_prs.save(str(out_pptx))


def verify_shell_binding(
    output_pptx: Path,
    clean_template_pptx: Path,
    *,
    expected_native: dict[str, list[str]] | None = None,
    ordered_slide_ids: list[str] | None = None,
) -> dict[str, Any]:
    """Verify compiled output PPTX inherits clean_template.pptx masters, layouts, logos, and editable objects."""
    try:
        out_prs = Presentation(str(output_pptx))
        clean_prs = Presentation(str(clean_template_pptx))
    except Exception as exc:
        raise EngineError("SHELL_BINDING_FAILED", f"Cannot open PPTX for shell verification: {exc}") from exc

    if len(out_prs.slides) == 0:
        raise EngineError("SHELL_BINDING_FAILED", "Compiled PPTX has 0 slides.")

    if len(out_prs.slide_masters) < len(clean_prs.slide_masters):
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Output slide_masters count ({len(out_prs.slide_masters)}) < clean shell ({len(clean_prs.slide_masters)}).",
        )
    if len(out_prs.slide_layouts) < len(clean_prs.slide_layouts):
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Output slide_layouts count ({len(out_prs.slide_layouts)}) < clean shell ({len(clean_prs.slide_layouts)}).",
        )

    clean_master_names = {str(m.name).strip() for m in clean_prs.slide_masters if getattr(m, "name", None)}
    out_master_names = {str(m.name).strip() for m in out_prs.slide_masters if getattr(m, "name", None)}
    missing_masters = sorted(clean_master_names - out_master_names)
    if missing_masters:
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Output PPTX missing clean shell master(s): {missing_masters}.",
            {"missing_masters": missing_masters},
        )

    clean_layout_names = {str(l.name).strip() for l in clean_prs.slide_layouts if getattr(l, "name", None)}
    out_layout_names = {str(l.name).strip() for l in out_prs.slide_layouts if getattr(l, "name", None)}
    missing_layouts = sorted(clean_layout_names - out_layout_names)
    if missing_layouts:
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Output PPTX missing clean shell layout(s): {missing_layouts}.",
            {"missing_layouts": missing_layouts},
        )

    def _count_master_pics(prs_obj: Any) -> int:
        cnt = 0
        for m in prs_obj.slide_masters:
            for sh in m.shapes:
                if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE or "logo" in str(getattr(sh, "name", "")).lower():
                    cnt += 1
        for l in prs_obj.slide_layouts:
            for sh in l.shapes:
                if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE or "logo" in str(getattr(sh, "name", "")).lower():
                    cnt += 1
        return cnt

    clean_logo_cnt = _count_master_pics(clean_prs)
    out_logo_cnt = _count_master_pics(out_prs)
    if out_logo_cnt < clean_logo_cnt:
        raise EngineError(
            "SHELL_BINDING_FAILED",
            f"Output PPTX lost master/layout logo/picture objects ({out_logo_cnt} < {clean_logo_cnt}).",
        )

    editable_shapes = sum(len(s.shapes) for s in out_prs.slides)
    if editable_shapes <= 0:
        raise EngineError("SHELL_BINDING_FAILED", "Output PPTX contains no editable slide shapes.")

    if expected_native:
        verify_compiled_native_objects(output_pptx, expected_native, ordered_slide_ids=ordered_slide_ids)

    return {
        "master_count": len(out_prs.slide_masters),
        "layout_count": len(out_prs.slide_layouts),
        "logo_count": out_logo_cnt,
        "editable_shape_count": editable_shapes,
    }


def build_pptx(
    workspace_root: str | Path,
    run_id: str,
    output_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Stage confirmed pages, run svg_quality_checker final gate, and compile via svg_to_pptx.py."""
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        contract = verify_contract_integrity(rdir)
        v6_tdir = verify_v6_run_bundle(rdir, contract)
        plan_doc = require_confirmed_plan(rdir, state, check_circuit_breaker=True)
        verify_vendor_integrity()

        if v6_tdir is not None:
            tm_data = json.loads((v6_tdir / "track_manifest.json").read_text(encoding="utf-8"))
            for sl in plan_doc.get("slides", []):
                assert_editable_variant(
                    tm_data,
                    str(sl.get("expression_id", "")),
                    str(sl.get("variant_id", "")),
                )

        active_slides = resolve_active_slides(rdir, state, plan_doc)
        if not active_slides:
            raise EngineError("INVALID_PLAN", "No slides in storyline_plan.json.")

        ws_root = Path(workspace_root).resolve()
        if output_pptx is not None:
            dest_pptx = resolve_writable_workspace_path(output_pptx, ws_root)
        else:
            dest_pptx = rdir / "exports" / f"{run_id}.pptx"

        staging = rdir / f".build_staging.{os.getpid()}.{uuid.uuid4().hex[:8]}"
        svg_out = staging / "svg_output"

        try:
            is_rt = state.get("authoritative_mode") == "pptx_roundtrip"
            pptx_structure_mode, fallback_reason, tdir = _resolve_structure_mode(contract)
            canvas_w = int(contract["canvas"]["width_px"])
            canvas_h = int(contract["canvas"]["height_px"])
            masters = _parse_template_masters(tdir, contract["template_alias"]) if pptx_structure_mode == "structured" else []
            default_master_key, default_master_name = masters[0] if masters else ("master-0", "Default Master")
            client_master_atoms: list[ET.Element] = []
            client_layout_atoms: list[ET.Element] = []
            if not is_rt and pptx_structure_mode == "structured":
                client_master_atoms, client_layout_atoms = _collect_client_layer_atoms(
                    tdir, staging, canvas_w, canvas_h
                )

            svg_out.mkdir(parents=True, exist_ok=True)
            staged_svgs: list[Path] = []
            ordered_manifest: list[dict[str, str]] = []
            page_bindings: list[tuple[int, str, str, str, str]] = []
            for idx, (sid, src_svg) in enumerate(active_slides, start=1):
                if not src_svg.exists():
                    raise EngineError("SLIDE_MISSING", f"Compiled SVG missing for slide '{sid}'.")
                svg_bytes = src_svg.read_bytes()
                if not is_rt and b"data-pptx-replace-with" in svg_bytes:
                    stamp_proc = run_ppt_master_script(
                        "stamp_native_fallbacks.py",
                        [str(src_svg), "--write"],
                        cwd=rdir,
                        check_attribution=False,
                    )
                    if stamp_proc.returncode != 0:
                        raise EngineError(
                            "PRE_GATE_FAILED",
                            f"stamp_native_fallbacks.py failed for slide '{sid}'.",
                            {
                                "slide_id": sid,
                                "stdout": stamp_proc.stdout.strip()[-300:],
                                "stderr": stamp_proc.stderr.strip()[-300:],
                            },
                        )
                    svg_bytes = src_svg.read_bytes()
                if not is_rt and pptx_structure_mode == "structured":
                    svg_bytes = _inject_structured_layer_atoms(
                        svg_bytes,
                        client_master_atoms,
                        client_layout_atoms,
                        canvas_w,
                        canvas_h,
                    )
                    svg_bytes, m_key, m_name, l_key, l_name = _ensure_structured_svg_attrs(
                        svg_bytes,
                        width=canvas_w,
                        height=canvas_h,
                        default_master_key=default_master_key,
                        default_master_name=default_master_name,
                        default_layout_key=f"layout-p{idx:02d}",
                        default_layout_name=f"Slide {idx} Layout",
                    )
                    page_bindings.append((idx, m_key, m_name, l_key, l_name))
                dst_svg = svg_out / f"{idx:02d}_{sid}.svg"
                dst_svg.write_bytes(svg_bytes)
                staged_svgs.append(dst_svg)
                ordered_manifest.append({"slide_id": sid, "svg_sha256": file_sha256(src_svg)})

            lang = str(plan_doc.get("primary_language", "zh-CN"))
            deck_title = str(plan_doc.get("title") or contract["template_alias"]).strip() or "Executive Presentation"
            outline_ix = _build_content_outline_ix(plan_doc, staged_svgs) if not is_rt else ""
            if not is_rt and pptx_structure_mode == "structured":
                for asset_dir in ("images", "icons"):
                    src_asset = tdir / asset_dir
                    if src_asset.is_dir():
                        shutil.copytree(src_asset, staging / asset_dir, dirs_exist_ok=True)
                atomic_write_text(
                    staging / "design_spec.md",
                    _project_structured_design_spec(tdir, contract, lang, outline_ix=outline_ix),
                )
                atomic_write_text(
                    staging / "spec_lock.md",
                    _project_structured_spec_lock(contract, lang, page_bindings, deck_title=deck_title),
                )
            else:
                atomic_write_text(
                    staging / "spec_lock.md",
                    _build_flat_spec_lock(contract, primary_language=lang, deck_title=deck_title),
                )

            # Enforce semantic context freshness before compiling (STALE_SLIDE_CONTEXT)
            if not is_rt:
                from .deck_context import find_stale_slides

                fb_doc: dict[str, Any] | None = None
                fb_path = rdir / "fact_base.json"
                if fb_path.is_file():
                    try:
                        loaded_fb = json.loads(fb_path.read_text(encoding="utf-8"))
                        if isinstance(loaded_fb, dict):
                            fb_doc = loaded_fb
                    except Exception:
                        fb_doc = None
                stale_slides = find_stale_slides(rdir, contract, fb_doc, plan_doc, active_slides)
                if stale_slides:
                    raise EngineError(
                        "STALE_SLIDE_CONTEXT",
                        f"{len(stale_slides)} compiled slide(s) are stale after brief/fact/plan changes: "
                        f"{[s['slide_id'] for s in stale_slides]}; re-compile affected slides before build-pptx.",
                        {
                            "stale_slide_ids": [s["slide_id"] for s in stale_slides],
                            "stale_slides": stale_slides,
                        },
                    )

            # Enforce deterministic pre-compile hard gate before compiling PPTX
            req_6z = bool(contract.get("legacy_6zone", False)) and not is_rt
            pre_res = lint_pre_svgs(staged_svgs, contract, run_vendor_checker=False, require_6zones=req_6z)
            if not pre_res["ok"]:
                raise EngineError(
                    "PRE_GATE_FAILED",
                    "Deterministic pre-compile qa_lint blocked PPTX build.",
                    pre_res,
                )

            expected_native = detect_expected_native_objects(active_slides)
            has_native = bool(expected_native)
            tmp_pptx = staging / f"{run_id}.pptx"

            if is_rt:
                rt_dir = Path(str(state.get("active_roundtrip_dir", "")))
                if not rt_dir.is_dir():
                    raise EngineError("BUILD_FAILED", "Active roundtrip directory missing for pptx_roundtrip rebuild.")
                qc_rt = run_ppt_master_script(
                    "svg_quality_checker.py",
                    [str(rt_dir), "--roundtrip", "--json"],
                    cwd=rdir,
                    check_attribution=False,
                )
                if qc_rt.returncode != 0:
                    raise EngineError(
                        "PRE_GATE_FAILED",
                        "ppt-master svg_quality_checker --roundtrip failed.",
                        {"stdout": qc_rt.stdout.strip()[-500:], "stderr": qc_rt.stderr.strip()[-300:]},
                    )
                comp_proc = run_ppt_master_script(
                    "svg_to_pptx.py",
                    [str(rt_dir), "-o", str(tmp_pptx), "--roundtrip"],
                    cwd=rdir,
                    check_attribution=False,
                )
            else:
                # Produce validation/svg_quality_report.json required by ppt-master release_quality_gate
                qc_proc = run_ppt_master_script(
                    "svg_quality_checker.py",
                    [str(svg_out), "--canonical-authoring", "--stage", "final", "--json"],
                    cwd=staging,
                    check_attribution=False,
                )
                if qc_proc.returncode != 0:
                    raise EngineError(
                        "PRE_GATE_FAILED",
                        "ppt-master svg_quality_checker --stage final failed.",
                        {"stdout": qc_proc.stdout.strip()[-500:], "stderr": qc_proc.stderr.strip()[-300:]},
                    )

                cli_args = [str(staging), "-o", str(tmp_pptx), "--no-notes"]
                if has_native:
                    cli_args.append("--native-charts-and-tables")

                comp_proc = run_ppt_master_script(
                    "svg_to_pptx.py",
                    cli_args,
                    cwd=staging,
                    check_attribution=False,
                )
            if comp_proc.returncode != 0 or not tmp_pptx.exists():
                raise EngineError(
                    "COMPILE_FAILED",
                    "ppt-master svg_to_pptx.py failed.",
                    {"stdout": comp_proc.stdout.strip()[-500:], "stderr": comp_proc.stderr.strip()[-500:]},
                )

            native_counts = verify_compiled_native_objects(
                tmp_pptx,
                expected_native,
                ordered_slide_ids=[sid for sid, _ in active_slides],
            )

            shell_binding_info: dict[str, Any] | None = None
            if v6_tdir is not None and not is_rt:
                clean_tpl = v6_tdir / "clean_template.pptx"
                assembled_pptx = staging / f"{run_id}.shell.pptx"
                _assemble_onto_clean_shell(tmp_pptx, clean_tpl, assembled_pptx)
                shell_binding_info = verify_shell_binding(
                    assembled_pptx,
                    clean_tpl,
                    expected_native=expected_native,
                    ordered_slide_ids=[sid for sid, _ in active_slides],
                )
                tmp_pptx = assembled_pptx

            roundtrip_receipt = None
            if is_rt:
                roundtrip_receipt = parse_roundtrip_receipt(
                    rt_dir,
                    tmp_pptx.stem,
                    expected_slide_count=len(active_slides),
                )

            atomic_write_bytes(dest_pptx, tmp_pptx.read_bytes())
            export_sha = file_sha256(dest_pptx)
            manifest = {
                "schema_version": "1.0",
                "run_id": run_id,
                "revision": int(state.get("revision", 1)),
                "authoritative_mode": state.get("authoritative_mode", "svg_authored"),
                "pptx_structure_mode": pptx_structure_mode,
                "fallback_reason": fallback_reason,
                **({"active_roundtrip_dir": state["active_roundtrip_dir"]} if is_rt and state.get("active_roundtrip_dir") else {}),
                **({"roundtrip_receipt": roundtrip_receipt} if roundtrip_receipt is not None else {}),
                "contract_sha256": state["contract_sha256"],
                "confirmed_plan_sha256": canonical_plan_sha256(plan_doc),
                "ordered_slides": ordered_manifest,
                "export_path": str(dest_pptx),
                "export_sha256": export_sha,
                "expected_native_objects": expected_native,
                "actual_native_counts": native_counts,
                "shell_bound": bool(v6_tdir is not None and not is_rt),
                **({"shell_binding": shell_binding_info} if shell_binding_info is not None else {}),
                "stale": False,
            }
            invalidate_downstream_artifacts(rdir, state, from_stage="build")
            atomic_write_json(rdir / "build_manifest.json", manifest)
            state["stage"] = "built"
            state["export_pptx"] = str(dest_pptx)
            state["qa_passed"] = False
            state["last_build_manifest_sha256"] = canonical_sha256(manifest)
            save_run_state(rdir, state)
            return {
                "ok": True,
                "run_id": run_id,
                "output_pptx": str(dest_pptx),
                "export_sha256": export_sha,
                "slide_count": len(staged_svgs),
                "native_charts_and_tables": has_native,
                "native_counts": native_counts,
                "shell_bound": bool(v6_tdir is not None and not is_rt),
                **({"shell_binding": shell_binding_info} if shell_binding_info is not None else {}),
                "pptx_structure_mode": pptx_structure_mode,
                "fallback_reason": fallback_reason,
                **({"roundtrip_receipt": roundtrip_receipt} if roundtrip_receipt is not None else {}),
            }
        finally:
            if staging.exists():
                shutil.rmtree(staging, ignore_errors=True)


def parse_roundtrip_receipt(
    project_dir: Path,
    output_stem: str,
    expected_slide_count: int,
    target_slide_numbers: set[int] | None = None,
    require_zero_rebuild: bool = False,
) -> dict[str, Any]:
    """Parse and validate ppt-master postflight JSON 4-bucket roundtrip receipt."""
    report_path = project_dir / "validation" / f"{output_stem}.report.json"
    if not report_path.is_file():
        raise EngineError(
            "ROUNDTRIP_RECEIPT_MISSING",
            f"Missing ppt-master postflight receipt: {report_path}",
        )
    try:
        report = json.loads(report_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise EngineError("ROUNDTRIP_RECEIPT_INVALID", f"Invalid JSON in {report_path}: {exc}") from exc

    art = (report.get("source") or {}).get("authoring_roundtrip")
    if not isinstance(art, dict):
        raise EngineError("ROUNDTRIP_RECEIPT_INVALID", "Postflight receipt missing source.authoring_roundtrip.")
    summary = art.get("export_summary")
    if not isinstance(summary, dict):
        raise EngineError("ROUNDTRIP_RECEIPT_INVALID", "Postflight receipt missing export_summary.")

    buckets = ("passthrough", "cloned_passthrough", "patched", "rebuilt")
    counts: dict[str, int] = {}
    for b in buckets:
        val = summary.get(b, 0)
        if not isinstance(val, int) or isinstance(val, bool) or val < 0:
            raise EngineError("ROUNDTRIP_RECEIPT_INVALID", f"Invalid bucket count {b}={val!r}.")
        counts[b] = val
    bucket_sum = sum(counts.values())
    output_pages = summary.get("output_pages", bucket_sum)
    if bucket_sum != expected_slide_count or output_pages != expected_slide_count:
        raise EngineError(
            "ROUNDTRIP_RECEIPT_INVALID",
            f"Roundtrip bucket sum ({bucket_sum}) / output_pages ({output_pages}) != expected slides ({expected_slide_count}).",
            {"export_summary": summary, "expected_slide_count": expected_slide_count},
        )
    if require_zero_rebuild and counts["rebuilt"] != 0:
        raise EngineError(
            "ROUNDTRIP_UNEXPECTED_REBUILD",
            f"Delivery-only roundtrip expected rebuilt=0, got {counts['rebuilt']}.",
            {"export_summary": summary},
        )

    passthrough_info = art.get("source_slide_passthrough") or {}
    slide_entries = passthrough_info.get("slides") if isinstance(passthrough_info, dict) else None
    passthrough_slides: list[int] = []
    rebuilt_slides: list[int] = []
    if isinstance(slide_entries, list) and slide_entries:
        for entry in slide_entries:
            if isinstance(entry, dict):
                snum = entry.get("slide_number") or entry.get("output_slide_number") or entry.get("source_slide_number")
                outcome = str(entry.get("outcome") or entry.get("bucket") or entry.get("status") or "").strip().lower()
                if snum is None:
                    continue
                snum_int = int(snum)
                if outcome in {"passthrough", "cloned_passthrough", "patched"} or entry.get("passthrough") is True:
                    passthrough_slides.append(snum_int)
                elif outcome == "rebuilt" or entry.get("rebuilt") is True:
                    rebuilt_slides.append(snum_int)
            elif isinstance(entry, int):
                passthrough_slides.append(entry)

    if target_slide_numbers is not None:
        unexpected = [s for s in rebuilt_slides if s not in target_slide_numbers]
        if unexpected:
            raise EngineError(
                "ROUNDTRIP_UNEXPECTED_REBUILD",
                f"Untargeted slides unexpectedly rebuilt in roundtrip: {unexpected}",
                {"unexpected_rebuilt": unexpected, "target_slides": sorted(target_slide_numbers)},
            )
        expected_untargeted = set(range(1, expected_slide_count + 1)) - target_slide_numbers
        if expected_untargeted:
            if isinstance(slide_entries, list):
                missing_passthrough = sorted(expected_untargeted - set(passthrough_slides))
                if missing_passthrough:
                    raise EngineError(
                        "ROUNDTRIP_UNEXPECTED_REBUILD",
                        f"Untargeted slides missing from roundtrip passthrough list: {missing_passthrough}",
                        {
                            "missing_passthrough": missing_passthrough,
                            "passthrough_slides": sorted(set(passthrough_slides)),
                            "target_slides": sorted(target_slide_numbers),
                        },
                    )
            elif (counts["passthrough"] + counts["cloned_passthrough"]) < len(expected_untargeted):
                raise EngineError(
                    "ROUNDTRIP_UNEXPECTED_REBUILD",
                    "Roundtrip passthrough count is smaller than untargeted slide count.",
                    {"export_summary": summary, "target_slides": sorted(target_slide_numbers)},
                )
        if not rebuilt_slides and counts["rebuilt"] > len(target_slide_numbers):
            raise EngineError(
                "ROUNDTRIP_UNEXPECTED_REBUILD",
                f"Roundtrip rebuilt count ({counts['rebuilt']}) exceeds targeted slides ({len(target_slide_numbers)}).",
                {"export_summary": summary, "target_slides": sorted(target_slide_numbers)},
            )

    return {
        "report_path": str(report_path),
        "export_summary": {**counts, "output_pages": output_pages},
        "passthrough_slides": sorted(set(passthrough_slides)),
        "rebuilt_slides": sorted(set(rebuilt_slides)),
    }
