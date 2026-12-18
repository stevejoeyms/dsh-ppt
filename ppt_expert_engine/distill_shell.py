"""V6 S4 zero-slide clean template shell builder for Path A / B / C."""

from __future__ import annotations

import io
import posixpath
import zipfile
from pathlib import Path
from typing import Any, Sequence
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu

from .distill_sanitize import (
    _is_embedding_part,
    _is_notes_part,
    _local,
    _owner_part_for_rels,
    _rels_path_for,
    _replace_text_in_container,
    _resolve_rel_target,
    _sanitize_alt_text,
    _strip_cropped_pixels,
    sweep_assets,
)
from .errors import EngineError
from .security import atomic_write_bytes, parse_xml_safe, validate_pptx_archive

_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_SW_EMU = 12192000
_SH_EMU = 6858000


def _sanitize_master_layout_root(root: ET.Element, *, clean_layouts: bool) -> None:
    """Sanitize alt text and non-placeholder business text (or all layout text when clean_layouts=True)."""
    _sanitize_alt_text(root)
    if clean_layouts:
        for elem in root.iter():
            if _local(elem.tag) == "t" and elem.text and elem.text.strip():
                if not elem.text.strip().startswith("[占位标签:"):
                    elem.text = "[占位标签:layout]"
        return

    for elem in root.iter():
        ltag = _local(elem.tag)
        if ltag == "sp":
            has_ph = any(_local(sub.tag) == "ph" for sub in elem.iter())
            if not has_ph:
                has_unredacted = any(
                    _local(sub.tag) == "t"
                    and sub.text
                    and sub.text.strip()
                    and not sub.text.strip().startswith("[占位标签:")
                    for sub in elem.iter()
                )
                if has_unredacted:
                    _replace_text_in_container(elem, "free_text")
        elif ltag == "tbl":
            for cell in elem.iter():
                if _local(cell.tag) == "tc":
                    has_unredacted = any(
                        _local(sub.tag) == "t"
                        and sub.text
                        and sub.text.strip()
                        and not sub.text.strip().startswith("[占位标签:")
                        for sub in cell.iter()
                    )
                    if has_unredacted:
                        _replace_text_in_container(cell, "table")


def _strip_all_slides_from_pptx(src_pptx: Path, out_pptx: Path, *, clean_layouts: bool) -> None:
    """Remove all slides, notes, embeddings, charts, and orphan rels while preserving masters/layouts."""
    with zipfile.ZipFile(src_pptx, "r") as zf:
        parts: dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}

    for name in list(parts.keys()):
        lower = name.lower()
        if (
            lower.startswith("ppt/slides/")
            or lower.startswith("ppt/charts/")
            or _is_embedding_part(name)
            or _is_notes_part(name)
        ):
            parts.pop(name, None)
            parts.pop(_rels_path_for(name), None)

    layout_and_master_parts: list[str] = []
    for name in sorted(parts.keys()):
        lower = name.lower()
        if (lower.startswith("ppt/slidelayouts/") or lower.startswith("ppt/slidemasters/")) and lower.endswith(".xml"):
            root = parse_xml_safe(parts[name])
            _sanitize_master_layout_root(root, clean_layouts=clean_layouts)
            parts[name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            layout_and_master_parts.append(name)

    _strip_cropped_pixels(parts, layout_and_master_parts)

    pres_part = "ppt/presentation.xml"
    if pres_part in parts:
        pres_root = parse_xml_safe(parts[pres_part])
        for elem in pres_root.iter():
            if _local(elem.tag) == "sldIdLst":
                for child in list(elem):
                    elem.remove(child)
        parts[pres_part] = ET.tostring(pres_root, encoding="utf-8", xml_declaration=True)

    # Prune all orphan .rels and dangling relationships
    for name in list(parts.keys()):
        if not name.endswith(".rels"):
            continue
        owner = _owner_part_for_rels(name)
        if owner and owner not in parts:
            parts.pop(name, None)
            continue
        rels_root = parse_xml_safe(parts[name])
        for rel in list(rels_root):
            if _local(rel.tag) != "Relationship":
                continue
            tmode = str(rel.attrib.get("TargetMode", "")).strip().lower()
            if tmode == "external":
                rels_root.remove(rel)
                continue
            target = str(rel.attrib.get("Target", "")).strip()
            resolved = _resolve_rel_target(owner, target) if owner else posixpath.normpath(target.lstrip("/"))
            if resolved not in parts:
                rels_root.remove(rel)
        parts[name] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    # Prune ALL unreferenced ppt/media/* (retain ONLY media explicitly referenced by retained slideMaster*/slideLayout*/theme* .rels)
    referenced_media: set[str] = set()
    for name in list(parts.keys()):
        if not name.endswith(".rels"):
            continue
        owner = _owner_part_for_rels(name)
        owner_lower = owner.lower()
        if owner in parts and (
            owner_lower.startswith("ppt/slidemasters/")
            or owner_lower.startswith("ppt/slidelayouts/")
            or owner_lower.startswith("ppt/theme/")
        ):
            rels_root = parse_xml_safe(parts[name])
            for rel in rels_root:
                if _local(rel.tag) != "Relationship":
                    continue
                if str(rel.attrib.get("TargetMode", "")).strip().lower() == "external":
                    continue
                target = str(rel.attrib.get("Target", "")).strip()
                resolved = _resolve_rel_target(owner, target)
                if resolved.lower().startswith("ppt/media/"):
                    referenced_media.add(resolved)

    for name in list(parts.keys()):
        if name.lower().startswith("ppt/media/") and name not in referenced_media:
            parts.pop(name, None)

    if "[Content_Types].xml" in parts:
        ct_root = parse_xml_safe(parts["[Content_Types].xml"])
        new_ct = ET.Element(f"{{{_CT_NS}}}Types")
        for elem in ct_root:
            lname = _local(elem.tag)
            if lname == "Default":
                new_ct.append(ET.Element(f"{{{_CT_NS}}}Default", dict(elem.attrib)))
            elif lname == "Override":
                part_name = str(elem.attrib.get("PartName", "")).lstrip("/")
                if part_name in parts:
                    new_ct.append(ET.Element(f"{{{_CT_NS}}}Override", dict(elem.attrib)))
        parts["[Content_Types].xml"] = ET.tostring(new_ct, encoding="utf-8", xml_declaration=True)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as out_zf:
        for name in sorted(parts.keys()):
            out_zf.writestr(name, parts[name])
    atomic_write_bytes(out_pptx, buf.getvalue())


def _extract_common_chrome_elements(page_index: dict[str, Any]) -> list[dict[str, Any]]:
    """Find common logo/header/footer elements present on >=50% of visible pages or top/bottom bands."""
    visible_pages = [p for p in page_index.get("pages", []) if not p.get("hidden", False)]
    if not visible_pages:
        return []

    buckets: dict[tuple[str, int, int], dict[str, Any]] = {}
    for page in visible_pages:
        seen_in_page: set[tuple[str, int, int]] = set()
        for obj in page.get("objects", []):
            bbox = obj.get("bbox", [0.0, 0.0, 0.0, 0.0])
            if len(bbox) != 4 or bbox[2] <= 0 or bbox[3] <= 0:
                continue
            role = str(obj.get("role", "free_shape"))
            x, y, w, h = float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3])
            in_top_band = y < 140.0 and h <= 160.0
            in_bottom_band = (y + h) > 940.0 and h <= 160.0
            is_chrome_role = role in ("dt", "ftr", "sldnum", "image")
            if not (in_top_band or in_bottom_band or is_chrome_role):
                continue
            key = (role, round(x / 80.0), round(y / 80.0))
            if key in seen_in_page:
                continue
            seen_in_page.add(key)
            entry = buckets.setdefault(key, {"count": 0, "role": role, "bbox": [x, y, w, h]})
            entry["count"] += 1

    threshold = max(1, (len(visible_pages) + 1) // 2)  # >= 50%
    common: list[dict[str, Any]] = []
    for item in buckets.values():
        if item["count"] >= threshold:
            common.append(item)
    return common


def _build_path_c_shell(page_index: dict[str, Any], out_pptx: Path) -> int:
    """Reconstruct a clean 16:9 0-slide shell preserving common logo/header/footer chrome."""
    prs = Presentation()
    prs.slide_width = Emu(_SW_EMU)
    prs.slide_height = Emu(_SH_EMU)

    # Ensure 0 slides
    while len(prs.slides) > 0:
        r_id = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[0]

    common_chrome = _extract_common_chrome_elements(page_index)
    master = prs.slide_masters[0]
    sp_tree = master.shapes._spTree
    for idx, item in enumerate(common_chrome, start=100):
        x, y, w, h = item["bbox"]
        left = max(0, int(round((x / 1920.0) * _SW_EMU)))
        top = max(0, int(round((y / 1080.0) * _SH_EMU)))
        width = max(100000, int(round((w / 1920.0) * _SW_EMU)))
        height = max(100000, int(round((h / 1080.0) * _SH_EMU)))
        role = str(item["role"])
        sp_xml = (
            f'<p:sp {nsdecls("p", "a")}>'
            "<p:nvSpPr>"
            f'<p:cNvPr id="{idx}" name="chrome_{role}_{idx}"/>'
            "<p:cNvSpPr/>"
            "<p:nvPr/>"
            "</p:nvSpPr>"
            "<p:spPr>"
            f'<a:xfrm><a:off x="{left}" y="{top}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            "</p:spPr>"
            "<p:txBody><a:bodyPr/><a:lstStyle/>"
            f"<a:p><a:r><a:t>[占位标签:{role}]</a:t></a:r></a:p>"
            "</p:txBody>"
            "</p:sp>"
        )
        sp_tree.append(parse_xml(sp_xml))

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    with zipfile.ZipFile(buf, "r") as zf:
        c_parts: dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}
    for name in sorted(c_parts.keys()):
        lower = name.lower()
        if (lower.startswith("ppt/slidelayouts/") or lower.startswith("ppt/slidemasters/")) and lower.endswith(".xml"):
            root = parse_xml_safe(c_parts[name])
            _sanitize_master_layout_root(root, clean_layouts=False)
            c_parts[name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as out_zf:
        for name in sorted(c_parts.keys()):
            out_zf.writestr(name, c_parts[name])
    atomic_write_bytes(out_pptx, out_buf.getvalue())
    return len(common_chrome)


def build_shell(
    path_type: str,
    src_pptx: Path | str,
    page_index: dict[str, Any],
    out_pptx: Path | str,
    *,
    forbidden_tokens: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Build a 0-slide clean_template.pptx shell for Path A, B, or C and verify 0 slides + 0 residue."""
    if path_type not in ("A", "B", "C"):
        raise EngineError(
            "SHELL_RECONSTRUCTION_FAILED",
            f"Unsupported triage path_type for shell reconstruction: {path_type!r}",
        )

    src_path = Path(src_pptx)
    out_path = Path(out_pptx)
    validate_pptx_archive(src_path, error_code="SHELL_RECONSTRUCTION_FAILED")

    common_chrome_count = 0
    if path_type == "A":
        _strip_all_slides_from_pptx(src_path, out_path, clean_layouts=False)
    elif path_type == "B":
        _strip_all_slides_from_pptx(src_path, out_path, clean_layouts=True)
    else:
        common_chrome_count = _build_path_c_shell(page_index, out_path)

    # Reopen with python-pptx and assert len(prs.slides) == 0
    try:
        reopened = Presentation(str(out_path))
    except Exception as exc:
        raise EngineError(
            "SHELL_RECONSTRUCTION_FAILED",
            f"Failed to reopen reconstructed shell {out_path}: {exc}",
        ) from exc

    if len(reopened.slides) != 0:
        raise EngineError(
            "SHELL_RECONSTRUCTION_FAILED",
            f"Reconstructed clean_template.pptx must have 0 slides, got {len(reopened.slides)}.",
            {"slide_count": len(reopened.slides), "path_type": path_type},
        )

    validate_pptx_archive(out_path, error_code="SHELL_RECONSTRUCTION_FAILED")
    sweep_assets([out_path], forbidden_tokens=forbidden_tokens)

    return {
        "path_type": path_type,
        "clean_template_path": str(out_path),
        "slide_count": 0,
        "master_count": len(reopened.slide_masters),
        "layout_count": sum(len(m.slide_layouts) for m in reopened.slide_masters),
        "common_chrome_count": common_chrome_count,
    }
