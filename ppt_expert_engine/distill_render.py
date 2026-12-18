"""V6 S3-prep minimal-dependency OPC subset packager and batch-controlled isolated renderer."""

from __future__ import annotations

import os
import posixpath
import shutil
import tempfile
import uuid
import zipfile
from pathlib import Path
from typing import Any, Callable, Sequence
from xml.etree import ElementTree as ET

from .errors import EngineError
from .render_preview import LibreOfficeRenderer
from .security import parse_xml_safe, validate_pptx_archive

MAX_RENDER_BATCH_SIZE = 8

_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

_SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
_MASTER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"

_STRIPPED_REL_SUFFIXES = (
    "/notesslide",
    "/notesmaster",
    "/comments",
    "/commentauthors",
)


def _local(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _rels_path_for(part_path: str) -> str:
    dirname = posixpath.dirname(part_path)
    basename = posixpath.basename(part_path)
    return posixpath.join(dirname, "_rels", f"{basename}.rels") if dirname else f"_rels/{basename}.rels"


def _resolve_rel_target(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def _relative_target(from_part: str, to_part: str) -> str:
    from_dir = posixpath.dirname(from_part)
    if not from_dir:
        return to_part
    return posixpath.relpath(to_part, from_dir).replace("\\", "/")


def _read_rels(zf: zipfile.ZipFile, part_path: str) -> list[dict[str, str]]:
    rels_path = _rels_path_for(part_path)
    if rels_path not in zf.namelist():
        return []
    root = parse_xml_safe(zf.read(rels_path))
    items: list[dict[str, str]] = []
    for elem in root:
        if _local(elem.tag) != "Relationship":
            continue
        rid = str(elem.attrib.get("Id", "")).strip()
        rtype = str(elem.attrib.get("Type", "")).strip()
        target = str(elem.attrib.get("Target", "")).strip()
        tmode = str(elem.attrib.get("TargetMode", "")).strip()
        resolved = target if tmode.lower() == "external" else _resolve_rel_target(part_path, target)
        items.append(
            {
                "id": rid,
                "type": rtype,
                "target": target,
                "target_mode": tmode,
                "resolved": resolved,
            }
        )
    return items


def _should_strip_rel(source_part: str, rel_type: str, resolved_target: str) -> bool:
    rt_lower = rel_type.lower()
    if any(rt_lower.endswith(suf) for suf in _STRIPPED_REL_SUFFIXES):
        return True
    # Avoid pulling unselected layouts when traversing from a slideMaster.
    if "/slidemasters/" in f"/{source_part.lower()}" and rt_lower.endswith("/slidelayout"):
        return True
    # Avoid back-references to presentation or unselected slides.
    if resolved_target == "ppt/presentation.xml":
        return True
    if rt_lower.endswith("/slide") and not source_part.endswith("presentation.xml"):
        return True
    return False


def _filter_rels_xml(raw_bytes: bytes, source_part: str, kept_parts: set[str]) -> bytes:
    root = parse_xml_safe(raw_bytes)
    new_root = ET.Element(f"{{{_REL_NS}}}Relationships")
    for elem in root:
        if _local(elem.tag) != "Relationship":
            continue
        rtype = str(elem.attrib.get("Type", "")).strip()
        target = str(elem.attrib.get("Target", "")).strip()
        tmode = str(elem.attrib.get("TargetMode", "")).strip()
        if tmode.lower() == "external":
            continue
        resolved = _resolve_rel_target(source_part, target)
        if _should_strip_rel(source_part, rtype, resolved):
            continue
        if resolved not in kept_parts:
            continue
        attrib = dict(elem.attrib)
        new_root.append(ET.Element(f"{{{_REL_NS}}}Relationship", attrib))
    return ET.tostring(new_root, encoding="utf-8", xml_declaration=True)


def _filter_master_rels_xml(raw_bytes: bytes, master_part: str, kept_parts: set[str]) -> tuple[bytes, set[str]]:
    """Keep only included slideLayouts and non-stripped dependencies in slideMaster*.xml.rels."""
    root = parse_xml_safe(raw_bytes)
    new_root = ET.Element(f"{{{_REL_NS}}}Relationships")
    kept_rids: set[str] = set()
    for elem in root:
        if _local(elem.tag) != "Relationship":
            continue
        rid = str(elem.attrib.get("Id", "")).strip()
        rtype = str(elem.attrib.get("Type", "")).strip()
        target = str(elem.attrib.get("Target", "")).strip()
        tmode = str(elem.attrib.get("TargetMode", "")).strip()
        if tmode.lower() == "external":
            continue
        resolved = _resolve_rel_target(master_part, target)
        if any(rtype.lower().endswith(suf) for suf in _STRIPPED_REL_SUFFIXES):
            continue
        if resolved not in kept_parts:
            continue
        kept_rids.add(rid)
        new_root.append(ET.Element(f"{{{_REL_NS}}}Relationship", dict(elem.attrib)))
    return ET.tostring(new_root, encoding="utf-8", xml_declaration=True), kept_rids


def _filter_master_xml(raw_bytes: bytes, kept_rids: set[str]) -> bytes:
    """Prune p:sldLayoutIdLst entries whose r:id is not in kept_rids."""
    root = parse_xml_safe(raw_bytes)
    for elem in root.iter():
        if _local(elem.tag) == "sldLayoutIdLst":
            to_remove = []
            for child in list(elem):
                if _local(child.tag) == "sldLayoutId":
                    rid = child.attrib.get(f"{{{_R_NS}}}id") or child.attrib.get("r:id") or ""
                    if rid not in kept_rids:
                        to_remove.append(child)
            for child in to_remove:
                elem.remove(child)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _rebuild_presentation_and_rels(
    pres_bytes: bytes,
    pres_rels_bytes: bytes,
    selected_slide_parts: list[str],
    required_masters: list[str],
    kept_parts: set[str],
) -> tuple[bytes, bytes]:
    """Rebuild presentation.xml (p:sldIdLst & p:sldMasterIdLst) and presentation.xml.rels."""
    pres_root = parse_xml_safe(pres_bytes)
    rels_root = parse_xml_safe(pres_rels_bytes)

    new_rels_root = ET.Element(f"{{{_REL_NS}}}Relationships")
    used_rids: set[str] = set()
    master_part_to_rid: dict[str, str] = {}

    # Preserve non-slide, non-master relationships (presProps, viewProps, tableStyles, theme, etc.)
    for elem in rels_root:
        if _local(elem.tag) != "Relationship":
            continue
        rid = str(elem.attrib.get("Id", "")).strip()
        rtype = str(elem.attrib.get("Type", "")).strip()
        target = str(elem.attrib.get("Target", "")).strip()
        tmode = str(elem.attrib.get("TargetMode", "")).strip()
        if tmode.lower() == "external":
            continue
        resolved = _resolve_rel_target("ppt/presentation.xml", target)
        rt_lower = rtype.lower()
        if rt_lower.endswith("/slide"):
            continue
        if any(rt_lower.endswith(suf) for suf in _STRIPPED_REL_SUFFIXES):
            continue
        if rt_lower.endswith("/slidemaster"):
            if resolved in required_masters:
                master_part_to_rid[resolved] = rid
                used_rids.add(rid)
                new_rels_root.append(ET.Element(f"{{{_REL_NS}}}Relationship", dict(elem.attrib)))
            continue
        if resolved in kept_parts:
            used_rids.add(rid)
            new_rels_root.append(ET.Element(f"{{{_REL_NS}}}Relationship", dict(elem.attrib)))

    next_rid_num = 1

    def _alloc_rid() -> str:
        nonlocal next_rid_num
        while f"rId{next_rid_num}" in used_rids:
            next_rid_num += 1
        rid = f"rId{next_rid_num}"
        used_rids.add(rid)
        next_rid_num += 1
        return rid

    # Ensure every required master has a relationship
    for m_part in required_masters:
        if m_part not in master_part_to_rid:
            rid = _alloc_rid()
            master_part_to_rid[m_part] = rid
            new_rels_root.append(
                ET.Element(
                    f"{{{_REL_NS}}}Relationship",
                    {
                        "Id": rid,
                        "Type": _MASTER_REL_TYPE,
                        "Target": _relative_target("ppt/presentation.xml", m_part),
                    },
                )
            )

    # Filter p:sldMasterIdLst to required masters only
    kept_master_rids = set(master_part_to_rid.values())
    for elem in pres_root.iter():
        if _local(elem.tag) == "sldMasterIdLst":
            for child in list(elem):
                if _local(child.tag) == "sldMasterId":
                    rid = child.attrib.get(f"{{{_R_NS}}}id") or child.attrib.get("r:id") or ""
                    if rid not in kept_master_rids:
                        elem.remove(child)

    # Rebuild p:sldIdLst in exact requested order
    sld_id_lst = None
    for elem in pres_root.iter():
        if _local(elem.tag) == "sldIdLst":
            sld_id_lst = elem
            break
    if sld_id_lst is None:
        sld_id_lst = ET.SubElement(pres_root, f"{{{_P_NS}}}sldIdLst")
    else:
        for child in list(sld_id_lst):
            sld_id_lst.remove(child)

    for idx, slide_part in enumerate(selected_slide_parts):
        rid = _alloc_rid()
        new_rels_root.append(
            ET.Element(
                f"{{{_REL_NS}}}Relationship",
                {
                    "Id": rid,
                    "Type": _SLIDE_REL_TYPE,
                    "Target": _relative_target("ppt/presentation.xml", slide_part),
                },
            )
        )
        ET.SubElement(
            sld_id_lst,
            f"{{{_P_NS}}}sldId",
            {
                "id": str(256 + idx),
                f"{{{_R_NS}}}id": rid,
            },
        )

    return (
        ET.tostring(pres_root, encoding="utf-8", xml_declaration=True),
        ET.tostring(new_rels_root, encoding="utf-8", xml_declaration=True),
    )


def _rebuild_content_types(ct_bytes: bytes, kept_parts: set[str]) -> bytes:
    """Recalculate [Content_Types].xml keeping Defaults and Overrides only for kept_parts."""
    root = parse_xml_safe(ct_bytes)
    new_root = ET.Element(f"{{{_CT_NS}}}Types")
    for elem in root:
        lname = _local(elem.tag)
        if lname == "Default":
            new_root.append(ET.Element(f"{{{_CT_NS}}}Default", dict(elem.attrib)))
        elif lname == "Override":
            part_name = str(elem.attrib.get("PartName", "")).lstrip("/")
            if part_name in kept_parts:
                new_root.append(ET.Element(f"{{{_CT_NS}}}Override", dict(elem.attrib)))
    return ET.tostring(new_root, encoding="utf-8", xml_declaration=True)


def build_subset_package(
    src_pptx: Path | str,
    selected_slide_parts: Sequence[str],
    out_pptx: Path | str,
) -> Path:
    """Build a minimal-dependency OPC .pptx containing ONLY selected_slide_parts in exact order."""
    src_path = Path(src_pptx)
    out_path = Path(out_pptx)

    selected = [posixpath.normpath(str(p).lstrip("/")) for p in selected_slide_parts]
    if not selected:
        raise EngineError("DISTILL_FAILED", "selected_slide_parts must not be empty.")
    if len(selected) != len(set(selected)):
        raise EngineError("DISTILL_FAILED", "selected_slide_parts contains duplicate slide parts.")

    validate_pptx_archive(src_path, error_code="DISTILL_FAILED")

    with zipfile.ZipFile(src_path, "r") as zf:
        all_names = set(zf.namelist())
        for sp in selected:
            if sp not in all_names:
                raise EngineError("DISTILL_FAILED", f"Selected slide part not found in source PPTX: {sp}")

        if "ppt/presentation.xml" not in all_names or "ppt/_rels/presentation.xml.rels" not in all_names:
            raise EngineError("DISTILL_FAILED", "Invalid PPTX: missing presentation.xml or its rels.")

        # Collect non-slide/non-master presentation-level auxiliary parts (presProps, viewProps, tableStyles, theme)
        kept_parts: set[str] = {"ppt/presentation.xml"}
        queue: list[str] = list(selected)

        pres_rels = _read_rels(zf, "ppt/presentation.xml")
        for rel in pres_rels:
            rt_lower = rel["type"].lower()
            if rel["target_mode"].lower() == "external":
                continue
            if rt_lower.endswith("/slide") or rt_lower.endswith("/slidemaster"):
                continue
            if any(rt_lower.endswith(suf) for suf in _STRIPPED_REL_SUFFIXES):
                continue
            target = rel["resolved"]
            if target in all_names and target not in kept_parts:
                queue.append(target)

        required_masters: list[str] = []
        visited: set[str] = set()

        while queue:
            part = queue.pop(0)
            if part in visited or part not in all_names:
                continue
            visited.add(part)
            kept_parts.add(part)

            for rel in _read_rels(zf, part):
                if rel["target_mode"].lower() == "external":
                    continue
                target = rel["resolved"]
                if _should_strip_rel(part, rel["type"], target):
                    continue
                if target in all_names:
                    if rel["type"].lower().endswith("/slidemaster") and target not in required_masters:
                        required_masters.append(target)
                    if target not in visited:
                        queue.append(target)

        # Rewrite presentation.xml, presentation.xml.rels, [Content_Types].xml, and filtered .rels/masters
        pres_xml, pres_rels_xml = _rebuild_presentation_and_rels(
            zf.read("ppt/presentation.xml"),
            zf.read("ppt/_rels/presentation.xml.rels"),
            selected,
            required_masters,
            kept_parts,
        )
        ct_xml = _rebuild_content_types(zf.read("[Content_Types].xml"), kept_parts)

        out_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_path = out_path.parent / f".{out_path.name}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp.pptx"
        try:
            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as out_zf:
                out_zf.writestr("[Content_Types].xml", ct_xml)
                if "_rels/.rels" in all_names:
                    out_zf.writestr("_rels/.rels", zf.read("_rels/.rels"))
                out_zf.writestr("ppt/presentation.xml", pres_xml)
                out_zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)

                for part in sorted(kept_parts):
                    if part == "ppt/presentation.xml":
                        continue
                    if part in required_masters:
                        m_rels_path = _rels_path_for(part)
                        if m_rels_path in all_names:
                            m_rels_bytes, kept_rids = _filter_master_rels_xml(
                                zf.read(m_rels_path), part, kept_parts
                            )
                            out_zf.writestr(m_rels_path, m_rels_bytes)
                            out_zf.writestr(part, _filter_master_xml(zf.read(part), kept_rids))
                        else:
                            out_zf.writestr(part, zf.read(part))
                        continue

                    out_zf.writestr(part, zf.read(part))
                    rels_path = _rels_path_for(part)
                    if rels_path in all_names:
                        out_zf.writestr(rels_path, _filter_rels_xml(zf.read(rels_path), part, kept_parts))

            validate_pptx_archive(tmp_path, error_code="DISTILL_FAILED")
            os.replace(tmp_path, out_path)
        finally:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)

    return out_path


def _invoke_renderer(renderer: Any, pptx_path: Path, work_dir: Path) -> list[Path]:
    if hasattr(renderer, "render") and callable(renderer.render):
        return list(renderer.render(pptx_path, work_dir))
    if callable(renderer):
        return list(renderer(pptx_path, work_dir))
    raise EngineError("REPRESENTATIVE_RENDER_FAILED", "Invalid renderer object provided.")


def render_selected(
    src_pptx: Path | str,
    selected_pages: Sequence[dict[str, Any]],
    renders_dir: Path | str,
    *,
    batch_size: int = MAX_RENDER_BATCH_SIZE,
    renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
) -> dict[str, Any]:
    """Split selected_pages into <=8 page subset packages and render via isolated LibreOffice or injectable renderer."""
    if not isinstance(batch_size, int) or isinstance(batch_size, bool) or batch_size <= 0 or batch_size > MAX_RENDER_BATCH_SIZE:
        raise EngineError(
            "INVALID_ARGUMENTS",
            f"batch_size must be an integer between 1 and {MAX_RENDER_BATCH_SIZE}, got {batch_size!r}.",
        )

    src_path = Path(src_pptx)
    out_dir = Path(renders_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    pages = list(selected_pages)
    if not pages:
        return {
            "full_source_import_count": 0,
            "full_source_render_count": 0,
            "selected_source_page_count": 0,
            "rendered_source_page_count": 0,
            "batch_count": 0,
            "rendered_png_map": {},
        }

    active_renderer = renderer if renderer is not None else LibreOfficeRenderer()
    rendered_png_map: dict[str, str] = {}
    batches = [pages[i : i + batch_size] for i in range(0, len(pages), batch_size)]

    with tempfile.TemporaryDirectory(prefix="v6_render_") as tmp_root:
        tmp_dir = Path(tmp_root)
        for b_idx, batch in enumerate(batches):
            slide_parts = [str(p["slide_part"]) for p in batch]
            subset_pptx = tmp_dir / f"subset_batch_{b_idx:03d}.pptx"
            build_subset_package(src_path, slide_parts, subset_pptx)

            batch_render_dir = tmp_dir / f"out_batch_{b_idx:03d}"
            batch_render_dir.mkdir(parents=True, exist_ok=True)
            try:
                pngs = _invoke_renderer(active_renderer, subset_pptx, batch_render_dir)
            except EngineError as exc:
                raise EngineError(
                    "REPRESENTATIVE_RENDER_FAILED",
                    f"Batch {b_idx} rendering failed: {exc.message}",
                    {"batch_index": b_idx, "cause_code": exc.code},
                ) from exc
            except Exception as exc:
                raise EngineError(
                    "REPRESENTATIVE_RENDER_FAILED",
                    f"Batch {b_idx} rendering failed: {exc}",
                    {"batch_index": b_idx},
                ) from exc

            if len(pngs) != len(batch):
                raise EngineError(
                    "REPRESENTATIVE_RENDER_FAILED",
                    f"Batch {b_idx} rendered {len(pngs)} PNG(s) for {len(batch)} selected slide(s).",
                    {"batch_index": b_idx, "expected": len(batch), "actual": len(pngs)},
                )

            for page, raw_png in zip(batch, pngs):
                png_src = Path(raw_png)
                if not png_src.is_file() or png_src.stat().st_size == 0:
                    raise EngineError(
                        "REPRESENTATIVE_RENDER_FAILED",
                        f"Missing or empty rendered PNG for page '{page.get('page_id')}'.",
                        {"page_id": page.get("page_id"), "png_path": str(png_src)},
                    )
                page_id = str(page["page_id"])
                dest_png = out_dir / f"{page_id}.png"
                shutil.copy2(png_src, dest_png)
                rendered_png_map[page_id] = str(dest_png)

    return {
        "full_source_import_count": 0,
        "full_source_render_count": 0,
        "selected_source_page_count": len(pages),
        "rendered_source_page_count": len(rendered_png_map),
        "batch_count": len(batches),
        "rendered_png_map": rendered_png_map,
    }
