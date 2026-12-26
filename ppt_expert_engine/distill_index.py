"""V6 S0 dual-entry preflight, streaming XML page indexer, and TRIAGE_V1_POLICY router."""

from __future__ import annotations

import hashlib
import posixpath
import zipfile
from pathlib import Path
from typing import Any, Iterable
from xml.etree.ElementTree import Element

from .distill_geometry import MAX_SOURCE_BYTES, check_entry_budget
from .distill_schemas import SCHEMA_VERSION, validate_document
from .errors import EngineError
from .runtime_paths import validate_client_alias
from .security import file_sha256, parse_xml_safe, project_root, resolve_contained_path, validate_pptx_archive
from .vendor import verify_vendor_integrity

TRIAGE_V1_POLICY = "TRIAGE_V1_POLICY"

_LOGICAL_W = 1920.0
_LOGICAL_H = 1080.0
_PAGE_LABEL_ROLES = frozenset({"sldnum", "ftr", "dt"})


def _is_page_label_chunk(chunk: str, obj: dict[str, Any]) -> bool:
    """True when a short pure-digit run is a printed page label (footer/slide-number shape or bottom strip)."""
    text = chunk.strip()
    if not (text.isdigit() and len(text) <= 4):
        return False
    role = str(obj.get("role") or "").strip().lower()
    if role in _PAGE_LABEL_ROLES:
        return True
    bbox = obj.get("bbox") or [0, 0, 0, 0]
    try:
        y_top = float(bbox[1])
        height = float(bbox[3])
    except (TypeError, ValueError):
        return False
    if height <= 0 or height > _LOGICAL_H * 0.12:
        return False
    return y_top >= _LOGICAL_H * 0.85
_ASPECT_16_9 = 16.0 / 9.0
_ASPECT_TOLERANCE = 0.03

_CHART_TAGS = frozenset(
    {
        "barChart",
        "bar3DChart",
        "lineChart",
        "line3DChart",
        "pieChart",
        "pie3DChart",
        "doughnutChart",
        "areaChart",
        "area3DChart",
        "scatterChart",
        "bubbleChart",
        "radarChart",
        "stockChart",
        "surfaceChart",
        "surface3DChart",
        "ofPieChart",
    }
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


def _read_rels_map(zf: zipfile.ZipFile, part_path: str) -> dict[str, dict[str, str]]:
    rels_path = _rels_path_for(part_path)
    if rels_path not in zf.namelist():
        return {}
    root = parse_xml_safe(zf.read(rels_path))
    rels: dict[str, dict[str, str]] = {}
    for elem in root.iter():
        if _local(elem.tag) != "Relationship":
            continue
        rid = str(elem.attrib.get("Id", "")).strip()
        target = str(elem.attrib.get("Target", "")).strip()
        rel_type = str(elem.attrib.get("Type", "")).strip()
        target_mode = str(elem.attrib.get("TargetMode", "")).strip()
        if rid:
            resolved = target if target_mode.lower() == "external" else _resolve_rel_target(part_path, target)
            rels[rid] = {
                "target": resolved,
                "type": rel_type,
                "target_mode": target_mode,
            }
    return rels


def _find_first(elem: Element, local_name: str) -> Element | None:
    for child in elem.iter():
        if _local(child.tag) == local_name:
            return child
    return None


def _parse_presentation_meta(zf: zipfile.ZipFile) -> dict[str, Any]:
    pres_part = "ppt/presentation.xml"
    if pres_part not in zf.namelist():
        raise EngineError("DISTILL_FAILED", "Invalid PPTX: missing ppt/presentation.xml")

    pres_root = parse_xml_safe(zf.read(pres_part))
    pres_rels = _read_rels_map(zf, pres_part)

    sld_sz = _find_first(pres_root, "sldSz")
    sw = int(sld_sz.attrib.get("cx", "0")) if sld_sz is not None else 0
    sh = int(sld_sz.attrib.get("cy", "0")) if sld_sz is not None else 0
    if sw <= 0 or sh <= 0 or abs((sw / sh) - _ASPECT_16_9) > _ASPECT_TOLERANCE:
        raise EngineError(
            "UNSUPPORTED_ASPECT_RATIO",
            f"Only 16:9 templates are supported (got {sw}x{sh} EMU).",
            {"slide_width_emu": sw, "slide_height_emu": sh},
        )

    slide_entries: list[dict[str, str]] = []
    for elem in pres_root.iter():
        if _local(elem.tag) == "sldId":
            rid = None
            for attr_k, attr_v in elem.attrib.items():
                if _local(attr_k) == "id" and "relationships" in attr_k.lower():
                    rid = attr_v
                    break
            if rid is None:
                for attr_k, attr_v in elem.attrib.items():
                    if attr_k.endswith("}id") or attr_k == "r:id":
                        rid = attr_v
                        break
            rel = pres_rels.get(rid or "")
            if rel and rel["target"] in zf.namelist():
                slide_entries.append({"rid": rid or "", "slide_part": rel["target"]})

    master_parts: list[str] = []
    for elem in pres_root.iter():
        if _local(elem.tag) == "sldMasterId":
            rid = None
            for attr_k, attr_v in elem.attrib.items():
                if attr_k.endswith("}id") or attr_k == "r:id":
                    rid = attr_v
                    break
            rel = pres_rels.get(rid or "")
            if rel and rel["target"] in zf.namelist():
                master_parts.append(rel["target"])

    raw_layout_count = 0
    for m_part in master_parts:
        m_rels = _read_rels_map(zf, m_part)
        for rel in m_rels.values():
            if rel["type"].lower().endswith("/slidelayout") and rel["target"] in zf.namelist():
                raw_layout_count += 1

    return {
        "slide_width_emu": sw,
        "slide_height_emu": sh,
        "aspect_ratio": round(sw / sh, 6),
        "slide_entries": slide_entries,
        "slide_count": len(slide_entries),
        "master_parts": master_parts,
        "master_count": len(master_parts),
        "raw_layout_count": raw_layout_count,
    }


def preflight_source(
    src_path: Path | str,
    alias: str,
    *,
    entry: str = "standard",
    check_vendor: bool = True,
    allowed_roots: Iterable[Path] | None = None,
) -> dict[str, Any]:
    """Run S0 security, aspect ratio, entry budget, and vendor preflight with zero side effects."""
    validate_client_alias(alias)
    roots = list(allowed_roots) if allowed_roots is not None else [Path.cwd(), project_root()]
    resolved_src = resolve_contained_path(src_path, roots)

    if not resolved_src.exists() or not resolved_src.is_file():
        raise EngineError("DISTILL_FAILED", f"Source PPTX not found: {resolved_src}")

    if resolved_src.suffix.lower() == ".pptm":
        raise EngineError("UNSUPPORTED_MACRO_FORMAT", "Macro-enabled .pptm files are forbidden.")
    if resolved_src.suffix.lower() != ".pptx":
        raise EngineError("DISTILL_FAILED", f"Expected .pptx file, got: {resolved_src.suffix}")

    file_size_bytes = resolved_src.stat().st_size
    if file_size_bytes > MAX_SOURCE_BYTES:
        slide_count = 0
        master_count = 0
        raw_layout_count = 0
        try:
            with zipfile.ZipFile(resolved_src, "r") as zf:
                try:
                    meta_over = _parse_presentation_meta(zf)
                    slide_count = int(meta_over["slide_count"])
                    master_count = int(meta_over["master_count"])
                    raw_layout_count = int(meta_over["raw_layout_count"])
                except Exception:
                    slide_count = sum(
                        1 for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n)
                    )
        except Exception:
            pass
        check_entry_budget(
            entry=entry,
            file_size_bytes=file_size_bytes,
            slide_count=slide_count,
            master_count=master_count,
            raw_layout_count=raw_layout_count,
        )
        raise EngineError(
            "SOURCE_BUDGET_EXCEEDED",
            f"Source PPTX size {file_size_bytes} bytes exceeds 128 MiB limit ({MAX_SOURCE_BYTES} bytes).",
            {
                "entry": entry,
                "file_size_bytes": file_size_bytes,
                "max_bytes": MAX_SOURCE_BYTES,
                "exceeded_dimensions": [
                    {"dimension": "file_size_bytes", "actual": file_size_bytes, "limit": MAX_SOURCE_BYTES}
                ],
            },
        )

    validate_pptx_archive(resolved_src, error_code="DISTILL_FAILED")

    with zipfile.ZipFile(resolved_src, "r") as zf:
        meta = _parse_presentation_meta(zf)

    budget = check_entry_budget(
        entry=entry,
        file_size_bytes=file_size_bytes,
        slide_count=meta["slide_count"],
        master_count=meta["master_count"],
        raw_layout_count=meta["raw_layout_count"],
    )

    if check_vendor:
        verify_vendor_integrity()

    doc: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "entry": entry,
        "alias": alias,
        "source_sha256": file_sha256(resolved_src),
        "file_size_bytes": file_size_bytes,
        "slide_count": meta["slide_count"],
        "master_count": meta["master_count"],
        "raw_layout_count": meta["raw_layout_count"],
        "slide_width_emu": meta["slide_width_emu"],
        "slide_height_emu": meta["slide_height_emu"],
        "aspect_ratio": meta["aspect_ratio"],
        "vendor_verified": bool(check_vendor),
        "warnings": budget["warnings"],
    }
    return validate_document("s0_preflight", doc, error_code="DISTILL_FAILED")


def _extract_bbox_emu(shape_elem: Element) -> list[int]:
    xfrm = None
    for child in shape_elem:
        lname = _local(child.tag)
        if lname == "xfrm":
            xfrm = child
            break
        if lname in ("spPr", "grpSpPr"):
            for sub in child:
                if _local(sub.tag) == "xfrm":
                    xfrm = sub
                    break
            if xfrm is not None:
                break
    if xfrm is None:
        return [0, 0, 0, 0]
    off = None
    ext = None
    for child in xfrm:
        lname = _local(child.tag)
        if lname == "off":
            off = child
        elif lname == "ext":
            ext = child
    x = int(off.attrib.get("x", "0")) if off is not None else 0
    y = int(off.attrib.get("y", "0")) if off is not None else 0
    cx = int(ext.attrib.get("cx", "0")) if ext is not None else 0
    cy = int(ext.attrib.get("cy", "0")) if ext is not None else 0
    return [x, y, cx, cy]


def _to_logical_bbox(bbox_emu: list[int], sw: int, sh: int) -> list[float]:
    x, y, cx, cy = bbox_emu
    return [
        round((x / sw) * _LOGICAL_W, 1),
        round((y / sh) * _LOGICAL_H, 1),
        round((cx / sw) * _LOGICAL_W, 1),
        round((cy / sh) * _LOGICAL_H, 1),
    ]


def _extract_text_stats(shape_elem: Element) -> tuple[int, str]:
    parts: list[str] = []
    for elem in shape_elem.iter():
        if _local(elem.tag) == "t" and elem.text:
            parts.append(elem.text)
    joined = "".join(parts)
    return len(joined.strip()), joined


def _detect_chart_type(zf: zipfile.ZipFile, slide_rels: dict[str, dict[str, str]], graphic_frame: Element) -> str | None:
    chart_elem = _find_first(graphic_frame, "chart")
    if chart_elem is None:
        return None
    rid = None
    for attr_k, attr_v in chart_elem.attrib.items():
        if attr_k.endswith("}id") or attr_k == "r:id":
            rid = attr_v
            break
    rel = slide_rels.get(rid or "")
    if not rel or rel["target"] not in zf.namelist():
        return "chart_unknown"
    chart_root = parse_xml_safe(zf.read(rel["target"]))
    for elem in chart_root.iter():
        lname = _local(elem.tag)
        if lname in _CHART_TAGS:
            return lname
    return "chart_unknown"


def _extract_placeholder_bboxes(root: Element) -> dict[str, Any]:
    by_idx_type: dict[tuple[str, str], list[int]] = {}
    by_idx: dict[str, list[int]] = {}
    by_type: dict[str, list[int]] = {}
    sp_tree = _find_first(root, "spTree")
    if sp_tree is None:
        return {"by_idx_type": by_idx_type, "by_idx": by_idx, "by_type": by_type}
    for child in sp_tree:
        if _local(child.tag) not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            continue
        ph = _find_first(child, "ph")
        if ph is None:
            continue
        bbox_emu = _extract_bbox_emu(child)
        if bbox_emu[2] <= 0 or bbox_emu[3] <= 0:
            continue
        idx_raw = ph.attrib.get("idx")
        type_raw = ph.attrib.get("type")
        idx_val = str(idx_raw).strip() if idx_raw is not None and str(idx_raw).strip() != "" else None
        type_val = str(type_raw).strip().lower() if type_raw is not None and str(type_raw).strip() != "" else None
        if idx_val is not None and type_val is not None:
            by_idx_type.setdefault((idx_val, type_val), bbox_emu)
        if idx_val is not None:
            by_idx.setdefault(idx_val, bbox_emu)
        if type_val is not None:
            by_type.setdefault(type_val, bbox_emu)
    return {"by_idx_type": by_idx_type, "by_idx": by_idx, "by_type": by_type}


def _resolve_placeholder_bbox(ph_elem: Element, ph_map: dict[str, Any] | None) -> list[int] | None:
    if not ph_map:
        return None
    idx_raw = ph_elem.attrib.get("idx")
    type_raw = ph_elem.attrib.get("type")
    idx_val = str(idx_raw).strip() if idx_raw is not None and str(idx_raw).strip() != "" else None
    type_val = str(type_raw).strip().lower() if type_raw is not None and str(type_raw).strip() != "" else None
    if idx_val is not None and type_val is not None:
        hit = ph_map["by_idx_type"].get((idx_val, type_val))
        if hit is not None:
            return list(hit)
    if idx_val is not None:
        hit = ph_map["by_idx"].get(idx_val)
        if hit is not None:
            return list(hit)
    if type_val is not None:
        hit = ph_map["by_type"].get(type_val)
        if hit is not None:
            return list(hit)
    if idx_val is None and type_val is None:
        hit = ph_map["by_type"].get("body")
        if hit is not None:
            return list(hit)
    return None


def _extract_shape_object(
    shape_elem: Element,
    sw: int,
    sh: int,
    zf: zipfile.ZipFile,
    slide_rels: dict[str, dict[str, str]],
    *,
    layout_placeholders: dict[str, Any] | None = None,
    master_placeholders: dict[str, Any] | None = None,
) -> tuple[dict[str, Any], str, str]:
    """Extract sanitized object metadata, shape category, and raw text (only for salted hashing)."""
    tag = _local(shape_elem.tag)
    bbox_emu = _extract_bbox_emu(shape_elem)
    bbox = _to_logical_bbox(bbox_emu, sw, sh)
    text_len, raw_text = _extract_text_stats(shape_elem)

    ph_elem = _find_first(shape_elem, "ph")
    is_placeholder = ph_elem is not None
    ph_type = str(ph_elem.attrib.get("type", "body")).lower() if ph_elem is not None else ""

    if is_placeholder and (bbox_emu[2] <= 0 or bbox_emu[3] <= 0):
        inherited = _resolve_placeholder_bbox(ph_elem, layout_placeholders)
        if inherited is None:
            inherited = _resolve_placeholder_bbox(ph_elem, master_placeholders)
        if inherited is not None:
            if bbox_emu == [0, 0, 0, 0]:
                bbox_emu = inherited
            else:
                bbox_emu = [
                    bbox_emu[0] if bbox_emu[0] != 0 else inherited[0],
                    bbox_emu[1] if bbox_emu[1] != 0 else inherited[1],
                    bbox_emu[2] if bbox_emu[2] > 0 else inherited[2],
                    bbox_emu[3] if bbox_emu[3] > 0 else inherited[3],
                ]
            bbox = _to_logical_bbox(bbox_emu, sw, sh)

    obj_risks: list[str] = []
    chart_type: str | None = None
    category = "other"
    role = ph_type if is_placeholder else "free_shape"

    if tag == "sp":
        category = "text"
        if not is_placeholder:
            role = "free_text" if text_len > 0 else "free_shape"
    elif tag == "pic":
        category = "image"
        role = ph_type if is_placeholder else "image"
        if _find_first(shape_elem, "srcRect") is not None:
            obj_risks.append("cropped_image")
    elif tag == "cxnSp":
        category = "connector"
        role = "connector"
    elif tag == "grpSp":
        category = "group"
        role = "group"
    elif tag == "graphicFrame":
        if _find_first(shape_elem, "tbl") is not None:
            category = "table"
            role = "table"
        elif _find_first(shape_elem, "chart") is not None:
            category = "chart"
            role = "chart"
            chart_type = _detect_chart_type(zf, slide_rels, shape_elem)
        else:
            category = "other"
            role = "graphic_frame"

    obj: dict[str, Any] = {
        "role": role,
        "category": category,
        "is_placeholder": is_placeholder,
        "bbox": bbox,
        "bbox_emu": bbox_emu,
        "text_char_count": text_len,
        "chart_type": chart_type,
        "risk_flags": obj_risks,
    }
    return obj, category, raw_text


def index_pages(
    src_path: Path | str,
    job_salt: str,
    *,
    source_sha256: str | None = None,
) -> dict[str, Any]:
    """Stream-parse PPTX slides in exact p:sldIdLst order and emit sanitized page_index."""
    path = Path(src_path)
    src_sha = source_sha256 or file_sha256(path)

    with zipfile.ZipFile(path, "r") as zf:
        meta = _parse_presentation_meta(zf)
        sw = meta["slide_width_emu"]
        sh = meta["slide_height_emu"]

        master_id_map = {m_part: f"m{idx}" for idx, m_part in enumerate(meta["master_parts"])}
        master_ph_cache: dict[str, dict[str, Any]] = {}
        layout_cache: dict[str, dict[str, Any]] = {}
        layout_counter_by_master: dict[str, int] = {}

        pages: list[dict[str, Any]] = []
        visible_count = 0
        hidden_count = 0

        for idx, entry in enumerate(meta["slide_entries"]):
            page_number = idx + 1
            page_id = f"p_{page_number:04d}"
            slide_part = entry["slide_part"]
            slide_root = parse_xml_safe(zf.read(slide_part))
            slide_rels = _read_rels_map(zf, slide_part)

            show_attr = str(slide_root.attrib.get("show", "1")).strip().lower()
            hidden = show_attr in ("0", "false")
            if hidden:
                hidden_count += 1
            else:
                visible_count += 1

            layout_part = ""
            master_part = ""
            has_notes = False
            has_embedded_workbook = False

            for rel in slide_rels.values():
                rtype = rel["type"].lower()
                if rtype.endswith("/slidelayout") and rel["target"] in zf.namelist():
                    layout_part = rel["target"]
                elif rtype.endswith("/notesslide"):
                    has_notes = True
                elif rtype.endswith(("/package", "/oleobject")) or rel["target"].lower().endswith((".xlsx", ".xls", ".xlsm")):
                    has_embedded_workbook = True

            layout_name = ""
            layout_id = ""
            master_id = ""
            if layout_part:
                if layout_part not in layout_cache:
                    l_root = parse_xml_safe(zf.read(layout_part))
                    c_sld = _find_first(l_root, "cSld")
                    lname = str(c_sld.attrib.get("name", "")).strip() if c_sld is not None else ""
                    l_rels = _read_rels_map(zf, layout_part)
                    m_part = ""
                    for rel in l_rels.values():
                        if rel["type"].lower().endswith("/slidemaster") and rel["target"] in zf.namelist():
                            m_part = rel["target"]
                            break
                    m_id = master_id_map.get(m_part, f"m_ext_{len(master_id_map)}")
                    if m_part and m_part not in master_id_map:
                        master_id_map[m_part] = m_id
                    l_num = layout_counter_by_master.get(m_id, 0)
                    layout_counter_by_master[m_id] = l_num + 1
                    layout_cache[layout_part] = {
                        "layout_id": f"{m_id}_l{l_num}",
                        "layout_name": lname or f"Layout {l_num}",
                        "master_id": m_id,
                        "master_part": m_part,
                        "placeholders": _extract_placeholder_bboxes(l_root),
                    }
                l_info = layout_cache[layout_part]
                layout_id = l_info["layout_id"]
                layout_name = l_info["layout_name"]
                master_id = l_info["master_id"]
                master_part = l_info["master_part"]
                if master_part and master_part not in master_ph_cache and master_part in zf.namelist():
                    m_root = parse_xml_safe(zf.read(master_part))
                    master_ph_cache[master_part] = _extract_placeholder_bboxes(m_root)

            shape_counts = {
                "text": 0,
                "chart": 0,
                "image": 0,
                "table": 0,
                "connector": 0,
                "group": 0,
                "other": 0,
            }
            objects: list[dict[str, Any]] = []
            page_risks: list[str] = []
            if hidden:
                page_risks.append("hidden")
            if has_notes:
                page_risks.append("notes")
            if has_embedded_workbook:
                page_risks.append("embedded_workbook")

            raw_text_chunks: list[str] = []
            raw_text_objects: list[tuple[str, dict[str, Any]]] = []
            layout_phs = layout_cache[layout_part]["placeholders"] if layout_part else None
            master_phs = master_ph_cache.get(master_part) if master_part else None
            sp_tree = _find_first(slide_root, "spTree")
            if sp_tree is not None:
                for child in sp_tree:
                    if _local(child.tag) in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
                        obj, cat, raw_txt = _extract_shape_object(
                            child,
                            sw,
                            sh,
                            zf,
                            slide_rels,
                            layout_placeholders=layout_phs,
                            master_placeholders=master_phs,
                        )
                        shape_counts[cat] = shape_counts.get(cat, 0) + 1
                        objects.append(obj)
                        if raw_txt:
                            raw_text_chunks.append(raw_txt)
                            raw_text_objects.append((raw_txt, obj))
                        for rf in obj["risk_flags"]:
                            if rf not in page_risks:
                                page_risks.append(rf)

            # Geometry signature preserves role-position pairs so title/body swaps stay distinct.
            geom_items = [
                (
                    o["role"],
                    o["category"],
                    o["is_placeholder"],
                    round(o["bbox"][0] / 40.0),
                    round(o["bbox"][1] / 40.0),
                    round(o["bbox"][2] / 40.0),
                    round(o["bbox"][3] / 40.0),
                )
                for o in objects
            ]
            geometry_signature = hashlib.sha256(repr(geom_items).encode("utf-8")).hexdigest()[:16]

            # Salted content fingerprint: never stores raw business text, raw images, or file paths.
            fp_input = f"{job_salt}|{page_id}|{geometry_signature}|{'|'.join(raw_text_chunks)}"
            content_fingerprint = hashlib.sha256(fp_input.encode("utf-8")).hexdigest()

            # Text-aware duplicate signature: only a short pure-digit chunk that
            # belongs to a footer/slide-number shape or sits in the bottom edge strip
            # of the page is masked as "#"; body digits (years, money, stage counts,
            # or even a number equal to the page index) stay literal.
            norm_chunks = [
                "#"
                if _is_page_label_chunk(chunk, obj)
                else " ".join(chunk.strip().lower().split())
                for chunk, obj in raw_text_objects
            ]
            norm_text = "|".join(c for c in norm_chunks if c)
            text_signature = (
                hashlib.sha256(norm_text.encode("utf-8")).hexdigest()[:16]
                if len(norm_text.replace("|", "").replace(" ", "")) >= 8
                else None
            )

            pages.append(
                {
                    "page_id": page_id,
                    "page_number": page_number,
                    "slide_part": slide_part,
                    "hidden": hidden,
                    "master_id": master_id,
                    "master_part": master_part,
                    "layout_id": layout_id,
                    "layout_part": layout_part,
                    "layout_name": layout_name,
                    "shape_counts": shape_counts,
                    "objects": objects,
                    "geometry_signature": geometry_signature,
                    "content_fingerprint": content_fingerprint,
                    "text_signature": text_signature,
                    "risk_flags": page_risks,
                }
            )

    doc: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "source_sha256": src_sha,
        "slide_count": len(pages),
        "visible_count": visible_count,
        "hidden_count": hidden_count,
        "pages": pages,
    }
    return validate_document("page_index", doc, error_code="DISTILL_FAILED")


def triage(s0_preflight: dict[str, Any], page_index: dict[str, Any]) -> dict[str, Any]:
    """Classify source deck into Path A / B / C using TRIAGE_V1_POLICY."""
    entry = str(s0_preflight["entry"])
    pages = page_index.get("pages", [])
    visible_pages = [p for p in pages if not p.get("hidden", False)]
    hidden_count = len(pages) - len(visible_pages)
    visible_count = len(visible_pages)

    if visible_count == 0:
        p_ratio = 0.0
        l_ratio = 0.0
        f_ratio = 1.0
    else:
        ph_bound_count = 0
        valid_layout_count = 0
        free_draw_count = 0

        for page in visible_pages:
            objs = page.get("objects", [])
            has_title_or_body_ph = any(
                o.get("is_placeholder") and o.get("role") in ("title", "ctrtitle", "subtitle", "body", "obj")
                for o in objs
            )
            has_body_or_content_ph = any(
                o.get("is_placeholder") and o.get("role") in ("body", "obj", "table", "chart")
                for o in objs
            )
            has_layout_master = bool(page.get("layout_part")) and bool(page.get("master_part"))
            is_blank_layout = "blank" in str(page.get("layout_name", "")).lower() or "空白" in str(page.get("layout_name", ""))

            if has_title_or_body_ph:
                ph_bound_count += 1
            if has_layout_master and (not is_blank_layout or has_title_or_body_ph):
                valid_layout_count += 1
            if not has_body_or_content_ph and len(objs) > 0:
                free_draw_count += 1

        p_ratio = ph_bound_count / visible_count
        l_ratio = valid_layout_count / visible_count
        f_ratio = free_draw_count / visible_count

    if entry == "standard" and p_ratio >= 0.70 and l_ratio >= 0.80 and f_ratio <= 0.30:
        path = "A"
    elif f_ratio >= 0.70 or l_ratio < 0.30:
        path = "C"
    else:
        path = "B"

    doc: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "policy": TRIAGE_V1_POLICY,
        "entry": entry,
        "path": path,
        "metrics": {
            "P": round(p_ratio, 4),
            "L": round(l_ratio, 4),
            "F": round(f_ratio, 4),
        },
        "full_import_allowed": path == "A",
        "full_source_render_allowed": path == "A",
        "visible_count": visible_count,
        "hidden_count": hidden_count,
    }
    return validate_document("s1_triage", doc, error_code="DISTILL_FAILED")
