"""V6 S4 deep sanitization and independent zero-leakage asset sweep."""

from __future__ import annotations

import io
import posixpath
import zipfile
from pathlib import Path
from typing import Any, Iterable, Sequence
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from PIL import Image

from .distill_semantics import verify_s3_lock
from .errors import EngineError
from .security import atomic_write_bytes, atomic_write_text, parse_xml_safe, validate_pptx_archive

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

_PLACEHOLDER_PREFIX = "[占位标签:"
_WORKBOOK_EXTS = (".xlsx", ".xls", ".xlsm", ".xlsb")


def _local(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _rels_path_for(part_path: str) -> str:
    if not part_path:
        return "_rels/.rels"
    dirname = posixpath.dirname(part_path)
    basename = posixpath.basename(part_path)
    return posixpath.join(dirname, "_rels", f"{basename}.rels") if dirname else f"_rels/{basename}.rels"


def _owner_part_for_rels(rels_path: str) -> str:
    if rels_path == "_rels/.rels":
        return ""
    # e.g. ppt/slides/_rels/slide1.xml.rels -> ppt/slides/slide1.xml
    dirname = posixpath.dirname(rels_path)  # .../ _rels
    parent_dir = posixpath.dirname(dirname)
    base = posixpath.basename(rels_path)
    owner_name = base[:-5] if base.endswith(".rels") else base
    return posixpath.join(parent_dir, owner_name) if parent_dir else owner_name


def _resolve_rel_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    base_dir = posixpath.dirname(source_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def _is_embedding_part(part_name: str) -> bool:
    lower = part_name.lower()
    if lower.startswith("ppt/embeddings/"):
        return True
    return lower.startswith("ppt/") and lower.endswith(_WORKBOOK_EXTS)


def _is_notes_part(part_name: str) -> bool:
    lower = part_name.lower()
    return lower.startswith("ppt/notesslides/") or lower.startswith("ppt/notesmasters/")


def _sanitize_alt_text(root: ET.Element) -> None:
    for elem in root.iter():
        if _local(elem.tag) == "cNvPr":
            elem.attrib.pop("descr", None)
            elem.attrib.pop("title", None)


def _shape_role(sp_elem: ET.Element) -> str:
    for elem in sp_elem.iter():
        if _local(elem.tag) == "ph":
            return str(elem.attrib.get("type", "body")).strip().lower() or "body"
    return "free_text"


def _replace_text_in_container(container: ET.Element, role: str) -> None:
    label = f"{_PLACEHOLDER_PREFIX}{role}]"
    replaced_first = False
    for elem in container.iter():
        if _local(elem.tag) == "t":
            if not replaced_first:
                elem.text = label
                replaced_first = True
            else:
                elem.text = ""


def _sanitize_slide_xml(slide_bytes: bytes) -> bytes:
    root = parse_xml_safe(slide_bytes)
    _sanitize_alt_text(root)

    for elem in root.iter():
        ltag = _local(elem.tag)
        if ltag == "sp":
            # Only replace if there is at least one <a:t> element inside this shape
            has_text = any(_local(sub.tag) == "t" for sub in elem.iter())
            if has_text:
                _replace_text_in_container(elem, _shape_role(elem))
        elif ltag == "tbl":
            for cell in elem.iter():
                if _local(cell.tag) == "tc":
                    if any(_local(sub.tag) == "t" for sub in cell.iter()):
                        _replace_text_in_container(cell, "table")
        elif ltag == "oleObj":
            # Remove embedded OLE reference attributes if present
            for attr_k in list(elem.attrib.keys()):
                if attr_k.endswith("}id") or attr_k == "r:id":
                    elem.attrib.pop(attr_k, None)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _sanitize_chart_xml(chart_bytes: bytes) -> bytes:
    root = parse_xml_safe(chart_bytes)
    _sanitize_alt_text(root)

    # Remove c:externalData and c:f elements, and clear c:numCache / c:strCache / c:multiLvlStrCache points
    for parent in list(root.iter()):
        for child in list(parent):
            ctag = _local(child.tag)
            if ctag in ("externalData", "f"):
                parent.remove(child)
            elif ctag in ("numCache", "strCache", "multiLvlStrCache"):
                for sub in list(child):
                    stag = _local(sub.tag)
                    if stag == "pt":
                        child.remove(sub)
                    elif stag == "ptCount":
                        sub.attrib["val"] = "0"

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _crop_image_bytes(img_bytes: bytes, l_pct: float, t_pct: float, r_pct: float, b_pct: float) -> bytes | None:
    try:
        with Image.open(io.BytesIO(img_bytes)) as im:
            w, h = im.size
            if w <= 1 or h <= 1:
                return None
            left = max(0, min(w - 1, int(round(w * l_pct))))
            top = max(0, min(h - 1, int(round(h * t_pct))))
            right = max(left + 1, min(w, int(round(w * (1.0 - r_pct)))))
            bottom = max(top + 1, min(h, int(round(h * (1.0 - b_pct)))))
            cropped = im.crop((left, top, right, bottom))
            fmt = im.format or "PNG"
            out = io.BytesIO()
            if fmt.upper() in ("JPEG", "JPG") and cropped.mode in ("RGBA", "P"):
                cropped = cropped.convert("RGB")
            cropped.save(out, format=fmt)
            return out.getvalue()
    except Exception:
        return None


def _strip_cropped_pixels(
    parts: dict[str, bytes],
    slide_and_layout_parts: list[str],
) -> None:
    """Physically crop images referenced with a:srcRect and remove a:srcRect."""
    for part_name in slide_and_layout_parts:
        raw = parts.get(part_name)
        if raw is None:
            continue
        root = parse_xml_safe(raw)
        rels_path = _rels_path_for(part_name)
        rels_map: dict[str, str] = {}
        if rels_path in parts:
            rels_root = parse_xml_safe(parts[rels_path])
            for rel in rels_root:
                if _local(rel.tag) == "Relationship":
                    rid = str(rel.attrib.get("Id", "")).strip()
                    tgt = str(rel.attrib.get("Target", "")).strip()
                    if rid and tgt:
                        rels_map[rid] = _resolve_rel_target(part_name, tgt)

        modified = False
        for blip_fill in root.iter():
            if _local(blip_fill.tag) != "blipFill":
                continue
            src_rect = None
            blip = None
            for child in blip_fill:
                ctag = _local(child.tag)
                if ctag == "srcRect":
                    src_rect = child
                elif ctag == "blip":
                    blip = child
            if src_rect is None:
                continue

            l_val = int(src_rect.attrib.get("l", "0") or 0)
            t_val = int(src_rect.attrib.get("t", "0") or 0)
            r_val = int(src_rect.attrib.get("r", "0") or 0)
            b_val = int(src_rect.attrib.get("b", "0") or 0)

            if any(v > 0 for v in (l_val, t_val, r_val, b_val)) and blip is not None:
                rid = ""
                for ak, av in blip.attrib.items():
                    if ak.endswith("}embed") or ak == "r:embed":
                        rid = av
                        break
                media_part = rels_map.get(rid, "")
                if media_part and media_part in parts:
                    cropped_bytes = _crop_image_bytes(
                        parts[media_part],
                        max(0.0, l_val / 100000.0),
                        max(0.0, t_val / 100000.0),
                        max(0.0, r_val / 100000.0),
                        max(0.0, b_val / 100000.0),
                    )
                    if cropped_bytes is not None:
                        parts[media_part] = cropped_bytes

            blip_fill.remove(src_rect)
            modified = True

        if modified:
            parts[part_name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _prune_hidden_slides_and_rels(parts: dict[str, bytes]) -> list[str]:
    """Remove hidden slides (show='0') and prune orphan/stripped relationships & content types."""
    hidden_slide_parts: set[str] = set()
    for name in list(parts.keys()):
        if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
            root = parse_xml_safe(parts[name])
            show_attr = str(root.attrib.get("show", "1")).strip().lower()
            if show_attr in ("0", "false"):
                hidden_slide_parts.add(name)

    for hs in hidden_slide_parts:
        parts.pop(hs, None)
        parts.pop(_rels_path_for(hs), None)

    # Remove embeddings and notes
    for name in list(parts.keys()):
        if _is_embedding_part(name) or _is_notes_part(name):
            parts.pop(name, None)
            parts.pop(_rels_path_for(name), None)

    # Prune presentation.xml p:sldIdLst for removed slides
    pres_part = "ppt/presentation.xml"
    pres_rels_part = _rels_path_for(pres_part)
    kept_slide_rids: set[str] = set()
    if pres_rels_part in parts:
        pres_rels_root = parse_xml_safe(parts[pres_rels_part])
        for rel in list(pres_rels_root):
            if _local(rel.tag) != "Relationship":
                continue
            rid = str(rel.attrib.get("Id", "")).strip()
            rtype = str(rel.attrib.get("Type", "")).strip().lower()
            target = str(rel.attrib.get("Target", "")).strip()
            resolved = _resolve_rel_target(pres_part, target)
            if resolved in parts and not _is_notes_part(resolved) and not _is_embedding_part(resolved):
                if rtype.endswith("/slide"):
                    kept_slide_rids.add(rid)
            else:
                pres_rels_root.remove(rel)
        parts[pres_rels_part] = ET.tostring(pres_rels_root, encoding="utf-8", xml_declaration=True)

    if pres_part in parts:
        pres_root = parse_xml_safe(parts[pres_part])
        for elem in pres_root.iter():
            if _local(elem.tag) == "sldIdLst":
                for child in list(elem):
                    if _local(child.tag) == "sldId":
                        rid = child.attrib.get(f"{{{_R_NS}}}id") or child.attrib.get("r:id") or ""
                        if rid not in kept_slide_rids:
                            elem.remove(child)
        parts[pres_part] = ET.tostring(pres_root, encoding="utf-8", xml_declaration=True)

    # Prune all orphan .rels and dangling Relationship entries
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

    # Rebuild [Content_Types].xml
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

    return sorted(hidden_slide_parts)


def _render_sanitized_svg(
    variant: dict[str, Any],
    slide_bytes: bytes | None,
    guide: dict[str, Any] | None,
) -> str:
    """Generate a deterministic, zero-leakage representative SVG for a sanitized variant."""
    vid = str(variant["variant_id"])
    eid = str(variant["expression_id"])
    shapes_svg: list[str] = []

    if slide_bytes is not None:
        root = parse_xml_safe(slide_bytes)
        sw = 12192000.0
        sh = 6858000.0
        for elem in root.iter():
            ltag = _local(elem.tag)
            if ltag not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
                continue
            x, y, cx, cy = 0.0, 0.0, 0.0, 0.0
            for sub in elem:
                if _local(sub.tag) in ("spPr", "grpSpPr"):
                    for pchild in sub:
                        if _local(pchild.tag) == "xfrm":
                            for xchild in pchild:
                                if _local(xchild.tag) == "off":
                                    x = float(xchild.attrib.get("x", 0)) / sw * 1920.0
                                    y = float(xchild.attrib.get("y", 0)) / sh * 1080.0
                                elif _local(xchild.tag) == "ext":
                                    cx = float(xchild.attrib.get("cx", 0)) / sw * 1920.0
                                    cy = float(xchild.attrib.get("cy", 0)) / sh * 1080.0
            if cx <= 0 or cy <= 0:
                continue
            role = _shape_role(elem) if ltag == "sp" else ("image" if ltag == "pic" else ltag)
            label = escape(f"{_PLACEHOLDER_PREFIX}{role}]")
            shapes_svg.append(
                f'  <g data-role="{escape(role)}">\n'
                f'    <rect x="{x:.1f}" y="{y:.1f}" width="{cx:.1f}" height="{cy:.1f}" '
                f'fill="#F4F6F9" stroke="#94A3B8" stroke-width="2" rx="4"/>\n'
                f'    <text x="{x + 12:.1f}" y="{y + 28:.1f}" font-family="Arial, Microsoft YaHei, sans-serif" '
                f'font-size="16" fill="#1E293B">{label}</text>\n'
                f'  </g>'
            )

    if not shapes_svg:
        roles = (guide or {}).get("slot_roles") or ["body"]
        label = escape(f"{_PLACEHOLDER_PREFIX}{roles[0]}]")
        shapes_svg.append(
            f'  <g data-role="{escape(str(roles[0]))}">\n'
            f'    <rect x="80" y="120" width="1760" height="840" fill="#F4F6F9" stroke="#94A3B8" stroke-width="2" rx="6"/>\n'
            f'    <text x="110" y="170" font-family="Arial, Microsoft YaHei, sans-serif" font-size="20" fill="#1E293B">{label}</text>\n'
            f'  </g>'
        )

    body = "\n".join(shapes_svg)
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080" '
        f'data-variant-id="{escape(vid)}" data-expression-id="{escape(eid)}">\n'
        '  <rect x="0" y="0" width="1920" height="1080" fill="#FFFFFF"/>\n'
        f"{body}\n"
        "</svg>\n"
    )


def sweep_assets(
    target_paths: Path | str | Iterable[Path | str],
    forbidden_tokens: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Independent recursive unpack & XML/media/SVG scanner enforcing zero business residue."""
    if isinstance(target_paths, (str, Path)):
        raw_targets = [Path(target_paths)]
    else:
        raw_targets = [Path(p) for p in target_paths]

    files_to_scan: list[Path] = []
    for target in raw_targets:
        if not target.exists():
            raise EngineError("SANITIZATION_FAILED", f"Sweep target does not exist: {target}")
        if target.is_dir():
            for p in sorted(target.rglob("*")):
                if p.is_file():
                    files_to_scan.append(p)
        else:
            files_to_scan.append(target)

    tokens = [t for t in (forbidden_tokens or []) if isinstance(t, str) and t]
    findings: list[dict[str, str]] = []
    scanned_count = 0

    def _add_finding(code: str, location: str, detail: str) -> None:
        findings.append({"code": code, "location": location, "detail": detail})

    for fpath in files_to_scan:
        scanned_count += 1
        suffix = fpath.suffix.lower()

        if suffix == ".pptx":
            validate_pptx_archive(fpath, error_code="SANITIZATION_FAILED")
            with zipfile.ZipFile(fpath, "r") as zf:
                names = set(zf.namelist())
                for name in sorted(names):
                    raw = zf.read(name)
                    lower = name.lower()

                    if _is_embedding_part(name):
                        _add_finding("EMBEDDED_WORKBOOK_RESIDUE", f"{fpath}::{name}", "Embedded workbook/binary residue.")
                    if _is_notes_part(name):
                        _add_finding("NOTES_RESIDUE", f"{fpath}::{name}", "Speaker notes residue.")

                    if tokens:
                        decoded = raw.decode("utf-8", errors="ignore")
                        for tok in tokens:
                            if tok in decoded:
                                _add_finding("FORBIDDEN_TOKEN_RESIDUE", f"{fpath}::{name}", f"Canary token found: {tok}")

                    if lower.endswith(".rels"):
                        owner = _owner_part_for_rels(name)
                        if owner and owner not in names:
                            _add_finding("ORPHAN_RELS_RESIDUE", f"{fpath}::{name}", f"Orphan rels for missing owner {owner}")
                        rels_root = parse_xml_safe(raw)
                        for rel in rels_root:
                            if _local(rel.tag) != "Relationship":
                                continue
                            tgt = str(rel.attrib.get("Target", "")).strip()
                            tmode = str(rel.attrib.get("TargetMode", "")).strip().lower()
                            if tmode != "external" and tgt:
                                resolved = _resolve_rel_target(owner, tgt) if owner else posixpath.normpath(tgt.lstrip("/"))
                                if resolved not in names:
                                    _add_finding("ORPHAN_RELS_RESIDUE", f"{fpath}::{name}", f"Dangling target {resolved}")

                    elif lower.endswith(".xml"):
                        root = parse_xml_safe(raw)
                        for elem in root.iter():
                            ltag = _local(elem.tag)
                            if ltag == "cNvPr":
                                if str(elem.attrib.get("descr", "")).strip() or str(elem.attrib.get("title", "")).strip():
                                    _add_finding("ALT_TEXT_RESIDUE", f"{fpath}::{name}", "Non-empty alt text descr/title.")
                            elif ltag == "srcRect":
                                if any(int(elem.attrib.get(k, "0") or 0) != 0 for k in ("l", "t", "r", "b")):
                                    _add_finding("CROPPED_IMAGE_RESIDUE", f"{fpath}::{name}", "Uncropped a:srcRect residue.")

                        if lower.startswith("ppt/slides/slide") and lower.endswith(".xml"):
                            show_attr = str(root.attrib.get("show", "1")).strip().lower()
                            if show_attr in ("0", "false"):
                                _add_finding("HIDDEN_SLIDE_RESIDUE", f"{fpath}::{name}", "Hidden slide show='0' residue.")
                            for elem in root.iter():
                                if _local(elem.tag) == "t" and elem.text and elem.text.strip():
                                    txt = elem.text.strip()
                                    if not txt.startswith(_PLACEHOLDER_PREFIX):
                                        _add_finding("UNREDACTED_TEXT_RESIDUE", f"{fpath}::{name}", f"Unredacted text: {txt[:40]}")

                        elif lower.startswith("ppt/charts/") and lower.endswith(".xml"):
                            for elem in root.iter():
                                ltag = _local(elem.tag)
                                if ltag == "externalData":
                                    _add_finding("CHART_CACHE_RESIDUE", f"{fpath}::{name}", "Chart externalData residue.")
                                elif ltag == "f" and elem.text and elem.text.strip():
                                    _add_finding("CHART_CACHE_RESIDUE", f"{fpath}::{name}", "Chart formula residue.")
                                elif ltag in ("numCache", "strCache", "multiLvlStrCache"):
                                    if any(_local(sub.tag) == "pt" for sub in elem.iter()):
                                        _add_finding("CHART_CACHE_RESIDUE", f"{fpath}::{name}", f"Chart {ltag} points residue.")

        elif suffix in (".svg", ".xml", ".json", ".txt", ".md"):
            raw_bytes = fpath.read_bytes()
            if suffix in (".svg", ".xml"):
                parse_xml_safe(raw_bytes)
            if tokens:
                decoded = raw_bytes.decode("utf-8", errors="ignore")
                for tok in tokens:
                    if tok in decoded:
                        _add_finding("FORBIDDEN_TOKEN_RESIDUE", str(fpath), f"Canary token found: {tok}")

    if findings:
        finding_codes = sorted({f["code"] for f in findings})
        raise EngineError(
            "SANITIZATION_FAILED",
            f"Zero-leakage sweep failed with {len(findings)} finding(s): {', '.join(finding_codes)}",
            {"finding_codes": finding_codes, "findings": findings[:50]},
        )

    return {
        "passed": True,
        "scanned_files": scanned_count,
        "finding_codes": [],
        "findings": [],
    }


def sanitize_package(
    src_pptx: Path | str,
    selected_variants: Sequence[dict[str, Any]],
    s3_spec: dict[str, Any],
    out_dir: Path | str,
    *,
    expected_s3_sha256: str | None = None,
    forbidden_tokens: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Sanitize PPTX package and emit clean representative SVGs after verifying S3 lock."""
    expected_hash = expected_s3_sha256 if expected_s3_sha256 is not None else (
        s3_spec.get("s3_sha256") if isinstance(s3_spec, dict) else None
    )
    validated_s3 = verify_s3_lock(s3_spec, expected_hash)

    src_path = Path(src_pptx)
    validate_pptx_archive(src_path, error_code="SANITIZATION_FAILED")

    out_root = Path(out_dir)
    rep_dir = out_root / "representative_pages"
    rep_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(src_path, "r") as zf:
        parts: dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}

    # 1. Strip hidden slides, embeddings, notes, and orphan rels
    removed_hidden = _prune_hidden_slides_and_rels(parts)

    # 2. Sanitize slides, layouts, masters, and charts
    slide_and_layout_parts: list[str] = []
    for name in sorted(parts.keys()):
        lower = name.lower()
        if lower.startswith("ppt/slides/slide") and lower.endswith(".xml"):
            parts[name] = _sanitize_slide_xml(parts[name])
            slide_and_layout_parts.append(name)
        elif (lower.startswith("ppt/slidelayouts/") or lower.startswith("ppt/slidemasters/")) and lower.endswith(".xml"):
            root = parse_xml_safe(parts[name])
            _sanitize_alt_text(root)
            parts[name] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            slide_and_layout_parts.append(name)
        elif lower.startswith("ppt/charts/") and lower.endswith(".xml"):
            parts[name] = _sanitize_chart_xml(parts[name])

    # 3. Physically crop images with a:srcRect and remove a:srcRect
    _strip_cropped_pixels(parts, slide_and_layout_parts)

    # 4. Write sanitized PPTX
    sanitized_pptx = out_root / "sanitized_package.pptx"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as out_zf:
        for name in sorted(parts.keys()):
            out_zf.writestr(name, parts[name])
    atomic_write_bytes(sanitized_pptx, buf.getvalue())

    # 5. Emit sanitized representative SVGs
    guides = validated_s3.get("layout_usage_guide", {})
    rep_svgs: list[dict[str, str]] = []
    for variant in selected_variants:
        vid = str(variant["variant_id"])
        eid = str(variant["expression_id"])
        slide_part = str(variant.get("slide_part", ""))
        svg_path = rep_dir / f"{vid}.svg"
        svg_text = _render_sanitized_svg(variant, parts.get(slide_part), guides.get(eid))
        atomic_write_text(svg_path, svg_text)
        rep_svgs.append(
            {
                "variant_id": vid,
                "expression_id": eid,
                "svg_path": str(svg_path),
            }
        )

    # 6. Run independent zero-leakage sweep over sanitized PPTX + representative SVGs
    sweep_targets: list[Path] = [sanitized_pptx, rep_dir]
    sweep_result = sweep_assets(sweep_targets, forbidden_tokens=forbidden_tokens)

    return {
        "sanitized_pptx": str(sanitized_pptx),
        "representative_svgs": rep_svgs,
        "removed_hidden_slides": removed_hidden,
        "sweep_result": sweep_result,
        "s3_sha256": validated_s3["s3_sha256"],
    }
