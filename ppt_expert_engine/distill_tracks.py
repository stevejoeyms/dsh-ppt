"""V6 S4 Dual-Track A (editable native) / B (reference-only SVG) materialization and guard."""

from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path
from typing import Any

from .distill_schemas import SCHEMA_VERSION, validate_document
from .errors import EngineError
from .security import atomic_write_json, parse_xml_safe

_UNEDITABLE_RISKS = frozenset({"uneditable_vector", "3d_chart", "smartart"})
_RASTER_DOMINANT_CARRIERS = frozenset({"image"})
_REVIEWABLE_STRUCTURE_RISKS = frozenset({"complex_group"})


def _natural_track(
    mode_features: dict[str, Any],
    checklist_entry: dict[str, Any],
) -> tuple[str, str]:
    carrier = str(mode_features.get("primary_visual_carrier", "text_blocks"))
    subtype = str(mode_features.get("chart_or_table_subtype", "none")).lower()
    risks = set(checklist_entry.get("risk_flags", []))

    if carrier in _RASTER_DOMINANT_CARRIERS:
        return "B", f"raster_dominant_carrier:{carrier}"
    if "3d" in subtype:
        return "B", f"unsupported_3d_chart:{subtype}"
    if risks & _UNEDITABLE_RISKS:
        return "B", f"uneditable_risk:{','.join(sorted(risks & _UNEDITABLE_RISKS))}"
    if carrier in ("diagram_connector", "grouped_diagram"):
        note = "+complex_group_review" if risks & _REVIEWABLE_STRUCTURE_RISKS else ""
        return "A", f"native_diagram_editable{note}"

    return "A", "native_editable_shell"


def _classify_variant_track(
    variant: dict[str, Any],
    mode_features: dict[str, Any],
    checklist_entry: dict[str, Any],
) -> tuple[str, str]:
    """Return (track, reason) for a variant: 'A' (editable) or 'B' (reference_only).

    Track B is reserved for genuinely uneditable carriers (raster-dominant pages,
    3D charts, SmartArt, uneditable vectors). Connector/group-heavy native DrawingML
    diagrams are structurally abstractable and stay Track A candidates.
    force_track='B' (safe direction) is always honored; force_track='A' can NEVER
    override a B-class condition (uneditable carriers/risks win over human forcing).
    """
    natural_track, natural_reason = _natural_track(mode_features, checklist_entry)
    force = variant.get("force_track")
    if force == "B":
        return "B", "explicit_override"
    if force == "A":
        if natural_track == "B":
            return "B", f"force_track_A_blocked:{natural_reason}"
        return "A", "explicit_override"
    return natural_track, natural_reason


_UNEDITABLE_XML_MARKERS = (
    "schemas.openxmlformats.org/drawingml/2006/diagram",  # SmartArt
    "oleobject",
    "bar3dchart",
    "pie3dchart",
    "line3dchart",
    "area3dchart",
    "surface3dchart",
)


_UNEDITABLE_CHART_MARKERS = (
    "bar3dchart",
    "pie3dchart",
    "line3dchart",
    "area3dchart",
    "surface3dchart",
    "view3d",
)


def _resolve_rels_part(part_name: str) -> str:
    parent = posixpath.dirname(part_name)
    base = posixpath.basename(part_name)
    return posixpath.join(parent, "_rels", f"{base}.rels")


def _resolve_target_part(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _resolve_slide_part_by_number(zf: zipfile.ZipFile, slide_number: int) -> str | None:
    if "ppt/presentation.xml" not in zf.namelist():
        return None
    pres_root = parse_xml_safe(zf.read("ppt/presentation.xml"))
    rels_part = _resolve_rels_part("ppt/presentation.xml")
    if rels_part not in zf.namelist():
        return None
    rels_root = parse_xml_safe(zf.read(rels_part))
    rid_map: dict[str, str] = {}
    for rel in rels_root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            rid_map[rid] = _resolve_target_part("ppt/presentation.xml", target)
    sld_ids = [
        el
        for el in pres_root.iter()
        if isinstance(el.tag, str) and el.tag.split("}")[-1] == "sldId"
    ]
    idx = int(slide_number) - 1
    if idx < 0 or idx >= len(sld_ids):
        return None
    rid = None
    for k, v in sld_ids[idx].attrib.items():
        if k.endswith("}id") or k == "id":
            if v in rid_map:
                rid = v
                break
    return rid_map.get(rid) if rid else None


def _shape_level_editable(
    pptx_path: Path | str | None,
    slide_number: int,
    *,
    slide_part: str | None = None,
) -> bool | None:
    """Probe one slide (and its related chart XMLs) for uneditable constructs (SmartArt/OLE/3D charts).

    Prefers exact ZIP slide_part lookup to avoid hidden-slide index shift; falls back to
    presentation.xml sldIdLst indexing when slide_part is not supplied.
    Returns True/False on a decisive probe, None when verification is impossible.
    """
    if not pptx_path:
        return None
    try:
        with zipfile.ZipFile(str(pptx_path), "r") as zf:
            names = set(zf.namelist())
            target_part: str | None = None
            if slide_part:
                norm_part = str(slide_part).lstrip("/")
                if norm_part in names:
                    target_part = norm_part
                else:
                    return None
            else:
                target_part = _resolve_slide_part_by_number(zf, slide_number)
                if not target_part or target_part not in names:
                    return None

            slide_xml = zf.read(target_part).decode("utf-8", errors="ignore").lower()
            for marker in _UNEDITABLE_XML_MARKERS:
                if marker in slide_xml:
                    return False

            rels_part = _resolve_rels_part(target_part)
            if rels_part in names:
                rels_root = parse_xml_safe(zf.read(rels_part))
                for rel in rels_root:
                    rtype = str(rel.attrib.get("Type") or "").lower()
                    target = str(rel.attrib.get("Target") or "")
                    if not target:
                        continue
                    if "diagram" in rtype:
                        return False
                    if "chart" in rtype:
                        chart_part = _resolve_target_part(target_part, target)
                        if chart_part in names:
                            chart_xml = zf.read(chart_part).decode("utf-8", errors="ignore").lower()
                            for cm in _UNEDITABLE_CHART_MARKERS:
                                if cm in chart_xml:
                                    return False
    except Exception:
        return None
    return True


def materialize_variants(
    s2_catalog: dict[str, Any],
    s3_spec: dict[str, Any],
    sanitized_assets: dict[str, Any],
    out_dir: Path | str,
) -> dict[str, Any]:
    """Assign Track A/B per variant, verify editability, and write track_manifest.json."""
    out_root = Path(out_dir)
    out_root.mkdir(parents=True, exist_ok=True)

    modes_by_id = {
        str(m["expression_id"]): m for m in s2_catalog.get("expression_modes", [])
    }
    checklist = s3_spec.get("cleaning_checklist", {})
    svg_by_variant = {
        str(item["variant_id"]): str(item["svg_path"])
        for item in sanitized_assets.get("representative_svgs", [])
        if isinstance(item, dict) and "variant_id" in item and "svg_path" in item
    }
    sanitized_pptx = sanitized_assets.get("sanitized_pptx")
    clean_template_path = sanitized_assets.get("clean_template_path")
    has_editable_backing = bool(
        (sanitized_pptx and Path(sanitized_pptx).is_file())
        or (clean_template_path and Path(clean_template_path).is_file())
    )

    variants_out: list[dict[str, Any]] = []
    track_a_count = 0
    track_b_count = 0

    backing_pptx: str | None = None
    for cand in (sanitized_pptx, clean_template_path):
        if cand and Path(cand).is_file():
            backing_pptx = str(cand)
            break

    for pos, variant in enumerate(s2_catalog.get("selected_variants", [])):
        vid = str(variant["variant_id"])
        eid = str(variant["expression_id"])
        mode = modes_by_id.get(eid, {})
        features = mode.get("expression_features", {})
        c_entry = checklist.get(vid, {})

        track, reason = _classify_variant_track(variant, features, c_entry)
        svg_path = svg_by_variant.get(vid, "")

        probe: bool | None = None
        if track == "A":
            try:
                source_page_number = int(variant.get("page_number"))
            except (TypeError, ValueError):
                source_page_number = pos + 1
            slide_part_val = variant.get("slide_part")
            if isinstance(slide_part_val, str) and slide_part_val.strip():
                probe = _shape_level_editable(
                    backing_pptx, source_page_number, slide_part=slide_part_val.strip()
                )
            else:
                probe = _shape_level_editable(backing_pptx, source_page_number)
            if probe is False:
                track = "B"
                reason = f"shape_level_uneditable:{reason}"
            elif probe is True:
                reason = f"{reason}+shape_level_verified"
            else:
                reason = f"{reason}+shape_level_unverified"

        if track == "A":
            if sanitized_assets and not has_editable_backing and not svg_path:
                raise EngineError(
                    "TRACK_PROMOTION_FAILED",
                    f"Track A variant '{vid}' lacks editable PPTX/shell backing.",
                    {"variant_id": vid, "expression_id": eid},
                )
            editability_verified = probe is True
            track_a_count += 1
        else:
            editability_verified = False
            track_b_count += 1

        variants_out.append(
            {
                "variant_id": vid,
                "expression_id": eid,
                "page_id": str(variant.get("page_id", "")),
                "track": track,
                "reference_only": track == "B",
                "editability_verified": editability_verified,
                "classification_reason": reason,
                "svg_path": svg_path,
            }
        )

    manifest: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "s3_sha256": str(s3_spec.get("s3_sha256", "")),
        "variants": variants_out,
        "track_a_count": track_a_count,
        "track_b_count": track_b_count,
    }
    validate_document("track_manifest", manifest, error_code="TRACK_PROMOTION_FAILED")
    atomic_write_json(out_root / "track_manifest.json", manifest)
    return manifest


def assert_editable_variant(
    track_manifest: dict[str, Any],
    expression_id: str,
    variant_id: str,
) -> dict[str, Any]:
    """Verify that (expression_id, variant_id) is Track A editable; raise REFERENCE_ONLY_VARIANT if Track B."""
    for entry in track_manifest.get("variants", []):
        if entry.get("expression_id") == expression_id and entry.get("variant_id") == variant_id:
            if entry.get("track") == "B" or not entry.get("editability_verified", False):
                if entry.get("track") == "A":
                    message = (
                        f"Variant '{variant_id}' (expression '{expression_id}') is Track A but shape-level "
                        "editability was NOT verified and cannot be compiled."
                    )
                else:
                    message = (
                        f"Variant '{variant_id}' (expression '{expression_id}') is Track B reference-only "
                        "and cannot be compiled."
                    )
                raise EngineError(
                    "REFERENCE_ONLY_VARIANT",
                    message,
                    {
                        "expression_id": expression_id,
                        "variant_id": variant_id,
                        "track": entry.get("track"),
                        "editability_verified": bool(entry.get("editability_verified", False)),
                    },
                )
            return entry

    raise EngineError(
        "INVALID_EXPRESSION_BINDING",
        f"Variant '{variant_id}' for expression '{expression_id}' not found in track_manifest.",
        {"expression_id": expression_id, "variant_id": variant_id},
    )
