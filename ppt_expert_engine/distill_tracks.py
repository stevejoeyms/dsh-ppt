"""V6 S4 Dual-Track A (editable native) / B (reference-only SVG) materialization and guard."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .distill_schemas import SCHEMA_VERSION, validate_document
from .errors import EngineError
from .security import atomic_write_json

_UNEDITABLE_RISKS = frozenset({"uneditable_vector", "3d_chart", "smartart"})
_RASTER_DOMINANT_CARRIERS = frozenset({"image"})
_REVIEWABLE_STRUCTURE_RISKS = frozenset({"complex_group"})


def _classify_variant_track(
    variant: dict[str, Any],
    mode_features: dict[str, Any],
    checklist_entry: dict[str, Any],
) -> tuple[str, str]:
    """Return (track, reason) for a variant: 'A' (editable) or 'B' (reference_only).

    Track B is reserved for genuinely uneditable carriers (raster-dominant pages,
    3D charts, SmartArt, uneditable vectors). Connector/group-heavy native DrawingML
    diagrams are structurally abstractable and stay Track A candidates.
    """
    if variant.get("force_track") in ("A", "B"):
        t = str(variant["force_track"])
        return t, "explicit_override"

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

    for variant in s2_catalog.get("selected_variants", []):
        vid = str(variant["variant_id"])
        eid = str(variant["expression_id"])
        mode = modes_by_id.get(eid, {})
        features = mode.get("expression_features", {})
        c_entry = checklist.get(vid, {})

        track, reason = _classify_variant_track(variant, features, c_entry)
        svg_path = svg_by_variant.get(vid, "")

        if track == "A":
            if sanitized_assets and not has_editable_backing and not svg_path:
                raise EngineError(
                    "TRACK_PROMOTION_FAILED",
                    f"Track A variant '{vid}' lacks editable PPTX/shell backing.",
                    {"variant_id": vid, "expression_id": eid},
                )
            editability_verified = True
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
                raise EngineError(
                    "REFERENCE_ONLY_VARIANT",
                    f"Variant '{variant_id}' (expression '{expression_id}') is Track B reference-only and cannot be compiled.",
                    {"expression_id": expression_id, "variant_id": variant_id, "track": entry.get("track")},
                )
            return entry

    raise EngineError(
        "INVALID_EXPRESSION_BINDING",
        f"Variant '{variant_id}' for expression '{expression_id}' not found in track_manifest.",
        {"expression_id": expression_id, "variant_id": variant_id},
    )
