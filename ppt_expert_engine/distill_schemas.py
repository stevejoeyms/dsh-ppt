"""Centralized JSON schema validation and NaN/Inf rejection for V6 distillation artifacts."""

from __future__ import annotations

import json
import math
from typing import Any

from .errors import EngineError

SUPPORTED_SCHEMA_VERSIONS = frozenset({"1.0", "6.0"})
SCHEMA_VERSION = "1.0"

KNOWN_DOCUMENT_KINDS = frozenset(
    {
        "s0_preflight",
        "page_index",
        "s1_triage",
        "s2_catalog",
        "distill_report",
        "job_state",
        "s3_semantic_spec",
        "s4_cleaning",
        "s5_theme_check",
        "s6_review",
        "track_manifest",
        "theme_derivation",
        "template_assets_manifest",
    }
)


def _reject_non_finite_constant(val: str) -> Any:
    raise EngineError("INVALID_JSON", f"Non-finite JSON constant is forbidden: {val}")


def assert_finite_json(value: Any, path: str = "$") -> None:
    """Recursively verify that no NaN or Infinity floats exist in a JSON-like structure."""
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            raise EngineError(
                "INVALID_JSON",
                f"Non-finite float value {value!r} is forbidden at {path}.",
                {"path": path},
            )
        return
    if isinstance(value, dict):
        for k, v in value.items():
            assert_finite_json(v, f"{path}.{k}")
        return
    if isinstance(value, (list, tuple)):
        for idx, item in enumerate(value):
            assert_finite_json(item, f"{path}[{idx}]")
        return


def safe_json_loads(raw: str, *, error_code: str = "CHECKPOINT_CORRUPT") -> Any:
    """Parse JSON strictly, rejecting NaN/Infinity and malformed payloads."""
    try:
        data = json.loads(raw, parse_constant=_reject_non_finite_constant)
    except EngineError:
        raise
    except Exception as exc:
        raise EngineError(error_code, f"Malformed JSON payload: {exc}") from exc
    assert_finite_json(data)
    return data


def safe_json_dumps(data: Any, *, indent: int | None = 2) -> str:
    """Serialize JSON strictly with allow_nan=False."""
    assert_finite_json(data)
    try:
        text = json.dumps(data, indent=indent, ensure_ascii=False, allow_nan=False)
    except (TypeError, ValueError) as exc:
        raise EngineError("INVALID_JSON", f"Unserializable JSON payload: {exc}") from exc
    return text + ("\n" if indent is not None else "")


def _require_dict(data: Any, kind: str, error_code: str) -> dict[str, Any]:
    if not isinstance(data, dict):
        raise EngineError(error_code, f"{kind} must be a JSON object, got {type(data).__name__}.")
    return data


def _require_fields(
    doc: dict[str, Any],
    kind: str,
    specs: dict[str, type | tuple[type, ...]],
    error_code: str,
) -> None:
    for field, expected_type in specs.items():
        if field not in doc:
            raise EngineError(
                error_code,
                f"{kind} missing required field '{field}'.",
                {"kind": kind, "missing_field": field},
            )
        val = doc[field]
        # bool is a subclass of int in Python; guard against bool passing an int check.
        if expected_type is int and isinstance(val, bool):
            raise EngineError(
                error_code,
                f"{kind}.{field} must be int, got bool.",
                {"kind": kind, "field": field},
            )
        if not isinstance(val, expected_type):
            raise EngineError(
                error_code,
                f"{kind}.{field} has invalid type {type(val).__name__}.",
                {"kind": kind, "field": field},
            )


def _check_schema_version(doc: dict[str, Any], kind: str, error_code: str) -> None:
    sv = doc.get("schema_version")
    if not isinstance(sv, str) or not sv.strip():
        raise EngineError(
            error_code,
            f"{kind} missing valid 'schema_version'.",
            {"kind": kind},
        )
    if sv not in SUPPORTED_SCHEMA_VERSIONS:
        raise EngineError(
            "UNSUPPORTED_SCHEMA_VERSION",
            f"Unsupported schema_version {sv!r} for {kind}.",
            {"kind": kind, "schema_version": sv},
        )


def _check_optional_assist_fields(doc: dict[str, Any], kind: str, error_code: str) -> None:
    if "assist_status" in doc:
        st = doc["assist_status"]
        if st not in ("disabled", "active", "degraded"):
            raise EngineError(error_code, f"{kind}.assist_status invalid: {st!r}")
    if "llm_call_count" in doc:
        cnt = doc["llm_call_count"]
        if isinstance(cnt, bool) or not isinstance(cnt, int) or cnt < 0:
            raise EngineError(error_code, f"{kind}.llm_call_count must be non-negative int, got {cnt!r}.")


def validate_document(kind: str, data: Any, *, error_code: str = "CHECKPOINT_CORRUPT") -> dict[str, Any]:
    """Validate a V6 distillation JSON document against its canonical schema."""
    if kind not in KNOWN_DOCUMENT_KINDS:
        raise EngineError(
            error_code,
            f"Unknown distillation document kind: {kind!r}",
            {"kind": kind},
        )

    assert_finite_json(data)
    doc = _require_dict(data, kind, error_code)
    _check_schema_version(doc, kind, error_code)

    if kind == "s0_preflight":
        _require_fields(
            doc,
            kind,
            {
                "entry": str,
                "source_sha256": str,
                "file_size_bytes": int,
                "slide_count": int,
                "master_count": int,
                "raw_layout_count": int,
                "vendor_verified": bool,
            },
            error_code,
        )
        if doc["entry"] not in ("standard", "case-deck"):
            raise EngineError(error_code, f"s0_preflight.entry invalid: {doc['entry']!r}")
        if not doc["source_sha256"].strip():
            raise EngineError(error_code, "s0_preflight.source_sha256 must be non-empty.")

    elif kind == "page_index":
        _require_fields(
            doc,
            kind,
            {
                "source_sha256": str,
                "slide_count": int,
                "visible_count": int,
                "hidden_count": int,
                "pages": list,
            },
            error_code,
        )
        for idx, page in enumerate(doc["pages"]):
            if not isinstance(page, dict):
                raise EngineError(error_code, f"page_index.pages[{idx}] must be an object.")
            _require_fields(
                page,
                f"page_index.pages[{idx}]",
                {
                    "page_id": str,
                    "page_number": int,
                    "slide_part": str,
                    "hidden": bool,
                    "shape_counts": dict,
                    "objects": list,
                    "geometry_signature": str,
                    "content_fingerprint": str,
                    "risk_flags": list,
                },
                error_code,
            )

    elif kind == "s1_triage":
        _require_fields(
            doc,
            kind,
            {
                "policy": str,
                "entry": str,
                "path": str,
                "metrics": dict,
                "full_import_allowed": bool,
                "full_source_render_allowed": bool,
                "visible_count": int,
                "hidden_count": int,
            },
            error_code,
        )
        if doc["path"] not in ("A", "B", "C"):
            raise EngineError(error_code, f"s1_triage.path invalid: {doc['path']!r}")
        _require_fields(
            doc["metrics"],
            "s1_triage.metrics",
            {"P": (int, float), "L": (int, float), "F": (int, float)},
            error_code,
        )

    elif kind == "s2_catalog":
        _require_fields(
            doc,
            kind,
            {
                "source_slide_count": int,
                "hidden_count": int,
                "excluded_visible_count": int,
                "assigned_visible_count": int,
                "expression_modes": list,
                "selected_variants": list,
                "selected_variant_count": int,
                "coverage_ratio": (int, float),
                "warnings": list,
            },
            error_code,
        )

    elif kind == "distill_report":
        _require_fields(
            doc,
            kind,
            {
                "alias": str,
                "analysis_only": bool,
                "source_slide_count": int,
            },
            error_code,
        )

    elif kind == "job_state":
        _require_fields(
            doc,
            kind,
            {
                "job_id": str,
                "alias": str,
                "entry": str,
                "mode": str,
                "source_sha256": str,
                "status": str,
                "stages": dict,
            },
            error_code,
        )

    elif kind == "s3_semantic_spec":
        _require_fields(
            doc,
            kind,
            {
                "layout_usage_guide": dict,
                "design_language_card": dict,
                "cleaning_checklist": dict,
                "s3_sha256": str,
            },
            error_code,
        )
        if not doc["s3_sha256"].strip():
            raise EngineError(error_code, "s3_semantic_spec.s3_sha256 must be non-empty.")
        _require_fields(
            doc["design_language_card"],
            "s3_semantic_spec.design_language_card",
            {
                "canvas_aspect": str,
                "typography_hierarchy": dict,
                "color_discipline": dict,
                "layout_rhythm": dict,
                "hard_taboos": list,
                "soft_recommendations": list,
            },
            error_code,
        )
        for eid, guide in doc["layout_usage_guide"].items():
            if not isinstance(guide, dict):
                raise EngineError(error_code, f"s3_semantic_spec.layout_usage_guide[{eid}] must be an object.")
            _require_fields(
                guide,
                f"s3_semantic_spec.layout_usage_guide[{eid}]",
                {
                    "when_to_use": str,
                    "max_bullets": int,
                    "max_chars_per_slot": dict,
                    "slot_roles": list,
                    "forbidden_uses": list,
                },
                error_code,
            )

    elif kind == "s4_cleaning":
        _require_fields(
            doc,
            kind,
            {
                "path": str,
                "clean_template_path": str,
                "clean_template_slide_count": int,
                "sanitized_variant_count": int,
                "sweep_passed": bool,
                "representative_svgs": list,
            },
            error_code,
        )
        if doc["path"] not in ("A", "B", "C"):
            raise EngineError(error_code, f"s4_cleaning.path invalid: {doc['path']!r}")
        if doc["clean_template_slide_count"] != 0:
            raise EngineError(
                error_code,
                f"s4_cleaning.clean_template_slide_count must be 0, got {doc['clean_template_slide_count']}.",
            )

    elif kind == "s5_theme_check":
        _require_fields(
            doc,
            kind,
            {
                "passed": bool,
                "color_slots": dict,
                "wcag_checks": list,
                "trials": list,
                "red_flags": list,
                "warnings": list,
            },
            error_code,
        )

    elif kind == "s6_review":
        _require_fields(
            doc,
            kind,
            {
                "alias": str,
                "revision": str,
                "status": str,
                "red_flags": list,
                "warnings": list,
                "preview_pptx_path": str,
                "health_png_path": str,
            },
            error_code,
        )

    elif kind == "track_manifest":
        _require_fields(
            doc,
            kind,
            {
                "variants": list,
                "track_a_count": int,
                "track_b_count": int,
            },
            error_code,
        )
        for idx, item in enumerate(doc["variants"]):
            if not isinstance(item, dict):
                raise EngineError(error_code, f"track_manifest.variants[{idx}] must be an object.")
            _require_fields(
                item,
                f"track_manifest.variants[{idx}]",
                {
                    "variant_id": str,
                    "expression_id": str,
                    "track": str,
                    "editability_verified": bool,
                },
                error_code,
            )
            if item["track"] not in ("A", "B"):
                raise EngineError(error_code, f"track_manifest.variants[{idx}].track invalid: {item['track']!r}")

    elif kind == "theme_derivation":
        _require_fields(
            doc,
            kind,
            {
                "alias": str,
                "theme_name": str,
                "base_revision": str,
                "status": str,
                "tokens_hash": str,
                "geometry_hash": str,
                "effective_theme_hash": str,
                "confirmed": bool,
            },
            error_code,
        )

    elif kind == "template_assets_manifest":
        _require_fields(
            doc,
            kind,
            {
                "alias": str,
                "revision": str,
                "clean_template_sha256": str,
                "assets": dict,
            },
            error_code,
        )

    _check_optional_assist_fields(doc, kind, error_code)
    return doc
