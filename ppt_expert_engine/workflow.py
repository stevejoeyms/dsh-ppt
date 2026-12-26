"""Run state machine, single confirmation gate, and idempotent contract persistence."""

from __future__ import annotations

import contextlib
import hashlib
import json
import math
import os
import re
import threading
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterator

import yaml

try:
    import fcntl
except ImportError:  # pragma: no cover - Windows fallback
    fcntl = None  # type: ignore[assignment]
try:
    import msvcrt
except ImportError:  # pragma: no cover - POSIX
    msvcrt = None  # type: ignore[assignment]

from .contracts import compose_contract
from .deck_context import (
    DEFAULT_MAX_CONTEXT_TOKENS,
    build_slide_deck_context,
    compute_slide_context_sha256,
)
from .distill_tracks import assert_editable_variant
from .errors import EngineError
from .facts import (
    canonical_fact_base_sha256,
    check_banned_wording,
    get_fact_base_status,
    verify_plan_facts,
)
from .semantic_bindings import fact_known_fields
from .run_state import (
    _ID_RE,
    _validate_id,
    invalidate_build_state,
    invalidate_downstream_artifacts,
    load_run_state,
    run_dir_for,
    run_lock,
    save_run_state,
)
from .template_assets import load_bundle_snapshot, snapshot_bundle, verify_bundle
from .template_registry import resolve_template_dir
from .vendor import run_ppt_master_script
from .security import (
    atomic_write_json,
    atomic_write_text,
    canonical_sha256,
    file_sha256,
    parse_xml_safe,
    project_root,
    resolve_contained_path,
    resolve_writable_workspace_path,
)


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


# file_sha256 is defined in security.py and re-exported here for backwards compatibility.


def canonical_plan_sha256(plan_doc: dict[str, Any]) -> str:
    body = {k: v for k, v in plan_doc.items() if k != "confirmed_at"}
    return canonical_sha256(body)


def slide_svg_sort_key(path: Path) -> tuple[int, str]:
    """Numeric sort key for slide_10.svg / slide_100.svg etc."""
    m = re.search(r"(\d+)", path.stem)
    return (int(m.group(1)) if m else 10**9, path.name)


_DATA_PATTERN_PREFIXES = {"P02", "P05", "P06", "P07", "P08", "P09", "P10"}
_QUANT_VISUAL_CARRIERS = {"chart", "table", "matrix"}
_V2_REQUIRED_SLIDE_FIELDS = (
    "slide_id",
    "title",
    "pattern_id",
    "core_message",
    "audience_move",
    "relationships",
    "composition",
    "visual_carrier",
)


def _load_valid_pattern_ids() -> set[str]:
    patterns_path = project_root() / "presets" / "slide_patterns.yaml"
    doc = yaml.safe_load(patterns_path.read_text(encoding="utf-8")) or {}
    return {
        str(p["id"]).strip()
        for p in doc.get("patterns", [])
        if isinstance(p, dict) and isinstance(p.get("id"), str) and p["id"].strip()
    }


def _require_nonempty_str(obj: dict[str, Any], field: str, context: str) -> str:
    val = obj.get(field)
    if not isinstance(val, str) or not val.strip():
        raise EngineError("INVALID_PLAN", f"{context} requires non-empty string '{field}'.")
    return val.strip()


def validate_storyline_plan(plan_data: Any) -> list[dict[str, Any]]:
    if not isinstance(plan_data, dict):
        raise EngineError("INVALID_PLAN", "Plan must be a JSON object.")

    schema_version = plan_data.get("plan_schema_version", "2.0")
    if schema_version not in ("1.0", "2.0"):
        raise EngineError("INVALID_PLAN", f"Unsupported plan_schema_version: {schema_version!r}")
    is_v2 = schema_version == "2.0"

    oos = plan_data.get("out_of_scope")
    if is_v2:
        valid_oos = (isinstance(oos, str) and bool(oos.strip())) or (
            isinstance(oos, list) and any(isinstance(x, str) and x.strip() for x in oos)
        )
    else:
        valid_oos = isinstance(oos, list) and any(isinstance(x, str) and x.strip() for x in oos)
    if not valid_oos:
        raise EngineError("INVALID_PLAN", "storyline_plan must include non-empty out_of_scope items.")

    slides = plan_data.get("slides")
    if not isinstance(slides, list) or len(slides) == 0:
        raise EngineError("INVALID_PLAN", "storyline_plan must include at least one slide.")

    valid_patterns = _load_valid_pattern_ids() if is_v2 else set()
    seen_ids: set[str] = set()
    seen_seqs: list[int] = []
    seen_facts: dict[str, tuple[float, str, str]] = {}

    for idx, sl in enumerate(slides):
        if not isinstance(sl, dict) or not sl.get("slide_id") or not sl.get("title"):
            raise EngineError("INVALID_PLAN", f"Slide entry #{idx} requires slide_id and title.")
        sid = _validate_id(str(sl["slide_id"]), "slide_id")
        if sid in seen_ids:
            raise EngineError("INVALID_PLAN", f"Duplicate slide_id in plan: {sid}")
        seen_ids.add(sid)

        if is_v2 or "seq" in sl:
            seq = sl.get("seq")
            if not isinstance(seq, int) or isinstance(seq, bool) or seq < 1:
                raise EngineError("INVALID_PLAN", f"Slide '{sid}' seq must be a positive integer.")
            seen_seqs.append(seq)

        if is_v2:
            for req_f in _V2_REQUIRED_SLIDE_FIELDS:
                _require_nonempty_str(sl, req_f, f"Slide '{sid}'")
            pid = sl["pattern_id"].strip()
            if pid not in valid_patterns:
                raise EngineError(
                    "INVALID_PLAN",
                    f"Slide '{sid}' has unknown pattern_id {pid!r}; must be one of {sorted(valid_patterns)}.",
                )
            vc = sl["visual_carrier"].strip()
            pat_prefix = pid.split("_", 1)[0]
            requires_evidence = (
                pat_prefix in _DATA_PATTERN_PREFIXES
                or pid in _DATA_PATTERN_PREFIXES
                or vc in _QUANT_VISUAL_CARRIERS
            )
        else:
            requires_evidence = False
            vc = str(sl.get("visual_carrier") or "").strip()
            pid = str(sl.get("pattern_id") or "").strip()

        # Quantitative evidence chain validation (mandatory for v2 data/comparison/matrix slides, or when declared)
        is_quant = requires_evidence or any(k in sl for k in ("data_class", "fact_ids", "evidence_refs"))
        if is_quant:
            ev_refs = sl.get("evidence_refs")
            if not isinstance(ev_refs, list) or len(ev_refs) == 0:
                raise EngineError(
                    "INVALID_PLAN",
                    f"Quantitative slide '{sid}' requires non-empty evidence_refs.",
                )
            ref_fact_ids: set[str] = set()
            for ridx, ref in enumerate(ev_refs):
                if not isinstance(ref, dict):
                    raise EngineError("INVALID_PLAN", f"Slide '{sid}' evidence_refs[{ridx}] must be an object.")
                for req_f in ("fact_id", "source_ref", "period"):
                    if not isinstance(ref.get(req_f), str) or not ref[req_f].strip():
                        raise EngineError(
                            "INVALID_PLAN",
                            f"Slide '{sid}' evidence_refs[{ridx}] missing required '{req_f}'.",
                        )
                fid = ref["fact_id"].strip()
                ref_kind = str(
                    ref.get("kind")
                    or ("qualitative" if ref.get("wording") is not None and ref.get("value") is None else "quantitative")
                ).strip()
                ref_fact_ids.add(fid)
                if ref_kind != "qualitative":
                    if not isinstance(ref.get("unit"), str) or not ref["unit"].strip():
                        raise EngineError(
                            "INVALID_PLAN",
                            f"Slide '{sid}' evidence_refs[{ridx}] missing required 'unit'.",
                        )
                    val = ref.get("value")
                    if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(float(val)):
                        raise EngineError(
                            "INVALID_PLAN",
                            f"Slide '{sid}' evidence_refs[{ridx}] value must be a finite number.",
                        )
                    fval = float(val)
                    funit = ref["unit"].strip()
                    fperiod = ref["period"].strip()
                    if fid in seen_facts:
                        prev_val, prev_unit, prev_period = seen_facts[fid]
                        if abs(prev_val - fval) > 1e-6 or prev_unit != funit:
                            raise EngineError(
                                "INVALID_PLAN",
                                f"Cross-slide fact_id '{fid}' conflict on slide '{sid}': "
                                f"({fval} {funit}) != ({prev_val} {prev_unit}).",
                            )
                    else:
                        seen_facts[fid] = (fval, funit, fperiod)
            declared_fids = sl.get("fact_ids")
            if declared_fids is not None:
                if not isinstance(declared_fids, list) or any(
                    not isinstance(x, str) or x.strip() not in ref_fact_ids for x in declared_fids
                ):
                    raise EngineError(
                        "INVALID_PLAN",
                        f"Slide '{sid}' fact_ids must all be backed by evidence_refs.",
                    )

        # Matrix / Native Table Axis-Before-Grid validation
        native_tables = sl.get("native_tables")
        has_tables = isinstance(native_tables, list) and len(native_tables) > 0
        needs_axes = (
            pid in {"P04_option_matrix", "P06_comparison_matrix"}
            or (is_v2 and vc == "table")
            or has_tables
        )
        if needs_axes:
            axis_fields = ("row_axis", "column_axis", "claim_served", "row_granularity")
            slide_has_all = all(isinstance(sl.get(k), str) and sl[k].strip() for k in axis_fields)
            if has_tables and not slide_has_all:
                for tidx, tbl in enumerate(native_tables):
                    if not isinstance(tbl, dict) or not all(
                        isinstance(tbl.get(k), str) and tbl[k].strip() for k in axis_fields
                    ):
                        raise EngineError(
                            "INVALID_PLAN",
                            f"Slide '{sid}' native_tables[{tidx}] requires {', '.join(axis_fields)}.",
                        )
            elif not slide_has_all:
                missing = [k for k in axis_fields if not isinstance(sl.get(k), str) or not sl[k].strip()]
                raise EngineError(
                    "INVALID_PLAN",
                    f"Matrix/table slide '{sid}' missing axis contract fields: {', '.join(missing)}.",
                )

    if is_v2 and sorted(seen_seqs) != list(range(1, len(slides) + 1)):
        raise EngineError(
            "INVALID_PLAN",
            f"Slide seq values must be contiguous starting at 1 with no duplicates or gaps; got {seen_seqs}.",
        )
    return slides


validate_plan_schema = validate_storyline_plan


def _load_review_dir_json(path: Path, code: str, label: str) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError(code, f"Corrupt or unreadable {label} at {path}: {exc}") from exc
    if not isinstance(data, dict):
        raise EngineError(code, f"{label} at {path} must be a JSON object.")
    return data


def get_run_details(workspace_root: str | Path, run_id: str) -> dict[str, Any]:
    """Read-only run state, artifact summary, immutable history, and delivery_decision."""
    from .delivery import evaluate_delivery_gate
    from .review import load_review_history

    rdir = run_dir_for(workspace_root, run_id, create=False)
    state = load_run_state(rdir)
    out: dict[str, Any] = {"ok": True, **state}
    for key, fname in (
        ("storyline_plan", "storyline_plan.json"),
        ("build_manifest", "build_manifest.json"),
        ("qa_report", "qa_report.json"),
        ("render_report", "render_report.json"),
        ("review_report", "review_report.json"),
        ("review_patch_request", "review_patch_request.json"),
    ):
        fpath = rdir / fname
        if fpath.is_file():
            out[key] = _load_review_dir_json(fpath, "INVALID_JSON", fname)

    reviews = load_review_history(rdir)
    renders: list[dict[str, Any]] = []
    renders_dir = rdir / ".review" / "renders"
    if renders_dir.is_dir():
        for rfile in sorted(renders_dir.glob("*/render_report.json")):
            renders.append(_load_review_dir_json(rfile, "INVALID_RENDER_REPORT", rfile.name))

    patches: list[dict[str, Any]] = []
    patches_dir = rdir / ".review" / "patches"
    if patches_dir.is_dir():
        for pfile in sorted(patches_dir.glob("*/receipt.json")):
            patches.append(_load_review_dir_json(pfile, "INVALID_PATCH_SNAPSHOT", pfile.name))

    gate = evaluate_delivery_gate(workspace_root, run_id)
    bm = out.get("build_manifest")
    if isinstance(bm, dict):
        if "pptx_structure_mode" in bm:
            out["pptx_structure_mode"] = bm["pptx_structure_mode"]
        if "fallback_reason" in bm:
            out["fallback_reason"] = bm["fallback_reason"]
    out["history"] = {"renders": renders, "reviews": reviews, "patches": patches}
    out["delivery_decision"] = gate["delivery_decision"]
    out["evidence_milestone"] = gate["evidence_milestone"]
    out["delivery_gate"] = gate
    fb_status = get_fact_base_status(rdir)
    if fb_status is not None:
        out["fact_base_status"] = fb_status
    return out


get_run_state = get_run_details


def resolve_active_slides(rdir: Path, state: dict[str, Any], plan_doc: dict[str, Any]) -> list[tuple[str, Path]]:
    """Return ordered [(slide_id, svg_path)] for the currently authoritative revision."""
    ordered_plan = sorted(
        plan_doc.get("slides", []),
        key=lambda s: (s.get("seq", 10**9), slide_svg_sort_key(Path(str(s["slide_id"])))),
    )
    mode = state.get("authoritative_mode", "svg_authored")
    if mode == "pptx_roundtrip":
        rt_dir_raw = state.get("active_roundtrip_dir")
        if not rt_dir_raw:
            raise EngineError("BUILD_FAILED", "Active roundtrip directory is missing from run_state.json.")
        rt_dir = resolve_contained_path(rt_dir_raw, [rdir])
        authoring_dir = rt_dir / "authoring-svg-flat"
        if not authoring_dir.is_dir():
            raise EngineError("BUILD_FAILED", f"Missing roundtrip authoring directory: {authoring_dir}")
        rt_svgs = sorted(authoring_dir.glob("slide_*.svg"), key=slide_svg_sort_key)
        if len(rt_svgs) != len(ordered_plan):
            raise EngineError(
                "BUILD_FAILED",
                f"Roundtrip slide count ({len(rt_svgs)}) != confirmed plan count ({len(ordered_plan)}).",
            )
        return [(sl["slide_id"], svg_p) for sl, svg_p in zip(ordered_plan, rt_svgs)]

    pairs: list[tuple[str, Path]] = []
    for sl in ordered_plan:
        sid = sl["slide_id"]
        svg_p = rdir / "pages" / sid / "slide.svg"
        if not svg_p.is_file():
            raise EngineError("BUILD_FAILED", f"Missing compiled slide SVG for '{sid}': {svg_p}")
        pairs.append((sid, svg_p))
    return pairs


def verify_contract_integrity(rdir: Path) -> dict[str, Any]:
    """Recompute design_contract.json canonical SHA-256 and assert no drift."""
    state = load_run_state(rdir)
    cpath = rdir / "design_contract.json"
    if not cpath.exists():
        raise EngineError("CONTRACT_DRIFT", "design_contract.json is missing.")
    contract = json.loads(cpath.read_text(encoding="utf-8"))
    stored_sha = contract.get("contract_sha256")
    body = {k: v for k, v in contract.items() if k != "contract_sha256"}
    recomputed = canonical_sha256(body)
    if stored_sha != recomputed or state.get("contract_sha256") != recomputed:
        raise EngineError(
            "CONTRACT_DRIFT",
            "design_contract.json checksum mismatch against run_state.json.",
            {
                "expected": state.get("contract_sha256"),
                "stored": stored_sha,
                "recomputed": recomputed,
            },
        )
    return contract


def verify_v6_run_bundle(rdir: Path, contract: dict[str, Any]) -> Path | None:
    """Verify V6 template asset bundle snapshot against template_dir; return tdir for V6 runs, else None."""
    snap = load_bundle_snapshot(rdir)
    is_v6 = contract.get("template_version") == "v6" or snap is not None
    if not is_v6:
        return None
    tdir = resolve_template_dir(contract["template_alias"])
    if snap is None:
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            "Missing template_assets_manifest.json snapshot for V6 run.",
            {"run_dir": str(rdir)},
        )
    expected_contract_manifest = contract.get("template_assets_manifest")
    if isinstance(expected_contract_manifest, dict):
        if expected_contract_manifest.get("bundle_sha256") != snap.get("bundle_sha256"):
            raise EngineError(
                "TEMPLATE_ASSET_DRIFT",
                "Run template_assets_manifest.json snapshot does not match frozen contract.",
                {
                    "contract_bundle_sha256": expected_contract_manifest.get("bundle_sha256"),
                    "snapshot_bundle_sha256": snap.get("bundle_sha256"),
                },
            )
    verify_bundle(tdir, snap)
    return tdir


def _validate_and_enrich_v6_plan(
    plan_data: dict[str, Any],
    tdir: Path,
    contract: dict[str, Any],
) -> dict[str, Any]:
    """Layer 2 hard binding: validate expression_id/variant_id, block semantic overrides, inject guide & card."""
    s3_spec = json.loads((tdir / "s3_semantic_spec.json").read_text(encoding="utf-8"))
    track_manifest = json.loads((tdir / "track_manifest.json").read_text(encoding="utf-8"))
    s2_path = tdir / "s2_catalog.json"
    s2_catalog = json.loads(s2_path.read_text(encoding="utf-8")) if s2_path.is_file() else {}

    guide_map: dict[str, Any] = dict(s3_spec.get("layout_usage_guide") or contract.get("layout_usage_guide") or {})
    design_card: dict[str, Any] = dict(s3_spec.get("design_language_card") or contract.get("design_language_card") or {})

    valid_eids: set[str] = set(guide_map.keys())
    for m in s2_catalog.get("expression_modes", []):
        if isinstance(m, dict) and m.get("expression_id"):
            valid_eids.add(str(m["expression_id"]))

    variants_by_id: dict[str, str] = {}
    for v in s2_catalog.get("selected_variants", []):
        if isinstance(v, dict) and v.get("variant_id") and v.get("expression_id"):
            variants_by_id[str(v["variant_id"])] = str(v["expression_id"])
    for v in track_manifest.get("variants", []):
        if isinstance(v, dict) and v.get("variant_id") and v.get("expression_id"):
            variants_by_id[str(v["variant_id"])] = str(v["expression_id"])

    if (
        plan_data.get("override_semantic_constraints")
        or plan_data.get("bypass_hard_taboos")
        or plan_data.get("ignore_taboos")
    ):
        raise EngineError(
            "SEMANTIC_BINDING_CONFLICT",
            "Plan attempts to override locked semantic constraints or hard_taboos.",
        )
    if "design_language_card" in plan_data and plan_data["design_language_card"] != design_card:
        raise EngineError(
            "SEMANTIC_BINDING_CONFLICT",
            "Plan cannot override locked design_language_card.",
        )

    card_taboos = set(design_card.get("hard_taboos") or [])
    typo_card = design_card.get("typography_hierarchy") or {}
    color_card = design_card.get("color_discipline") or {}

    enriched_slides: list[dict[str, Any]] = []
    for sl in plan_data.get("slides", []):
        sid = str(sl["slide_id"])
        raw_eid = sl.get("expression_id")
        raw_vid = sl.get("variant_id")
        if not isinstance(raw_eid, str) or not raw_eid.strip() or not isinstance(raw_vid, str) or not raw_vid.strip():
            raise EngineError(
                "INVALID_EXPRESSION_BINDING",
                f"Slide '{sid}' must specify non-empty expression_id and variant_id for V6 template.",
                {"slide_id": sid},
            )
        eid = raw_eid.strip()
        vid = raw_vid.strip()
        if eid not in valid_eids:
            raise EngineError(
                "INVALID_EXPRESSION_BINDING",
                f"Slide '{sid}' references unknown expression_id {eid!r}.",
                {"slide_id": sid, "expression_id": eid},
            )
        if vid not in variants_by_id:
            raise EngineError(
                "INVALID_EXPRESSION_BINDING",
                f"Slide '{sid}' references unknown variant_id {vid!r}.",
                {"slide_id": sid, "expression_id": eid, "variant_id": vid},
            )
        if variants_by_id[vid] != eid:
            raise EngineError(
                "INVALID_EXPRESSION_BINDING",
                f"Slide '{sid}' variant_id {vid!r} belongs to expression_id {variants_by_id[vid]!r}, not {eid!r}.",
                {"slide_id": sid, "expression_id": eid, "variant_id": vid, "owner_expression_id": variants_by_id[vid]},
            )

        slide_guide = dict(guide_map.get(eid) or {})
        slide_forbidden = set(slide_guide.get("forbidden_uses") or []) | card_taboos

        if (
            sl.get("override_semantic_constraints")
            or sl.get("bypass_hard_taboos")
            or sl.get("ignore_taboos")
            or ("layout_usage_guide" in sl and sl["layout_usage_guide"] != slide_guide)
        ):
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' attempts to override locked semantic constraints or layout_usage_guide.",
                {"slide_id": sid, "expression_id": eid},
            )

        vc_lower = str(sl.get("visual_carrier", "")).lower()
        ct_lower = str(sl.get("chart_type", "")).lower()
        if "no_3d_charts" in slide_forbidden and ("3d" in vc_lower or "3d" in ct_lower or sl.get("allow_3d_charts") is True):
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' violates hard_taboo 'no_3d_charts'.",
                {"slide_id": sid, "expression_id": eid},
            )
        if "no_unapproved_rgb" in slide_forbidden and sl.get("allow_unapproved_rgb") is True:
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' violates hard_taboo 'no_unapproved_rgb'.",
                {"slide_id": sid, "expression_id": eid},
            )
        if "no_raw_business_data" in slide_forbidden and sl.get("allow_raw_business_data") is True:
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' violates hard_taboo 'no_raw_business_data'.",
                {"slide_id": sid, "expression_id": eid},
            )
        req_taboos = set(str(x) for x in (sl.get("violate_taboos") or sl.get("forbidden_uses_requested") or []))
        if req_taboos & slide_forbidden:
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' violates locked taboos: {sorted(req_taboos & slide_forbidden)}.",
                {"slide_id": sid, "expression_id": eid},
            )
        if (
            isinstance(sl.get("max_bullets"), int)
            and not isinstance(sl.get("max_bullets"), bool)
            and slide_guide.get("max_bullets") is not None
            and sl["max_bullets"] > int(slide_guide["max_bullets"])
        ):
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' max_bullets ({sl['max_bullets']}) exceeds guide limit ({slide_guide['max_bullets']}).",
                {"slide_id": sid, "expression_id": eid},
            )
        if (
            isinstance(sl.get("title_min_pt"), (int, float))
            and not isinstance(sl.get("title_min_pt"), bool)
            and typo_card.get("title_min_pt") is not None
            and float(sl["title_min_pt"]) < float(typo_card["title_min_pt"])
        ):
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' title_min_pt ({sl['title_min_pt']}) violates design_language_card floor ({typo_card['title_min_pt']}).",
                {"slide_id": sid, "expression_id": eid},
            )
        if (
            isinstance(sl.get("body_min_pt"), (int, float))
            and not isinstance(sl.get("body_min_pt"), bool)
            and typo_card.get("body_min_pt") is not None
            and float(sl["body_min_pt"]) < float(typo_card["body_min_pt"])
        ):
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' body_min_pt ({sl['body_min_pt']}) violates design_language_card floor ({typo_card['body_min_pt']}).",
                {"slide_id": sid, "expression_id": eid},
            )
        if (
            isinstance(sl.get("wcag_body_min_ratio"), (int, float))
            and not isinstance(sl.get("wcag_body_min_ratio"), bool)
            and color_card.get("wcag_body_min_ratio") is not None
            and float(sl["wcag_body_min_ratio"]) < float(color_card["wcag_body_min_ratio"])
        ):
            raise EngineError(
                "SEMANTIC_BINDING_CONFLICT",
                f"Slide '{sid}' wcag_body_min_ratio violates design_language_card floor.",
                {"slide_id": sid, "expression_id": eid},
            )

        enriched_slides.append({**sl, "layout_usage_guide": slide_guide})

    return {
        **plan_data,
        "slides": enriched_slides,
        "layout_usage_guide": guide_map,
        "design_language_card": design_card,
    }


def _check_idempotency(
    state: dict[str, Any], op_name: str, caller_op_id: str | None, payload: Any
) -> dict[str, Any] | None:
    if not caller_op_id:
        return None
    receipts = state.setdefault("op_receipts", {})
    key = f"{op_name}:{caller_op_id}"
    if key not in receipts:
        return None
    rec = receipts[key]
    req_hash = canonical_sha256(payload)
    if rec.get("payload_hash") != req_hash:
        raise EngineError(
            "IDEMPOTENCY_CONFLICT",
            f"caller_op_id '{caller_op_id}' already used with a different payload.",
            {"op": op_name, "caller_op_id": caller_op_id},
        )
    return rec["result"]


def _record_idempotency(
    state: dict[str, Any], op_name: str, caller_op_id: str | None, payload: Any, result: dict[str, Any]
) -> None:
    if not caller_op_id:
        return
    receipts = state.setdefault("op_receipts", {})
    receipts[f"{op_name}:{caller_op_id}"] = {
        "payload_hash": canonical_sha256(payload),
        "result": result,
        "recorded_at": _utc_now(),
    }


def init_run(
    workspace_root: str | Path,
    run_id: str,
    template_alias: str = "corp-default",
    theme_id: str | None = None,
    preset_id: str = "consulting-async",
    override_path: str | Path | None = None,
    fact_gate: str = "required",
    brief_gate: str = "optional",
) -> dict[str, Any]:
    if fact_gate not in {"required", "legacy_exempt"}:
        raise EngineError("INVALID_ARGUMENTS", f"Invalid fact_gate: {fact_gate!r}")
    if brief_gate not in {"required", "optional"}:
        raise EngineError("INVALID_ARGUMENTS", f"Invalid brief_gate: {brief_gate!r}")
    rdir = run_dir_for(workspace_root, run_id, create=False)
    if (rdir / "run_state.json").exists():
        raise EngineError("RUN_EXISTS", f"Run '{run_id}' already exists.")

    contract_doc, fc, _, _ = compose_contract(
        template_alias=template_alias,
        theme_id=theme_id,
        preset_id=preset_id,
        override_path=override_path,
        workspace_root=workspace_root,
    )

    rdir = run_dir_for(workspace_root, run_id, create=True)
    rdir.mkdir(parents=True, exist_ok=True)
    (rdir / "pages").mkdir(exist_ok=True)
    (rdir / "exports").mkdir(exist_ok=True)
    contract_path = rdir / "design_contract.json"
    atomic_write_json(contract_path, contract_doc)
    fc = {**fc, "output_path": str(contract_path)}
    if fact_gate != "required":
        run_schema = "4.0"
    elif brief_gate == "required":
        run_schema = "7.1"
    else:
        run_schema = "5.0"
    v6_state_extra: dict[str, Any] = {}
    if contract_doc.get("template_version") == "v6" or contract_doc.get("template_assets_manifest"):
        tdir = resolve_template_dir(template_alias)
        snap = snapshot_bundle(tdir, rdir)
        if isinstance(contract_doc.get("template_assets_manifest"), dict):
            verify_bundle(tdir, contract_doc["template_assets_manifest"])
        v6_state_extra = {
            "template_version": "v6",
            "template_assets_bundle_sha256": snap["bundle_sha256"],
        }

    state = {
        "schema_version": "1.0",
        "run_schema": run_schema,
        "fact_gate": fact_gate,
        "brief_gate": brief_gate,
        "run_id": run_id,
        "stage": "frozen",
        "authoritative_mode": "svg_authored",
        "revision": 1,
        "rework_round": 0,
        "template_alias": template_alias,
        "preset_id": preset_id,
        "contract_sha256": fc["contract_sha256"],
        "tokens_hash": fc["tokens_hash"],
        "effective_theme_hash": fc["effective_theme_hash"],
        **v6_state_extra,
        "op_receipts": {},
        "updated_at": _utc_now(),
    }
    save_run_state(rdir, state)
    return {"ok": True, "run_id": run_id, "run_dir": str(rdir), "run_schema": run_schema, "fact_gate": fact_gate, **v6_state_extra, **fc}


_TITLE_ABSTRACT_SUFFIXES = ("机制", "范围", "类型", "变化", "思路", "边界", "分工", "问题", "流程")
_TITLE_ACTION_WORDS = (
    "提升", "优化", "构建", "打造", "推动", "落地", "实现", "支撑", "保障",
    "强化", "深化", "聚焦", "重构", "升级", "打通", "沉淀", "对齐", "验证",
    "评估", "设计", "压缩", "降低", "扩大", "统一", "拆分", "整合", "迁移",
)
_TITLE_RULES_VERSION = "v7.0"


def _title_style_warnings(
    plan_doc: dict[str, Any], overrides: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """5-rule deck title statistics (yellow gate at confirm-plan). Thresholds overridable via preset L2 profile."""
    ov = overrides if isinstance(overrides, dict) else {}
    titles = [
        (str(s.get("slide_id") or ""), str(s.get("title") or "").strip())
        for s in plan_doc.get("slides", [])
        if isinstance(s, dict)
    ]
    titles = [(sid, t) for sid, t in titles if t]
    n = len(titles)
    if n < int(ov.get("min_slides", 3)):
        return []

    max_chars = int(ov.get("short_title_max_chars", 9))
    max_ratio = float(ov.get("ratio_threshold", 1.0 / 3.0))
    max_questions = int(ov.get("max_question_titles", 2))
    warnings: list[dict[str, Any]] = []

    short = [sid for sid, t in titles if len(t) <= max_chars]
    if len(short) / n >= max_ratio:
        warnings.append(
            {
                "warning_id": "TITLE_STYLE_SHORT_RATIO",
                "message": f"{len(short)}/{n} titles are <= {max_chars} chars (ratio threshold {max_ratio:.2f}).",
                "slide_ids": short,
            }
        )

    split = [
        sid
        for sid, t in titles
        if len([p for p in t.replace(",", "，").split("，") if p.strip()]) == 2
    ]
    if len(split) / n > max_ratio:
        warnings.append(
            {
                "warning_id": "TITLE_STYLE_SPLIT_RATIO",
                "message": f"{len(split)}/{n} titles use the 'A，B' two-part pattern (must be <= {max_ratio:.2f}).",
                "slide_ids": split,
            }
        )

    questions = [sid for sid, t in titles if t.endswith(("？", "?"))]
    if len(questions) >= max_questions:
        warnings.append(
            {
                "warning_id": "TITLE_STYLE_QUESTION_COUNT",
                "message": f"{len(questions)} question-style titles (max {max_questions - 1}).",
                "slide_ids": questions,
            }
        )

    abstract = [sid for sid, t in titles if t.endswith(_TITLE_ABSTRACT_SUFFIXES)]
    if abstract:
        warnings.append(
            {
                "warning_id": "TITLE_STYLE_ABSTRACT_SUFFIX",
                "message": f"{len(abstract)} title(s) end with an abstract noun suffix ({'/'.join(_TITLE_ABSTRACT_SUFFIXES)}).",
                "slide_ids": abstract,
            }
        )

    no_action = [sid for sid, t in titles if not any(w in t for w in _TITLE_ACTION_WORDS)]
    if len(no_action) / n >= max_ratio:
        warnings.append(
            {
                "warning_id": "TITLE_STYLE_NO_ACTION",
                "message": f"{len(no_action)}/{n} titles contain no action verb (ratio threshold {max_ratio:.2f}).",
                "slide_ids": no_action,
            }
        )

    return warnings


def _resolve_title_style_acks(
    title_warnings: list[dict[str, Any]],
    ack_title_style: list[str] | None,
) -> list[str]:
    """Validate --ack-title-style ids against current warnings; fail-closed on unknown or unacked."""
    acked = sorted({a.strip() for a in (ack_title_style or []) if a.strip()})
    warning_ids = {w["warning_id"] for w in title_warnings}
    unknown_ack = [a for a in acked if a not in warning_ids]
    if unknown_ack:
        raise EngineError(
            "TITLE_STYLE_UNACKED",
            f"Unknown --ack-title-style warning id(s): {unknown_ack}; current warnings: {sorted(warning_ids)}.",
            {"unknown_ack_ids": unknown_ack, "title_style_warnings": title_warnings},
        )
    unacked = sorted(warning_ids - set(acked))
    if unacked:
        raise EngineError(
            "TITLE_STYLE_UNACKED",
            f"{len(unacked)} title style warning(s) require explicit ack via --ack-title-style: {unacked}.",
            {"title_style_warnings": title_warnings, "required_ack_ids": unacked},
        )
    return acked


def _load_optional_fact_doc(rdir: Path) -> dict[str, Any] | None:
    fb_path = rdir / "fact_base.json"
    if not fb_path.is_file():
        return None
    try:
        loaded = json.loads(fb_path.read_text(encoding="utf-8"))
        return loaded if isinstance(loaded, dict) else None
    except Exception:
        return None


def _validate_plan_semantic_refs(rdir: Path, plan_doc: dict[str, Any]) -> None:
    """Shift-left semantic reference & must-claim coverage checks on save-plan and confirm-plan."""
    arcs_raw = plan_doc.get("storyline_arc")
    arc_ids: set[str] = set()
    if arcs_raw is not None:
        if not isinstance(arcs_raw, list):
            raise EngineError("INVALID_PLAN", "storyline_arc must be a list of arc objects.")
        for idx, arc in enumerate(arcs_raw):
            if not isinstance(arc, dict):
                raise EngineError("INVALID_PLAN", f"storyline_arc[{idx}] must be an object.")
            aid = str(arc.get("arc_id") or "").strip()
            if not aid or aid in arc_ids:
                raise EngineError("INVALID_PLAN", f"storyline_arc[{idx}] has empty or duplicate arc_id {aid!r}.")
            arc_ids.add(aid)

    fact_doc = _load_optional_fact_doc(rdir)
    facts_by_id: dict[str, dict[str, Any]] = {}
    claims_by_id: dict[str, dict[str, Any]] = {}
    brief_doc = fact_doc.get("brief") if isinstance(fact_doc, dict) and isinstance(fact_doc.get("brief"), dict) else None

    if fact_doc is not None:
        for f in fact_doc.get("facts") or []:
            if isinstance(f, dict) and f.get("fact_id"):
                facts_by_id[str(f["fact_id"]).strip()] = f
        if brief_doc is not None:
            for cl in brief_doc.get("required_claims") or []:
                if isinstance(cl, dict) and cl.get("claim_id"):
                    claims_by_id[str(cl["claim_id"]).strip()] = cl
        brief_ref = plan_doc.get("brief_ref")
        if isinstance(brief_ref, dict) and brief_ref.get("fact_base_sha256"):
            cur_sha = canonical_fact_base_sha256(fact_doc)
            if str(brief_ref["fact_base_sha256"]).strip() != cur_sha:
                raise EngineError(
                    "BRIEF_REF_MISMATCH",
                    "plan.brief_ref.fact_base_sha256 does not match current fact_base.json.",
                    {"plan_ref": brief_ref["fact_base_sha256"], "current_fact_base_sha256": cur_sha},
                )

    covered_claim_ids: set[str] = set()
    plan_fact_ids_used: set[str] = set()

    for sl in plan_doc.get("slides") or []:
        if not isinstance(sl, dict):
            continue
        sid = str(sl.get("slide_id") or "")
        if sl.get("arc_id") is not None:
            s_arc = str(sl.get("arc_id") or "").strip()
            if s_arc and s_arc not in arc_ids:
                raise EngineError(
                    "UNKNOWN_SEMANTIC_REF",
                    f"Slide '{sid}' references unknown arc_id '{s_arc}'.",
                    {"slide_id": sid, "ref_kind": "arc_id", "ref_value": s_arc},
                )
        for ev in sl.get("evidence_refs") or []:
            if isinstance(ev, dict) and ev.get("fact_id"):
                plan_fact_ids_used.add(str(ev["fact_id"]).strip())

        if fact_doc is not None:
            for ref in sl.get("fact_refs") or []:
                if isinstance(ref, str):
                    fid, field = ref.strip(), None
                elif isinstance(ref, dict):
                    fid = str(ref.get("fact_id") or "").strip()
                    field = str(ref.get("field") or "").strip() or None
                else:
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' has invalid fact_refs entry {ref!r}.",
                        {"slide_id": sid, "ref_kind": "fact_id", "ref_value": str(ref)},
                    )
                if not fid or fid not in facts_by_id:
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' fact_refs references unknown fact_id '{fid}'.",
                        {"slide_id": sid, "ref_kind": "fact_id", "ref_value": fid},
                    )
                if field and field not in fact_known_fields(facts_by_id[fid]):
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' fact_refs references unknown field '{field}' on fact '{fid}'.",
                        {"slide_id": sid, "ref_kind": "fact_field", "ref_value": f"{fid}.{field}"},
                    )
                plan_fact_ids_used.add(fid)

            for rb in sl.get("required_bindings") or []:
                if not isinstance(rb, dict) or not rb.get("fact_id"):
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' has invalid required_bindings entry {rb!r}.",
                        {"slide_id": sid, "ref_kind": "required_binding", "ref_value": str(rb)},
                    )
                fid = str(rb["fact_id"]).strip()
                field = str(rb.get("field") or "").strip() or None
                if fid not in facts_by_id:
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' required_bindings references unknown fact_id '{fid}'.",
                        {"slide_id": sid, "ref_kind": "fact_id", "ref_value": fid},
                    )
                if field and field not in fact_known_fields(facts_by_id[fid]):
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' required_bindings references unknown field '{field}' on fact '{fid}'.",
                        {"slide_id": sid, "ref_kind": "fact_field", "ref_value": f"{fid}.{field}"},
                    )
                plan_fact_ids_used.add(fid)

            for cid_raw in sl.get("claim_refs") or []:
                cid = str(cid_raw or "").strip()
                if not cid or cid not in claims_by_id:
                    raise EngineError(
                        "UNKNOWN_SEMANTIC_REF",
                        f"Slide '{sid}' claim_refs references unknown claim_id '{cid}'.",
                        {"slide_id": sid, "ref_kind": "claim_id", "ref_value": cid},
                    )
                covered_claim_ids.add(cid)

    if claims_by_id:
        uncovered: list[str] = []
        for cid, cl in claims_by_id.items():
            if str(cl.get("priority") or "must").lower() != "must":
                continue
            if cid in covered_claim_ids:
                continue
            cl_frefs = [str(r).strip() for r in (cl.get("fact_refs") or []) if str(r).strip()]
            if cl_frefs and all(r in plan_fact_ids_used for r in cl_frefs):
                continue
            uncovered.append(cid)
        if uncovered:
            raise EngineError(
                "REQUIRED_CLAIM_UNCOVERED",
                f"Plan fails to cover required must-priority brief claim(s): {', '.join(sorted(uncovered))}.",
                {"uncovered_claim_ids": sorted(uncovered)},
            )


def save_plan(
    workspace_root: str | Path,
    run_id: str,
    plan_data: dict[str, Any],
    caller_op_id: str | None = None,
) -> dict[str, Any]:
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        if state.get("stage") == "needs_human":
            raise EngineError(
                "REWORK_CAP_EXCEEDED",
                "Run is in 'needs_human' state; ordinary plan edits cannot clear the circuit breaker.",
            )
        contract = verify_contract_integrity(rdir)
        tdir = verify_v6_run_bundle(rdir, contract)

        cached = _check_idempotency(state, "save-plan", caller_op_id, plan_data)
        if cached is not None:
            return cached

        slides = validate_plan_schema(plan_data)
        _validate_plan_semantic_refs(rdir, plan_data)
        check_banned_wording(rdir, plan_data)
        final_plan_data = _validate_and_enrich_v6_plan(plan_data, tdir, contract) if tdir is not None else plan_data

        plan_doc = {
            **final_plan_data,
            "contract_sha256": state["contract_sha256"],
            "confirmed_at": None,
        }
        atomic_write_json(rdir / "storyline_plan.json", plan_doc)
        state["stage"] = "planned"
        state["plan_generation"] = int(state.get("plan_generation", 0)) + 1
        state.pop("confirmed_plan_sha256", None)
        invalidate_build_state(rdir, state)
        result = {"ok": True, "run_id": run_id, "slide_count": len(slides), "confirmed": False}
        _record_idempotency(state, "save-plan", caller_op_id, plan_data, result)
        save_run_state(rdir, state)
        return result


def confirm_plan(
    workspace_root: str | Path,
    run_id: str,
    caller_op_id: str | None = None,
    ack_title_style: list[str] | None = None,
) -> dict[str, Any]:
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        if state.get("stage") == "needs_human":
            raise EngineError(
                "REWORK_CAP_EXCEEDED",
                "Run is in 'needs_human' state; plan reconfirmation cannot clear the circuit breaker.",
            )
        contract = verify_contract_integrity(rdir)
        verify_v6_run_bundle(rdir, contract)

        plan_path = rdir / "storyline_plan.json"
        if not plan_path.exists():
            raise EngineError("INVALID_PLAN", "Cannot confirm missing storyline_plan.json.")
        plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
        validate_plan_schema(plan_doc)
        if plan_doc.get("contract_sha256") != state.get("contract_sha256"):
            raise EngineError("CONTRACT_DRIFT", "storyline_plan.json contract_sha256 does not match run contract.")
        fact_info = verify_plan_facts(rdir, plan_doc, run_state=state)
        _validate_plan_semantic_refs(rdir, plan_doc)
        check_banned_wording(rdir, plan_doc)

        title_overrides = None
        if isinstance(contract, dict):
            title_overrides = contract.get("title_style_rules") or (
                contract.get("contract") or {}
            ).get("title_style_rules")
        title_warnings = _title_style_warnings(plan_doc, title_overrides)
        acked = _resolve_title_style_acks(title_warnings, ack_title_style)
        title_block = (
            {
                "rules_version": _TITLE_RULES_VERSION,
                "warnings": title_warnings,
                "acked": acked,
            }
            if title_warnings
            else None
        )
        title_changed = False
        if title_block is not None and plan_doc.get("title_style") != title_block:
            plan_doc["title_style"] = title_block
            title_changed = True
        elif title_block is None and "title_style" in plan_doc:
            del plan_doc["title_style"]
            title_changed = True
        plan_sha = canonical_plan_sha256(plan_doc)

        payload = {
            "run_id": run_id,
            "contract_sha256": state["contract_sha256"],
            "plan_sha256": plan_sha,
            "plan_generation": int(state.get("plan_generation", 0)),
            "confirmed_fact_base_sha256": fact_info["fact_base_sha256"] if fact_info else None,
        }
        cached = _check_idempotency(state, "confirm-plan", caller_op_id, payload)
        if cached is not None:
            return cached

        if not plan_doc.get("confirmed_at") or title_changed:
            if not plan_doc.get("confirmed_at"):
                plan_doc["confirmed_at"] = _utc_now()
            atomic_write_json(plan_path, plan_doc)

        state["stage"] = "confirmed"
        state["confirmed_plan_sha256"] = plan_sha
        if fact_info is not None:
            state["confirmed_fact_base_sha256"] = fact_info["fact_base_sha256"]
        result = {
            "ok": True,
            "run_id": run_id,
            "confirmed_at": plan_doc["confirmed_at"],
            "confirmed_plan_sha256": plan_sha,
            "slide_count": len(plan_doc.get("slides", [])),
            **(
                {"title_style_warnings": title_warnings, "acked_title_style": acked}
                if title_warnings
                else {}
            ),
            **({"confirmed_fact_base_sha256": fact_info["fact_base_sha256"]} if fact_info is not None else {}),
        }
        _record_idempotency(state, "confirm-plan", caller_op_id, payload, result)
        save_run_state(rdir, state)
        return result


def require_confirmed_plan(
    rdir: Path,
    state: dict[str, Any] | None = None,
    *,
    check_circuit_breaker: bool = False,
) -> dict[str, Any]:
    active_state = state if state is not None else load_run_state(rdir)
    if check_circuit_breaker and active_state.get("stage") == "needs_human":
        raise EngineError(
            "REWORK_CAP_EXCEEDED",
            "Run is in 'needs_human' state after hitting the rework cap; manual intervention is required.",
        )
    plan_path = rdir / "storyline_plan.json"
    if not plan_path.exists():
        raise EngineError("PLAN_NOT_CONFIRMED", "storyline_plan.json does not exist.")
    plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
    if not plan_doc.get("confirmed_at"):
        raise EngineError("PLAN_NOT_CONFIRMED", "Storyline plan has not been confirmed.")
    validate_plan_schema(plan_doc)
    if plan_doc.get("contract_sha256") != active_state.get("contract_sha256"):
        raise EngineError("CONTRACT_DRIFT", "storyline_plan.json contract_sha256 mismatch.")
    expected_plan_sha = active_state.get("confirmed_plan_sha256")
    actual_plan_sha = canonical_plan_sha256(plan_doc)
    if not expected_plan_sha or expected_plan_sha != actual_plan_sha:
        raise EngineError(
            "PLAN_NOT_CONFIRMED",
            "storyline_plan.json was modified after confirmation or lacks confirmed digest.",
        )
    fact_info = verify_plan_facts(rdir, plan_doc, run_state=active_state)
    if fact_info is not None:
        bound_fb_sha = active_state.get("confirmed_fact_base_sha256")
        if bound_fb_sha and bound_fb_sha != fact_info["fact_base_sha256"]:
            raise EngineError(
                "FACT_BASE_NOT_CONFIRMED",
                "fact_base.json changed since plan confirmation; re-confirm fact_base and plan.",
            )
    return plan_doc


def get_slide_brief(
    workspace_root: str | Path,
    run_id: str,
    slide_id: str,
    *,
    max_context_tokens: int = DEFAULT_MAX_CONTEXT_TOKENS,
) -> dict[str, Any]:
    """Return a single slide's expression brief plus tiered deck_context and contract context."""
    _validate_id(slide_id, "slide_id")
    rdir = run_dir_for(workspace_root, run_id, create=False)
    load_run_state(rdir)
    contract = verify_contract_integrity(rdir)

    plan_path = rdir / "storyline_plan.json"
    if not plan_path.is_file():
        raise EngineError("INVALID_PLAN", "storyline_plan.json does not exist.")
    plan_doc = _load_review_dir_json(plan_path, "INVALID_PLAN", "storyline_plan.json")

    slide_entry = next((s for s in plan_doc.get("slides", []) if isinstance(s, dict) and s.get("slide_id") == slide_id), None)
    if slide_entry is None:
        raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{slide_id}' is not in storyline_plan.json.")

    fact_doc = _load_optional_fact_doc(rdir)
    ctx_bundle = build_slide_deck_context(
        contract,
        fact_doc,
        plan_doc,
        slide_id,
        max_context_tokens=max_context_tokens,
    )

    theme_doc = contract.get("theme", {})
    profile_doc = contract.get("profile", {})
    v6_brief_extra: dict[str, Any] = {}
    if contract.get("template_version") == "v6" or plan_doc.get("design_language_card"):
        eid = slide_entry.get("expression_id")
        guide_map = plan_doc.get("layout_usage_guide") or contract.get("layout_usage_guide") or {}
        v6_brief_extra = {
            "layout_usage_guide": slide_entry.get("layout_usage_guide") or (guide_map.get(eid) if eid else {}),
            "design_language_card": plan_doc.get("design_language_card") or contract.get("design_language_card") or {},
        }
    return {
        "ok": True,
        "run_id": run_id,
        "slide_id": slide_id,
        "contract_sha256": contract["contract_sha256"],
        "plan_schema_version": plan_doc.get("plan_schema_version", "2.0"),
        "out_of_scope": plan_doc.get("out_of_scope"),
        "brief": slide_entry,
        "deck_context": ctx_bundle["deck_context"],
        "binding_hints": ctx_bundle["binding_hints"],
        "context_sha256": ctx_bundle["context_sha256"],
        "token_budget": ctx_bundle["token_budget"],
        "rule_pack": contract.get("rule_pack") or profile_doc.get("rule_pack") or {},
        "theme": {
            "theme_id": contract.get("theme_id") or theme_doc.get("theme_id"),
            "effective_theme_hash": contract.get("effective_theme_hash") or theme_doc.get("effective_theme_hash"),
            "color_slots": contract.get("color_slots") or theme_doc.get("color_slots") or {},
        },
        **v6_brief_extra,
    }


def compile_slide(
    workspace_root: str | Path,
    run_id: str,
    slide_id: str,
    svg_source: str | Path,
    spec_data: dict[str, Any] | None = None,
) -> dict[str, Any]:
    _validate_id(slide_id, "slide_id")
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        contract = verify_contract_integrity(rdir)
        tdir = verify_v6_run_bundle(rdir, contract)
        plan_doc = require_confirmed_plan(rdir, state, check_circuit_breaker=True)
        if state.get("authoritative_mode") == "pptx_roundtrip":
            raise EngineError(
                "REVISION_CONFLICT",
                "Cannot call compile-slide after transitioning to pptx_roundtrip revision; use apply-review-patch --roundtrip.",
            )

        slides_by_id = {s["slide_id"]: s for s in plan_doc.get("slides", [])}
        if slide_id not in slides_by_id:
            raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{slide_id}' is not in confirmed storyline_plan.json.")
        plan_slide = slides_by_id[slide_id]

        if tdir is not None:
            tm_path = tdir / "track_manifest.json"
            track_manifest = json.loads(tm_path.read_text(encoding="utf-8"))
            assert_editable_variant(
                track_manifest,
                str(plan_slide.get("expression_id", "")),
                str(plan_slide.get("variant_id", "")),
            )

        if spec_data is not None:
            if not isinstance(spec_data, dict):
                raise EngineError("SPEC_CONFLICT", "spec_data must be a JSON object.")
            if "slide_id" in spec_data and spec_data["slide_id"] != slide_id:
                raise EngineError(
                    "SPEC_CONFLICT",
                    f"spec.slide_id ({spec_data['slide_id']!r}) != target slide_id ({slide_id!r}).",
                )
            for brief_field in (
                "pattern_id",
                "visual_carrier",
                "core_message",
                "audience_move",
                "relationships",
                "composition",
            ):
                if (
                    brief_field in spec_data
                    and plan_slide.get(brief_field)
                    and spec_data[brief_field] != plan_slide.get(brief_field)
                ):
                    raise EngineError(
                        "SPEC_CONFLICT",
                        f"spec.{brief_field} ({spec_data[brief_field]!r}) != confirmed plan {brief_field} ({plan_slide.get(brief_field)!r}).",
                    )

        ws = Path(workspace_root).resolve()
        src_path = resolve_contained_path(svg_source, [ws, project_root()])
        svg_text = src_path.read_text(encoding="utf-8")
        parse_xml_safe(svg_text)

        pdir = rdir / "pages" / slide_id
        pdir.mkdir(parents=True, exist_ok=True)
        svg_dest = pdir / "slide.svg"
        atomic_write_text(svg_dest, svg_text)
        if "data-pptx-replace-with" in svg_text:
            proc = run_ppt_master_script(
                "stamp_native_fallbacks.py",
                [str(svg_dest), "--write"],
                cwd=pdir,
                check_attribution=False,
            )
            if proc.returncode != 0:
                raise EngineError(
                    "NATIVE_OBJECT_INVALID",
                    f"stamp_native_fallbacks.py failed for '{slide_id}': {proc.stderr.strip() or proc.stdout.strip()}",
                )
            svg_text = svg_dest.read_text(encoding="utf-8")
        if spec_data is not None:
            atomic_write_json(pdir / "spec.json", spec_data)
        svg_sha = hashlib.sha256(svg_text.encode("utf-8")).hexdigest()
        fact_doc = _load_optional_fact_doc(rdir)
        ctx_sha = compute_slide_context_sha256(contract, fact_doc, plan_doc, slide_id)
        meta_doc: dict[str, Any] = {
            "slide_id": slide_id,
            "svg_sha256": svg_sha,
            "context_sha256": ctx_sha,
            "semantic_context_sha256": ctx_sha,
            "confirmed_plan_sha256": state.get("confirmed_plan_sha256"),
        }
        if state.get("confirmed_fact_base_sha256"):
            meta_doc["confirmed_fact_base_sha256"] = state["confirmed_fact_base_sha256"]
        atomic_write_json(pdir / "meta.json", meta_doc)

        state["stage"] = "producing"
        state["revision"] = int(state.get("revision", 1)) + 1
        invalidate_build_state(rdir, state)
        save_run_state(rdir, state)
        return {
            "ok": True,
            "slide_id": slide_id,
            "svg_sha256": svg_sha,
            "context_sha256": ctx_sha,
            "page_dir": str(pdir),
        }


def save_review_report(
    workspace_root: str | Path,
    run_id: str,
    report_data: Any,
    *,
    strict: bool = False,
) -> dict[str, Any]:
    """Delegate blind review persistence to ppt_expert_engine.review.save_review_report."""
    from .review import save_review_report as _save_review_report

    return _save_review_report(workspace_root, run_id, report_data, strict=strict)
