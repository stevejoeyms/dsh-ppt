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

from .contracts import freeze_contract
from .errors import EngineError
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

_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{1,64}$")


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _validate_id(val: str, label: str) -> str:
    if not val or not isinstance(val, str) or not _ID_RE.match(val):
        raise EngineError("INVALID_PATH", f"Invalid {label}: {val!r}")
    return val


def run_dir_for(workspace_root: str | Path, run_id: str, *, create: bool = True) -> Path:
    _validate_id(run_id, "run_id")
    ws = resolve_writable_workspace_path(workspace_root, Path(workspace_root).resolve())
    dot_dir = ws / ".ppt-expert"
    if dot_dir.exists() or dot_dir.is_symlink():
        resolve_writable_workspace_path(dot_dir, ws)
    runs_root = dot_dir / "runs"
    if runs_root.exists() or runs_root.is_symlink():
        resolve_writable_workspace_path(runs_root, ws)
    target = resolve_writable_workspace_path(runs_root / run_id, ws)
    if create:
        runs_root.mkdir(parents=True, exist_ok=True)
    return target


_RUN_LOCK_STATE = threading.local()


@contextlib.contextmanager
def run_lock(rdir: Path) -> Iterator[None]:
    """Serialize mutating operations on a single run directory (reentrant within thread)."""
    rdir.mkdir(parents=True, exist_ok=True)
    key = os.path.realpath(str(rdir))
    depths: dict[str, int] = getattr(_RUN_LOCK_STATE, "depths", None)
    if depths is None:
        depths = {}
        _RUN_LOCK_STATE.depths = depths
    depth = depths.get(key, 0)
    if depth > 0:
        depths[key] = depth + 1
        try:
            yield
        finally:
            depths[key] = depth
        return

    lock_path = rdir / ".run.lock"
    with open(lock_path, "a+", encoding="utf-8") as fh:
        if fcntl is not None:
            fcntl.flock(fh.fileno(), fcntl.LOCK_EX)
        elif msvcrt is not None:  # pragma: no cover - Windows interprocess lock
            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_LOCK, 1)
        depths[key] = 1
        try:
            yield
        finally:
            depths.pop(key, None)
            if fcntl is not None:
                fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
            elif msvcrt is not None:  # pragma: no cover - Windows interprocess lock
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)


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
                for req_f in ("fact_id", "source_ref", "period", "unit"):
                    if not isinstance(ref.get(req_f), str) or not ref[req_f].strip():
                        raise EngineError(
                            "INVALID_PLAN",
                            f"Slide '{sid}' evidence_refs[{ridx}] missing required '{req_f}'.",
                        )
                val = ref.get("value")
                if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(float(val)):
                    raise EngineError(
                        "INVALID_PLAN",
                        f"Slide '{sid}' evidence_refs[{ridx}] value must be a finite number.",
                    )
                fid = ref["fact_id"].strip()
                fval = float(val)
                funit = ref["unit"].strip()
                fperiod = ref["period"].strip()
                ref_fact_ids.add(fid)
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


def invalidate_downstream_artifacts(
    rdir: Path,
    state: dict[str, Any],
    *,
    from_stage: str = "source",
) -> None:
    """Invalidate downstream build/QA artifacts without mutating immutable .review archives."""
    if from_stage not in {"source", "build", "qa"}:
        raise EngineError("INVALID_ARGUMENTS", f"Invalid from_stage: {from_stage!r}")
    if from_stage in {"source", "build"}:
        state["qa_passed"] = False
    if from_stage == "source":
        state.pop("last_build_manifest_sha256", None)
        bm_path = rdir / "build_manifest.json"
        if bm_path.exists():
            try:
                bm = json.loads(bm_path.read_text(encoding="utf-8"))
            except Exception:
                bm = {}
            bm["stale"] = True
            bm["invalidated_at"] = _utc_now()
            atomic_write_json(bm_path, bm)
    if from_stage in {"source", "build"}:
        qa_path = rdir / "qa_report.json"
        if qa_path.exists():
            try:
                qa = json.loads(qa_path.read_text(encoding="utf-8"))
            except Exception:
                qa = {}
            qa["ok"] = False
            qa["stale"] = True
            qa["status"] = "STALE"
            atomic_write_json(qa_path, qa)


def invalidate_build_state(rdir: Path, state: dict[str, Any]) -> None:
    """Invalidate build manifest and prior QA certification whenever authoring inputs change."""
    invalidate_downstream_artifacts(rdir, state, from_stage="source")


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


def load_run_state(rdir: Path) -> dict[str, Any]:
    state_path = rdir / "run_state.json"
    if not state_path.exists():
        raise EngineError("RUN_NOT_FOUND", f"Run state not found in {rdir}")
    return json.loads(state_path.read_text(encoding="utf-8"))


def save_run_state(rdir: Path, state: dict[str, Any]) -> None:
    state["updated_at"] = _utc_now()
    atomic_write_json(rdir / "run_state.json", state)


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
) -> dict[str, Any]:
    rdir = run_dir_for(workspace_root, run_id)
    if (rdir / "run_state.json").exists():
        raise EngineError("RUN_EXISTS", f"Run '{run_id}' already exists.")
    rdir.mkdir(parents=True, exist_ok=True)
    (rdir / "pages").mkdir(exist_ok=True)
    (rdir / "exports").mkdir(exist_ok=True)

    fc = freeze_contract(
        template_alias=template_alias,
        theme_id=theme_id,
        preset_id=preset_id,
        override_path=override_path,
        output_path=rdir / "design_contract.json",
        workspace_root=workspace_root,
    )
    state = {
        "schema_version": "1.0",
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
        "op_receipts": {},
        "updated_at": _utc_now(),
    }
    save_run_state(rdir, state)
    return {"ok": True, "run_id": run_id, "run_dir": str(rdir), **fc}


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
        verify_contract_integrity(rdir)

        cached = _check_idempotency(state, "save-plan", caller_op_id, plan_data)
        if cached is not None:
            return cached

        slides = validate_plan_schema(plan_data)

        plan_doc = {
            **plan_data,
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
) -> dict[str, Any]:
    rdir = run_dir_for(workspace_root, run_id)
    with run_lock(rdir):
        state = load_run_state(rdir)
        if state.get("stage") == "needs_human":
            raise EngineError(
                "REWORK_CAP_EXCEEDED",
                "Run is in 'needs_human' state; plan reconfirmation cannot clear the circuit breaker.",
            )
        verify_contract_integrity(rdir)

        plan_path = rdir / "storyline_plan.json"
        if not plan_path.exists():
            raise EngineError("INVALID_PLAN", "Cannot confirm missing storyline_plan.json.")
        plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
        validate_plan_schema(plan_doc)
        if plan_doc.get("contract_sha256") != state.get("contract_sha256"):
            raise EngineError("CONTRACT_DRIFT", "storyline_plan.json contract_sha256 does not match run contract.")
        plan_sha = canonical_plan_sha256(plan_doc)

        payload = {
            "run_id": run_id,
            "contract_sha256": state["contract_sha256"],
            "plan_sha256": plan_sha,
            "plan_generation": int(state.get("plan_generation", 0)),
        }
        cached = _check_idempotency(state, "confirm-plan", caller_op_id, payload)
        if cached is not None:
            return cached

        if not plan_doc.get("confirmed_at"):
            plan_doc["confirmed_at"] = _utc_now()
            atomic_write_json(plan_path, plan_doc)

        state["stage"] = "confirmed"
        state["confirmed_plan_sha256"] = plan_sha
        result = {
            "ok": True,
            "run_id": run_id,
            "confirmed_at": plan_doc["confirmed_at"],
            "confirmed_plan_sha256": plan_sha,
            "slide_count": len(plan_doc.get("slides", [])),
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
    return plan_doc


def get_slide_brief(
    workspace_root: str | Path,
    run_id: str,
    slide_id: str,
) -> dict[str, Any]:
    """Return a single slide's expression brief plus contract rule_pack/theme context."""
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

    theme_doc = contract.get("theme", {})
    profile_doc = contract.get("profile", {})
    return {
        "ok": True,
        "run_id": run_id,
        "slide_id": slide_id,
        "contract_sha256": contract["contract_sha256"],
        "plan_schema_version": plan_doc.get("plan_schema_version", "2.0"),
        "out_of_scope": plan_doc.get("out_of_scope"),
        "brief": slide_entry,
        "rule_pack": contract.get("rule_pack") or profile_doc.get("rule_pack") or {},
        "theme": {
            "theme_id": contract.get("theme_id") or theme_doc.get("theme_id"),
            "effective_theme_hash": contract.get("effective_theme_hash") or theme_doc.get("effective_theme_hash"),
            "color_slots": contract.get("color_slots") or theme_doc.get("color_slots") or {},
        },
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
        verify_contract_integrity(rdir)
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
        atomic_write_json(pdir / "meta.json", {"slide_id": slide_id, "svg_sha256": svg_sha})

        state["stage"] = "producing"
        state["revision"] = int(state.get("revision", 1)) + 1
        invalidate_build_state(rdir, state)
        save_run_state(rdir, state)
        return {"ok": True, "slide_id": slide_id, "svg_sha256": svg_sha, "page_dir": str(pdir)}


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
