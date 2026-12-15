"""Run state machine, single confirmation gate, and idempotent contract persistence."""

from __future__ import annotations

import hashlib
import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .contracts import freeze_contract
from .errors import EngineError
from .security import (
    atomic_write_json,
    atomic_write_text,
    canonical_sha256,
    parse_xml_safe,
    project_root,
    resolve_contained_path,
)

_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{1,64}$")


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _validate_id(val: str, label: str) -> str:
    if not val or not isinstance(val, str) or not _ID_RE.match(val):
        raise EngineError("INVALID_PATH", f"Invalid {label}: {val!r}")
    return val


def run_dir_for(workspace_root: str | Path, run_id: str) -> Path:
    _validate_id(run_id, "run_id")
    ws = Path(workspace_root).resolve()
    runs_root = ws / ".ppt-expert" / "runs"
    runs_root.mkdir(parents=True, exist_ok=True)
    return resolve_contained_path(runs_root / run_id, [runs_root])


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
    state = load_run_state(rdir)
    verify_contract_integrity(rdir)

    cached = _check_idempotency(state, "save-plan", caller_op_id, plan_data)
    if cached is not None:
        return cached

    if not isinstance(plan_data, dict):
        raise EngineError("INVALID_PLAN", "Plan must be a JSON object.")
    oos = plan_data.get("out_of_scope")
    if not isinstance(oos, list) or not any(isinstance(x, str) and x.strip() for x in oos):
        raise EngineError("INVALID_PLAN", "storyline_plan must include non-empty out_of_scope items.")
    slides = plan_data.get("slides")
    if not isinstance(slides, list) or len(slides) == 0:
        raise EngineError("INVALID_PLAN", "storyline_plan must include at least one slide.")
    for idx, sl in enumerate(slides):
        if not isinstance(sl, dict) or not sl.get("slide_id") or not sl.get("title"):
            raise EngineError("INVALID_PLAN", f"Slide entry #{idx} requires slide_id and title.")
        _validate_id(str(sl["slide_id"]), "slide_id")

    plan_doc = {
        **plan_data,
        "contract_sha256": state["contract_sha256"],
        "confirmed_at": None,
    }
    atomic_write_json(rdir / "storyline_plan.json", plan_doc)
    state["stage"] = "planned"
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
    state = load_run_state(rdir)
    verify_contract_integrity(rdir)

    payload = {"run_id": run_id, "contract_sha256": state["contract_sha256"]}
    cached = _check_idempotency(state, "confirm-plan", caller_op_id, payload)
    if cached is not None:
        return cached

    plan_path = rdir / "storyline_plan.json"
    if not plan_path.exists():
        raise EngineError("INVALID_PLAN", "Cannot confirm missing storyline_plan.json.")
    plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
    oos = plan_doc.get("out_of_scope")
    if not isinstance(oos, list) or not any(isinstance(x, str) and x.strip() for x in oos):
        raise EngineError("INVALID_PLAN", "out_of_scope must be non-empty before confirmation.")

    if not plan_doc.get("confirmed_at"):
        plan_doc["confirmed_at"] = _utc_now()
        atomic_write_json(plan_path, plan_doc)

    state["stage"] = "confirmed"
    result = {
        "ok": True,
        "run_id": run_id,
        "confirmed_at": plan_doc["confirmed_at"],
        "slide_count": len(plan_doc.get("slides", [])),
    }
    _record_idempotency(state, "confirm-plan", caller_op_id, payload, result)
    save_run_state(rdir, state)
    return result


def require_confirmed_plan(rdir: Path) -> dict[str, Any]:
    plan_path = rdir / "storyline_plan.json"
    if not plan_path.exists():
        raise EngineError("PLAN_NOT_CONFIRMED", "storyline_plan.json does not exist.")
    plan_doc = json.loads(plan_path.read_text(encoding="utf-8"))
    if not plan_doc.get("confirmed_at"):
        raise EngineError("PLAN_NOT_CONFIRMED", "Storyline plan has not been confirmed.")
    oos = plan_doc.get("out_of_scope")
    if not isinstance(oos, list) or not any(isinstance(x, str) and x.strip() for x in oos):
        raise EngineError("INVALID_PLAN", "out_of_scope is empty.")
    return plan_doc


def compile_slide(
    workspace_root: str | Path,
    run_id: str,
    slide_id: str,
    svg_source: str | Path,
    spec_data: dict[str, Any] | None = None,
) -> dict[str, Any]:
    _validate_id(slide_id, "slide_id")
    rdir = run_dir_for(workspace_root, run_id)
    state = load_run_state(rdir)
    verify_contract_integrity(rdir)
    plan_doc = require_confirmed_plan(rdir)

    declared_ids = {s["slide_id"] for s in plan_doc.get("slides", [])}
    if slide_id not in declared_ids:
        raise EngineError("UNKNOWN_SLIDE_ID", f"Slide '{slide_id}' is not in confirmed storyline_plan.json.")

    ws = Path(workspace_root).resolve()
    src_path = resolve_contained_path(svg_source, [ws, project_root()])
    svg_text = src_path.read_text(encoding="utf-8")
    parse_xml_safe(svg_text)

    pdir = rdir / "pages" / slide_id
    pdir.mkdir(parents=True, exist_ok=True)
    atomic_write_text(pdir / "slide.svg", svg_text)
    if spec_data is not None:
        atomic_write_json(pdir / "spec.json", spec_data)
    svg_sha = hashlib.sha256(svg_text.encode("utf-8")).hexdigest()
    atomic_write_json(pdir / "meta.json", {"slide_id": slide_id, "svg_sha256": svg_sha})

    state["stage"] = "producing"
    save_run_state(rdir, state)
    return {"ok": True, "slide_id": slide_id, "svg_sha256": svg_sha, "page_dir": str(pdir)}
