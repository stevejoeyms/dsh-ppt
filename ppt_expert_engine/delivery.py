"""Pure read-only delivery gate evaluator (zero disk writes, zero locks, zero QA execution)."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

from .errors import EngineError
from .preset_loader import load_review_rules
from .security import canonical_sha256, file_sha256
from .workflow import run_dir_for

_RESOLVED_FINDING_STATUSES = {"resolved", "waived", "rejected"}


def _read_optional_json(path: Path, label: str) -> dict[str, Any] | None:
    if not path.is_file():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError("INVALID_JSON", f"Corrupt or unreadable {label} at {path.name}: {exc}") from exc
    if not isinstance(data, dict):
        raise EngineError("INVALID_JSON", f"{label} at {path.name} must be a JSON object.")
    return data


def _effective_max_rework_rounds(contract: dict[str, Any] | None) -> int:
    if not contract:
        return 2
    l1_cap = int(contract.get("l1_locks", {}).get("max_rework_rounds_ceiling", 2))
    profile_cap = int(contract.get("profile", {}).get("max_rework_rounds", l1_cap))
    return min(l1_cap, profile_cap)


def evaluate_delivery_gate(
    workspace_root: str | Path,
    run_id: str,
    *,
    require_isolated: bool = True,
    require_cross_platform: bool = False,
) -> dict[str, Any]:
    """Cross-check run artifacts and return orthogonal evidence_milestone and delivery_decision."""
    rdir = run_dir_for(workspace_root, run_id, create=False)
    state_path = rdir / "run_state.json"
    if not state_path.is_file():
        raise EngineError("RUN_NOT_FOUND", f"Run state not found in {rdir}")

    before_bytes = state_path.read_bytes()
    before_sha = hashlib.sha256(before_bytes).hexdigest()
    try:
        state = json.loads(before_bytes.decode("utf-8"))
    except Exception as exc:
        raise EngineError("INVALID_JSON", f"Corrupt run_state.json: {exc}") from exc
    if not isinstance(state, dict):
        raise EngineError("INVALID_JSON", "run_state.json must be a JSON object.")

    contract = _read_optional_json(rdir / "design_contract.json", "design_contract.json")
    plan = _read_optional_json(rdir / "storyline_plan.json", "storyline_plan.json")
    build_manifest = _read_optional_json(rdir / "build_manifest.json", "build_manifest.json")
    qa_report = _read_optional_json(rdir / "qa_report.json", "qa_report.json")
    render_report = _read_optional_json(rdir / "render_report.json", "render_report.json")
    review_report = _read_optional_json(rdir / "review_report.json", "review_report.json")

    revision = int(state.get("revision", 1))
    rework_round = int(state.get("rework_round", 0))
    max_rework_rounds = _effective_max_rework_rounds(contract)
    at_cap = (rework_round >= max_rework_rounds) or (state.get("stage") == "needs_human")

    current_export_sha: str | None = None
    render_sha: str | None = None
    report_sha: str | None = None
    is_isolated: bool | None = None
    reasons: list[str] = []
    blocking_finding_ids: list[str] = []

    def _finish(milestone: str, decision: str) -> dict[str, Any]:
        if not state_path.is_file():
            raise EngineError("CONCURRENT_MODIFICATION", "run_state.json disappeared during delivery-gate evaluation.")
        after_sha = hashlib.sha256(state_path.read_bytes()).hexdigest()
        if after_sha != before_sha:
            raise EngineError(
                "CONCURRENT_MODIFICATION",
                "run_state.json was modified concurrently during delivery-gate evaluation.",
            )
        return {
            "ok": decision == "PASS",
            "run_id": run_id,
            "revision": revision,
            "rework_round": rework_round,
            "max_rework_rounds": max_rework_rounds,
            "evidence_milestone": milestone,
            "delivery_decision": decision,
            "reasons": reasons,
            "blocking_finding_ids": blocking_finding_ids,
            "export_sha256": current_export_sha,
            "render_sha256": render_sha,
            "report_sha256": report_sha,
            "is_isolated": is_isolated,
        }

    # 1. Verify contract, plan, build_manifest, and qa_report
    build_ok = True
    if build_manifest is None or build_manifest.get("stale") is True:
        build_ok = False
        reasons.append("build_manifest.json is missing or stale.")
    elif int(build_manifest.get("revision", -1)) != revision:
        build_ok = False
        reasons.append("build_manifest.json revision does not match run_state.json.")
    elif state.get("last_build_manifest_sha256") and state.get("last_build_manifest_sha256") != canonical_sha256(build_manifest):
        build_ok = False
        reasons.append("build_manifest.json checksum does not match run_state.last_build_manifest_sha256.")
    else:
        current_export_sha = str(build_manifest.get("export_sha256") or "") or None
        if not current_export_sha:
            build_ok = False
            reasons.append("build_manifest.json is missing export_sha256.")
        else:
            raw_export = build_manifest.get("export_path")
            if not isinstance(raw_export, str) or not raw_export.strip():
                build_ok = False
                reasons.append("build_manifest.json is missing export_path.")
            elif ".." in Path(raw_export).parts:
                build_ok = False
                reasons.append("build_manifest.json export_path contains invalid parent traversal.")
            else:
                ws = Path(workspace_root).resolve()
                exp_candidate = Path(raw_export)
                if not exp_candidate.is_absolute():
                    ws_cand = (ws / exp_candidate).resolve()
                    rdir_cand = (rdir / exp_candidate).resolve()
                    exp_candidate = ws_cand if ws_cand.is_file() else rdir_cand
                else:
                    exp_candidate = exp_candidate.resolve()
                if not exp_candidate.is_file():
                    build_ok = False
                    reasons.append(f"Export PPTX missing on disk: {exp_candidate}")
                elif file_sha256(exp_candidate) != current_export_sha:
                    build_ok = False
                    reasons.append("Export PPTX on disk does not match build_manifest.json export_sha256.")

    if contract is not None and contract.get("contract_sha256") != state.get("contract_sha256"):
        build_ok = False
        reasons.append("design_contract.json checksum mismatch against run_state.json.")
    if build_manifest is not None and build_manifest.get("contract_sha256") != state.get("contract_sha256"):
        build_ok = False
        reasons.append("build_manifest.json contract_sha256 mismatch against run_state.json.")
    if plan is not None and not plan.get("confirmed_at"):
        build_ok = False
        reasons.append("storyline_plan.json is not confirmed.")
    if (
        build_manifest is not None
        and state.get("confirmed_plan_sha256")
        and build_manifest.get("confirmed_plan_sha256") != state.get("confirmed_plan_sha256")
    ):
        build_ok = False
        reasons.append("build_manifest.json confirmed_plan_sha256 mismatch.")

    if (
        not build_ok
        or state.get("qa_passed") is not True
        or qa_report is None
        or qa_report.get("stale") is True
        or qa_report.get("status") != "PASS"
        or qa_report.get("export_sha256") != current_export_sha
    ):
        if build_ok:
            reasons.append("qa_report.json is missing, stale, not PASS, or export_sha256 mismatches build_manifest.")
        return _finish("BUILD_READY", "UNVERIFIED")

    # 2. Verify render_report.json (reject experimental renderer backends for delivery)
    from .render_preview import is_experimental_backend

    render_is_experimental = bool(
        render_report is not None
        and (
            render_report.get("experimental") is True
            or (isinstance(render_report.get("renderer"), dict) and render_report["renderer"].get("experimental") is True)
            or is_experimental_backend(render_report.get("backend_id"))
        )
    )
    if (
        render_report is None
        or render_report.get("status") != "RENDERED"
        or render_report.get("delivery_eligible") is not True
        or render_is_experimental
        or render_report.get("export_sha256") != current_export_sha
        or int(render_report.get("revision", -1)) != revision
        or not render_report.get("render_sha256")
    ):
        reasons.append(
            "render_report.json uses an experimental backend (not delivery-eligible)."
            if render_is_experimental
            else "render_report.json is missing, stale, non-RENDERED, or export_sha256 mismatches."
        )
        return _finish("QA_READY", "UNVERIFIED")
    render_sha = str(render_report["render_sha256"])

    # 3. Verify review_report.json
    if (
        review_report is None
        or review_report.get("delivery_eligible") is not True
        or review_report.get("export_sha256") != current_export_sha
        or review_report.get("render_sha256") != render_sha
        or int(review_report.get("revision", -1)) != revision
    ):
        reasons.append("review_report.json is missing, v1/non-delivery-eligible, or stale for current render/export.")
        return _finish("RENDERED", "UNVERIFIED")

    report_sha = str(review_report.get("report_sha256") or "") or None
    is_isolated = bool(review_report.get("is_isolated")) if isinstance(review_report.get("is_isolated"), bool) else False

    # 4. Oscillation or unresolved needs_user -> NEEDS_HUMAN
    findings = review_report.get("findings") or []
    needs_user_ids = [
        str(f.get("finding_id") or "")
        for f in findings
        if isinstance(f, dict)
        and (f.get("decision") == "needs_user" or f.get("status") == "needs_user")
        and f.get("status") not in _RESOLVED_FINDING_STATUSES
    ]
    if review_report.get("oscillation_detected") is True or needs_user_ids:
        if review_report.get("oscillation_detected") is True:
            reasons.append("Cross-round finding oscillation detected.")
        if needs_user_ids:
            reasons.append(f"Unresolved needs_user finding(s): {needs_user_ids}")
            blocking_finding_ids.extend(needs_user_ids)
        return _finish("RENDERED", "NEEDS_HUMAN")

    # 5. Unresolved fatal/high or accepted findings
    unresolved_blocking = [
        f
        for f in findings
        if isinstance(f, dict)
        and f.get("decision") != "reject"
        and f.get("status") not in _RESOLVED_FINDING_STATUSES
        and (f.get("severity") in {"fatal", "high"} or f.get("decision") == "accept")
    ]
    if unresolved_blocking:
        blocking_finding_ids.extend(str(f.get("finding_id") or "") for f in unresolved_blocking)
        reasons.append(f"{len(unresolved_blocking)} unresolved blocking/accepted finding(s) remain.")
        return _finish("RENDERED", "NEEDS_HUMAN" if at_cap else "NEEDS_PATCH")

    # 6. Required fatal_gates (G1..G6) and five_passes
    rules = load_review_rules()["review_rules"]
    req_gates = [g["id"] for g in rules["fatal_gates"]]
    req_passes = [p["id"] for p in rules["five_passes"]]
    fatal_gates = review_report.get("fatal_gates") or {}
    five_passes = review_report.get("five_passes") or {}

    failed_gates = [
        gid for gid in req_gates if (fatal_gates.get(gid) or {}).get("status") != "PASS"
    ]
    failed_passes = [
        pid for pid in req_passes if (five_passes.get(pid) or {}).get("status") != "PASS"
    ]
    overall_verdict = review_report.get("overall_verdict")
    if failed_gates or failed_passes or (overall_verdict is not None and overall_verdict != "PASS"):
        if failed_gates:
            reasons.append(f"Non-PASS fatal_gates: {failed_gates}")
        if failed_passes:
            reasons.append(f"Non-PASS five_passes: {failed_passes}")
        if overall_verdict is not None and overall_verdict != "PASS":
            reasons.append(f"review_report.overall_verdict is {overall_verdict!r}.")
        return _finish("RENDERED", "NEEDS_HUMAN" if at_cap else "NEEDS_PATCH")

    # 7. Isolation & cross-platform requirements (AC-24: non-isolated reviews are always capped at READY_FOR_HUMAN)
    _ = require_isolated
    if not is_isolated:
        reasons.append("Review was not context-isolated (is_isolated=false); human sign-off required.")
        return _finish("REVIEW_PASS", "READY_FOR_HUMAN")

    if require_cross_platform:
        cp_targets = rules.get("cross_platform_targets", {}).get("targets", [])
        cp_map = review_report.get("cross_platform_results") or review_report.get("cross_platform_targets") or {}
        non_pass_targets: list[str] = []
        for target in cp_targets:
            val = cp_map.get(target)
            st = val.get("status") if isinstance(val, dict) else val
            if st != "PASS":
                non_pass_targets.append(target)
        if non_pass_targets:
            reasons.append(f"Cross-platform verification incomplete for: {non_pass_targets}")
            return _finish("REVIEW_PASS", "READY_FOR_HUMAN")

    return _finish("DELIVERABLE", "PASS")
