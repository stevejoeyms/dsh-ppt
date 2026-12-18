"""Blind review validation, immutable round history, carry-forward, and oscillation detection."""

from __future__ import annotations

import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .errors import EngineError
from .preset_loader import load_review_rules
from .render_preview import diff_render_pages
from .rework_evidence import normalize_patched_slide_ids as _normalize_patched_slide_ids
from .rework_evidence import verify_review_rework_evidence
from .security import atomic_write_json, canonical_sha256, resolve_writable_workspace_path
from .template_assets import load_bundle_snapshot, verify_bundle
from .template_registry import resolve_template_dir

_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{1,64}$")
_SHA256_HEX_RE = re.compile(r"\b[0-9a-fA-F]{64}\b")
CARRY_FORWARD_STATUSES = {"open", "accepted", "needs_user", "regressed"}
_UNRESOLVED_STATUSES = CARRY_FORWARD_STATUSES
_POST_PATCH_STATUSES = {"patched", "resolved", "regressed"}


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _run_dir_for(workspace_root: str | Path, run_id: str) -> Path:
    if not run_id or not isinstance(run_id, str) or not _ID_RE.match(run_id):
        raise EngineError("INVALID_PATH", f"Invalid run_id: {run_id!r}")
    ws = Path(workspace_root).resolve()
    rdir = resolve_writable_workspace_path(ws / ".ppt-expert" / "runs" / run_id, ws)
    if not (rdir / "run_state.json").is_file():
        raise EngineError("RUN_NOT_FOUND", f"Run state not found in {rdir}")
    return rdir


def _load_json_strict(path: Path, label: str) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError(
            "INVALID_REVIEW_REPORT",
            f"Corrupt or unreadable {label} at {path.name}: {exc}",
        ) from exc
    if not isinstance(data, dict):
        raise EngineError("INVALID_REVIEW_REPORT", f"{label} must be a JSON object.")
    return data


def load_review_history(run_dir: Path) -> list[dict[str, Any]]:
    """Load immutable .review/reviews/round_*.json history; fail closed on corrupt JSON."""
    render_ptr = run_dir / "render_report.json"
    if render_ptr.is_file():
        _load_json_strict(render_ptr, "render_report.json")

    reviews_dir = run_dir / ".review" / "reviews"
    if not reviews_dir.is_dir():
        return []
    rounds: list[dict[str, Any]] = []
    for rfile in sorted(reviews_dir.glob("round_*.json")):
        rounds.append(_load_json_strict(rfile, rfile.name))
    return rounds


def _extract_hashes(evidence: Any, item: dict[str, Any]) -> set[str]:
    found: set[str] = set()
    if isinstance(evidence, str):
        found.update(m.lower() for m in _SHA256_HEX_RE.findall(evidence))
    elif isinstance(evidence, dict):
        for val in evidence.values():
            if isinstance(val, str):
                found.update(m.lower() for m in _SHA256_HEX_RE.findall(val))
            elif isinstance(val, list):
                for sub in val:
                    if isinstance(sub, str):
                        found.update(m.lower() for m in _SHA256_HEX_RE.findall(sub))
    extra = item.get("evidence_png_sha256")
    if isinstance(extra, str) and _SHA256_HEX_RE.fullmatch(extra.strip()):
        found.add(extra.strip().lower())
    return found


def _mentions_contact_sheet(evidence: Any) -> bool:
    raw = evidence if isinstance(evidence, str) else json.dumps(evidence, ensure_ascii=False)
    return "contact-sheet" in raw.lower()


def _normalize_check_map(
    raw_checks: Any,
    expected_ids: list[str],
    valid_statuses: set[str],
    label: str,
    *,
    require_all_on_pass: bool,
    overall_verdict: str | None,
) -> dict[str, dict[str, Any]]:
    if raw_checks is None:
        if require_all_on_pass and overall_verdict == "PASS":
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"{label} must be provided when overall_verdict is 'PASS'.",
            )
        return {}

    parsed: dict[str, dict[str, Any]] = {}
    if isinstance(raw_checks, dict):
        items = list(raw_checks.items())
    elif isinstance(raw_checks, list):
        items = []
        for entry in raw_checks:
            if not isinstance(entry, dict) or not entry.get("id"):
                raise EngineError("INVALID_REVIEW_REPORT", f"{label} list entries must have 'id'.")
            items.append((str(entry["id"]), entry))
    else:
        raise EngineError("INVALID_REVIEW_REPORT", f"{label} must be a dict or list.")

    for cid, val in items:
        if isinstance(val, str):
            status = val.strip()
            note = ""
        elif isinstance(val, dict):
            status = str(val.get("status", "")).strip()
            note = str(val.get("reason") or val.get("note") or "").strip()
        else:
            raise EngineError("INVALID_REVIEW_REPORT", f"{label}.{cid} must be a status string or object.")
        if status not in valid_statuses:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"{label}.{cid} has invalid status {status!r}; expected {sorted(valid_statuses)}.",
            )
        parsed[str(cid)] = {"status": status, **({"reason": note} if note else {})}

    if overall_verdict == "PASS":
        if require_all_on_pass:
            missing = [eid for eid in expected_ids if eid not in parsed]
            if missing:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"{label} missing required checks for PASS verdict: {missing}.",
                )
        for cid, entry in parsed.items():
            st = entry["status"]
            if st == "NOT_APPLICABLE":
                if not entry.get("reason"):
                    raise EngineError(
                        "INVALID_REVIEW_REPORT",
                        f"{label}.{cid} is NOT_APPLICABLE without a justification reason.",
                    )
            elif st != "PASS":
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"{label}.{cid} is {st!r}; overall_verdict='PASS' requires PASS (or justified NOT_APPLICABLE).",
                )
    return parsed


def _is_strict_mode(report_payload: dict[str, Any], strict: bool) -> bool:
    if strict:
        return True
    sv = str(report_payload.get("schema_version", "1.0"))
    try:
        major = int(sv.split(".", 1)[0])
    except ValueError:
        major = 1
    if major >= 2:
        return True
    if report_payload.get("export_sha256") is not None or report_payload.get("render_sha256") is not None:
        return True
    return False


def _load_prior_page_png_map(run_dir: Path, prev_round: dict[str, Any]) -> dict[str, str] | None:
    raw_map = prev_round.get("page_png_hashes")
    if isinstance(raw_map, dict) and raw_map:
        return {str(k): str(v).lower() for k, v in raw_map.items()}
    prev_render_sha = prev_round.get("render_sha256")
    renders_dir = run_dir / ".review" / "renders"
    if prev_render_sha and renders_dir.is_dir():
        for rr_file in sorted(renders_dir.glob("*/render_report.json")):
            rr_doc = _load_json_strict(rr_file, rr_file.name)
            if rr_doc.get("render_sha256") == prev_render_sha:
                return {
                    str(p["page_id"]): str(p["png_sha256"]).lower()
                    for p in rr_doc.get("pages", [])
                    if isinstance(p, dict) and p.get("page_id") and p.get("png_sha256")
                }
    return None


def _load_active_patch_receipts(run_dir: Path) -> list[dict[str, Any]]:
    patches_dir = run_dir / ".review" / "patches"
    if not patches_dir.is_dir():
        return []
    receipts: list[dict[str, Any]] = []
    for rfile in sorted(patches_dir.glob("*/receipt.json")):
        rec = _load_json_strict(rfile, rfile.name)
        if rec.get("rolled_back") is not True:
            receipts.append(rec)
    return receipts


_ROUNDTRIP_SLIDE_RE = re.compile(r"^slide_(\d+)(?:\.svg)?$", re.IGNORECASE)


def _normalize_patched_slide_ids(raw_slides: Any, ordered_slide_ids: list[str]) -> set[str]:
    """Normalize patched_slides entries (including roundtrip slide_02.svg / slide_02) to plan page_ids."""
    if not isinstance(raw_slides, list):
        return set()
    normalized: set[str] = set()
    for entry in raw_slides:
        val = str(entry or "").strip()
        if not val:
            continue
        m = _ROUNDTRIP_SLIDE_RE.match(val)
        if m:
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(ordered_slide_ids):
                normalized.add(ordered_slide_ids[idx])
            elif idx >= 0:
                normalized.add(f"p{idx + 1:02d}")
        else:
            normalized.add(val)
    return normalized


def _validate_coverage(
    coverage: Any,
    valid_page_ids: set[str],
    history: list[dict[str, Any]],
    fatal_gates_map: dict[str, dict[str, Any]],
    run_dir: Path,
    page_png_map: dict[str, str],
) -> None:
    if coverage is None:
        return
    if not isinstance(coverage, dict):
        raise EngineError("INVALID_REVIEW_REPORT", "coverage must be a JSON object.")
    reviewed = coverage.get("reviewed_pages", [])
    if not isinstance(reviewed, list) or any(str(p) not in valid_page_ids for p in reviewed):
        raise EngineError("INVALID_REVIEW_REPORT", "coverage.reviewed_pages contains unknown page_id.")

    carried = coverage.get("carried_forward_pages", [])
    if carried:
        if not isinstance(carried, list):
            raise EngineError("INVALID_REVIEW_REPORT", "coverage.carried_forward_pages must be a list.")
        if not history:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                "coverage.carried_forward_pages requires a prior review round.",
            )
        prior_png_map = _load_prior_page_png_map(run_dir, history[-1])
        for entry in carried:
            if not isinstance(entry, dict) or not entry.get("page_id") or not entry.get("prev_png_sha256"):
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "Each carried_forward_pages entry requires page_id and explicit prev_png_sha256.",
                )
            pid = str(entry["page_id"])
            if pid not in valid_page_ids:
                raise EngineError("INVALID_REVIEW_REPORT", f"Unknown carried_forward page_id: {entry['page_id']}")
            prev_sha = str(entry["prev_png_sha256"]).strip().lower()
            cur_sha = page_png_map.get(pid)
            if not cur_sha or prev_sha != cur_sha:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"carried_forward_pages[{pid}] prev_png_sha256 does not match current render_report.json.",
                )
            if prior_png_map is None or prior_png_map.get(pid) != prev_sha:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"carried_forward_pages[{pid}] prev_png_sha256 does not match prior review/render png_sha256.",
                )

    if coverage.get("quantitative_or_takeaway_changed"):
        for gate_id in ("G1", "G4"):
            g_status = (fatal_gates_map.get(gate_id) or {}).get("status")
            if g_status != "PASS":
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"quantitative_or_takeaway_changed requires {gate_id}=='PASS', got {g_status!r}.",
                )


def save_review_report(
    workspace_root: str | Path,
    run_id: str,
    report_payload: Any,
    *,
    strict: bool = False,
) -> dict[str, Any]:
    """Validate and persist blind review Adoption Table into immutable round_NNN.json and review_report.json."""
    rdir = _run_dir_for(workspace_root, run_id)
    state = _load_json_strict(rdir / "run_state.json", "run_state.json")

    if not isinstance(report_payload, dict):
        raise EngineError("INVALID_REVIEW_REPORT", "Review report must be a JSON object.")
    is_isolated = report_payload.get("is_isolated")
    if not isinstance(is_isolated, bool):
        raise EngineError("INVALID_REVIEW_REPORT", "review_report.is_isolated must be a strict boolean.")
    findings = report_payload.get("findings")
    if not isinstance(findings, list):
        raise EngineError("INVALID_REVIEW_REPORT", "review_report.findings must be a list.")

    rules = load_review_rules()["review_rules"]
    valid_categories = set(rules["categories"])
    valid_severities = set(rules["severities"])
    valid_decisions = set(rules["decisions"])
    valid_statuses = set(rules["statuses"])
    valid_check_statuses = set(rules["check_statuses"])
    expected_gates = [g["id"] for g in rules["fatal_gates"]]
    expected_passes = [p["id"] for p in rules["five_passes"]]

    strict_mode = _is_strict_mode(report_payload, strict)
    history = load_review_history(rdir) if strict_mode else []

    export_sha: str | None = None
    render_sha: str | None = None
    revision = int(state.get("revision", 1))
    page_png_map: dict[str, str] = {}
    valid_page_ids: set[str] = set()
    ordered_slide_ids: list[str] = []

    if strict_mode:
        if state.get("qa_passed") is not True:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                "Strict review requires qa_passed == true before saving review_report.json.",
            )
        bm_path = rdir / "build_manifest.json"
        qa_path = rdir / "qa_report.json"
        rr_path = rdir / "render_report.json"
        if not bm_path.is_file() or not qa_path.is_file():
            raise EngineError("INVALID_REVIEW_REPORT", "Missing build_manifest.json or qa_report.json.")
        if not rr_path.is_file():
            raise EngineError("INVALID_REVIEW_REPORT", "Missing render_report.json for strict review.")

        manifest = _load_json_strict(bm_path, "build_manifest.json")
        ordered_slide_ids = [
            str(s["slide_id"])
            for s in manifest.get("ordered_slides", [])
            if isinstance(s, dict) and s.get("slide_id")
        ]
        qa_rep = _load_json_strict(qa_path, "qa_report.json")
        render_rep = _load_json_strict(rr_path, "render_report.json")

        if manifest.get("stale") or qa_rep.get("stale") or qa_rep.get("status") != "PASS":
            raise EngineError("INVALID_REVIEW_REPORT", "Build or QA report is stale or not PASS.")
        export_sha = str(manifest.get("export_sha256") or "")
        if not export_sha or qa_rep.get("export_sha256") != export_sha:
            raise EngineError("INVALID_REVIEW_REPORT", "qa_report.json export_sha256 does not match build_manifest.json.")
        if report_payload.get("export_sha256") is not None and report_payload.get("export_sha256") != export_sha:
            raise EngineError("INVALID_REVIEW_REPORT", "review_report export_sha256 mismatch against active build.")

        if render_rep.get("status") != "RENDERED" or render_rep.get("delivery_eligible") is not True:
            raise EngineError("INVALID_REVIEW_REPORT", "render_report.json must have status='RENDERED' and delivery_eligible=true.")
        if render_rep.get("export_sha256") != export_sha or int(render_rep.get("revision", -1)) != revision:
            raise EngineError("INVALID_REVIEW_REPORT", "render_report.json is stale for current revision/export.")
        render_sha = str(render_rep.get("render_sha256") or "")
        if not render_sha:
            raise EngineError("INVALID_REVIEW_REPORT", "render_report.json missing render_sha256.")
        if report_payload.get("render_sha256") is not None and report_payload.get("render_sha256") != render_sha:
            raise EngineError("INVALID_REVIEW_REPORT", "review_report render_sha256 mismatch against render_report.json.")

        for p in render_rep.get("pages", []):
            if isinstance(p, dict) and p.get("page_id") and p.get("png_sha256"):
                page_png_map[str(p["page_id"])] = str(p["png_sha256"]).lower()
        valid_page_ids.update(page_png_map.keys())
        plan_path = rdir / "storyline_plan.json"
        plan_doc: dict[str, Any] = {}
        if plan_path.is_file():
            plan_doc = _load_json_strict(plan_path, "storyline_plan.json")
            valid_page_ids.update(str(s["slide_id"]) for s in plan_doc.get("slides", []) if s.get("slide_id"))

        # V6 Layer 4 hard binding: asset lock integrity + per-page PNG evidence + design_language_card compliance
        contract_path = rdir / "design_contract.json"
        contract_doc = _load_json_strict(contract_path, "design_contract.json") if contract_path.is_file() else {}
        frozen_plan_path = rdir / "frozen_plan.json"
        frozen_plan_doc = _load_json_strict(frozen_plan_path, "frozen_plan.json") if frozen_plan_path.is_file() else {}
        snap = load_bundle_snapshot(rdir)
        is_v6_run = (
            contract_doc.get("template_version") == "v6"
            or snap is not None
            or bool(contract_doc.get("template_assets_manifest"))
            or bool(contract_doc.get("s3_sha256"))
            or bool(contract_doc.get("design_language_card_sha256"))
            or bool(state.get("template_assets_manifest"))
            or bool(state.get("template_assets_bundle_sha256"))
            or bool(state.get("s3_sha256"))
            or bool(state.get("design_language_card_sha256"))
            or bool(plan_doc.get("s3_sha256"))
            or bool(plan_doc.get("design_language_card_sha256"))
            or bool(frozen_plan_doc.get("template_assets_manifest"))
            or bool(frozen_plan_doc.get("s3_sha256"))
            or bool(frozen_plan_doc.get("design_language_card_sha256"))
        )
        if is_v6_run:
            if snap is None:
                raise EngineError(
                    "TEMPLATE_ASSET_DRIFT",
                    "Missing template_assets_manifest.json snapshot for V6 strict review.",
                )
            tdir = resolve_template_dir(str(contract_doc.get("template_alias") or state.get("template_alias", "")))
            verify_bundle(tdir, snap)
            if state.get("template_assets_bundle_sha256") and state["template_assets_bundle_sha256"] != snap.get("bundle_sha256"):
                raise EngineError(
                    "TEMPLATE_ASSET_DRIFT",
                    "Run state template_assets_bundle_sha256 does not match frozen asset snapshot.",
                )

            planned_ids = [str(s["slide_id"]) for s in plan_doc.get("slides", []) if isinstance(s, dict) and s.get("slide_id")]
            missing_pngs = [pid for pid in planned_ids if pid not in page_png_map]
            if missing_pngs:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"V6 strict review requires per-page PNG evidence for all planned slides; missing {missing_pngs}.",
                )
            for p in render_rep.get("pages", []):
                if isinstance(p, dict) and p.get("png_path"):
                    if not Path(str(p["png_path"])).is_file():
                        raise EngineError(
                            "INVALID_REVIEW_REPORT",
                            f"Rendered PNG evidence file missing on disk: {p['png_path']}",
                        )
            raw_png_hashes = report_payload.get("page_png_hashes")
            if not isinstance(raw_png_hashes, dict) or not raw_png_hashes:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "V6 strict review requires non-empty page_png_hashes matching rendered PNGs.",
                )
            submitted_hashes = {str(k): str(v).lower() for k, v in raw_png_hashes.items()}
            if submitted_hashes != page_png_map:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "review_report page_png_hashes are stale or mismatch current render_report.json.",
                )

            dlc = contract_doc.get("design_language_card") or {}
            expected_dlc_sha = str(contract_doc.get("design_language_card_sha256") or "") or canonical_sha256(dlc)
            submitted_dlc_sha = report_payload.get("design_language_card_sha256")
            if not isinstance(submitted_dlc_sha, str) or not submitted_dlc_sha.strip() or submitted_dlc_sha != expected_dlc_sha:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "V6 strict review requires matching design_language_card_sha256.",
                )
            expected_s3_sha = str(contract_doc.get("s3_sha256") or "")
            submitted_s3_sha = report_payload.get("s3_sha256")
            if not isinstance(submitted_s3_sha, str) or not submitted_s3_sha.strip() or submitted_s3_sha != expected_s3_sha:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "V6 strict review requires matching s3_sha256.",
                )
            dlc_comp = report_payload.get("design_language_compliance")
            if dlc_comp is None:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "V6 strict review requires design_language_compliance.",
                )
            is_compliant = (
                dlc_comp is True
                or (
                    isinstance(dlc_comp, dict)
                    and dlc_comp.get("compliant") is True
                    and str(dlc_comp.get("status", "PASS")).upper() == "PASS"
                )
            )
            if not is_compliant:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "V6 strict review requires design_language_compliance with compliant=True.",
                )
            if report_payload.get("overall_verdict") == "PASS" and manifest.get("shell_bound") is False:
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    "overall_verdict='PASS' rejected: V6 build_manifest is not shell_bound.",
                )

    overall_verdict = report_payload.get("overall_verdict")
    fatal_gates_map = _normalize_check_map(
        report_payload.get("fatal_gates"),
        expected_gates,
        valid_check_statuses,
        "fatal_gates",
        require_all_on_pass=strict_mode,
        overall_verdict=overall_verdict,
    )
    five_passes_map = _normalize_check_map(
        report_payload.get("five_passes"),
        expected_passes,
        valid_check_statuses,
        "five_passes",
        require_all_on_pass=strict_mode,
        overall_verdict=overall_verdict,
    )
    if strict_mode:
        _validate_coverage(report_payload.get("coverage"), valid_page_ids, history, fatal_gates_map, rdir, page_png_map)

    default_status_for_decision = {"accept": "accepted", "reject": "rejected", "needs_user": "needs_user"}
    norm_findings: list[dict[str, Any]] = []
    submitted_keys: set[str] = set()

    for idx, item in enumerate(findings):
        if not isinstance(item, dict):
            raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} must be an object.")
        page_id = item.get("page_id")
        if not isinstance(page_id, str) or not page_id.strip():
            raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} requires non-empty page_id.")
        pid = page_id.strip()
        if strict_mode and pid != "deck" and pid not in valid_page_ids:
            raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} unknown page_id {pid!r}.")

        category = str(item.get("category", "")).strip()
        if category not in valid_categories:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"Finding #{idx} invalid category {category!r}; expected {sorted(valid_categories)}.",
            )
        issue = item.get("issue")
        if not isinstance(issue, str) or not issue.strip():
            raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} requires non-empty issue.")
        decision = str(item.get("decision", "")).strip()
        if decision not in valid_decisions:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"Finding #{idx} invalid decision {decision!r}; expected {sorted(valid_decisions)}.",
            )
        reason = item.get("reason")
        if not isinstance(reason, str) or not reason.strip():
            raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} requires non-empty reason.")

        severity = str(item.get("severity", "medium")).strip()
        if strict_mode and "severity" not in item:
            raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} requires severity in strict mode.")
        if severity not in valid_severities:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"Finding #{idx} invalid severity {severity!r}; expected {sorted(valid_severities)}.",
            )

        status = str(item.get("status") or default_status_for_decision[decision]).strip()
        if status not in valid_statuses:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"Finding #{idx} invalid status {status!r}; expected {sorted(valid_statuses)}.",
            )

        fid = str(item.get("finding_id") or "").strip()
        if not fid:
            fid = f"f_{canonical_sha256({'idx': idx, 'page_id': pid, 'category': category, 'issue': issue.strip()})[:10]}"
        fp = str(item.get("finding_fingerprint") or "").strip()
        if not fp:
            fp = canonical_sha256({"page_id": pid, "category": category, "issue": issue.strip().lower()})[:16]

        if strict_mode:
            evidence = item.get("evidence")
            if not evidence:
                raise EngineError("INVALID_REVIEW_REPORT", f"Finding #{idx} requires evidence in strict mode.")
            cited_hashes = _extract_hashes(evidence, item)
            gate_ref = str(item.get("fatal_gate") or item.get("gate") or "").strip().upper()
            if _mentions_contact_sheet(evidence) and (
                status == "resolved" or gate_ref in {"G1", "G2", "G3"} or not cited_hashes
            ):
                raise EngineError(
                    "INVALID_REVIEW_REPORT",
                    f"Finding #{idx} cannot use contact-sheet.png as sole evidence or for G1..G3 / resolved.",
                )
            if pid == "deck":
                valid_deck_hashes = set(page_png_map.values())
                if not (cited_hashes & valid_deck_hashes):
                    raise EngineError(
                        "INVALID_REVIEW_REPORT",
                        f"Finding #{idx} (page_id='deck') must cite concrete slide PNG sha256 from render_report.json.",
                    )
            else:
                expected_png_sha = page_png_map.get(pid)
                if not expected_png_sha or expected_png_sha not in cited_hashes:
                    raise EngineError(
                        "INVALID_REVIEW_REPORT",
                        f"Finding #{idx} evidence must cite current render PNG sha256 for page '{pid}'.",
                    )

        ev_png_sha = str(item.get("evidence_png_sha256") or "").strip().lower()
        if not ev_png_sha and strict_mode and history:
            for prev_rnd in history:
                for pf in prev_rnd.get("findings", []):
                    if not isinstance(pf, dict):
                        continue
                    if (pf.get("finding_id") == fid or (fp and pf.get("finding_fingerprint") == fp)) and pf.get("page_id") == pid:
                        cand = str(pf.get("evidence_png_sha256") or "").strip().lower()
                        if not cand and isinstance(prev_rnd.get("page_png_hashes"), dict):
                            cand = str(prev_rnd["page_png_hashes"].get(pid) or "").strip().lower()
                        if cand:
                            ev_png_sha = cand
                            break
                if ev_png_sha:
                    break

        norm_item = {
            **item,
            "finding_id": fid,
            "finding_fingerprint": fp,
            "page_id": pid,
            "category": category,
            "severity": severity,
            "decision": decision,
            "status": status,
            **({"evidence_png_sha256": ev_png_sha} if ev_png_sha else {}),
        }
        norm_findings.append(norm_item)
        submitted_keys.add(fid)
        submitted_keys.add(fp)

    # Carry forward unresolved findings from the previous round (strict mode).
    carried_count = 0
    if strict_mode and history:
        prev_round = history[-1]
        for prev_f in prev_round.get("findings", []):
            if not isinstance(prev_f, dict):
                continue
            if prev_f.get("status") not in _UNRESOLVED_STATUSES:
                continue
            pfid = str(prev_f.get("finding_id") or "")
            pfp = str(prev_f.get("finding_fingerprint") or "")
            if pfid in submitted_keys or (pfp and pfp in submitted_keys):
                continue
            norm_findings.append({**prev_f, "carried_forward": True})
            carried_count += 1

    # Detect fingerprint oscillation ONLY on newly submitted/reopened findings (never passive carry-forward).
    oscillation_detected = False
    if strict_mode and history:
        active_receipts = _load_active_patch_receipts(rdir)
        prior_resolved_fps = {
            str(f.get("finding_fingerprint"))
            for rnd in history
            for f in rnd.get("findings", [])
            if isinstance(f, dict)
            and f.get("finding_fingerprint")
            and f.get("status") in _POST_PATCH_STATUSES
        }
        for rnd in history:
            rnd_rev = int(rnd.get("revision", 0))
            later_receipts = [
                rec for rec in active_receipts if int(rec.get("new_revision", 0)) > rnd_rev
            ]
            if not later_receipts:
                continue
            for f in rnd.get("findings", []):
                if not isinstance(f, dict) or not f.get("finding_fingerprint") or f.get("decision") != "accept":
                    continue
                f_pid = str(f.get("page_id") or "")
                f_fid = str(f.get("finding_id") or "")
                matched = False
                for rec in later_receipts:
                    rec_fids = [str(x) for x in (rec.get("finding_ids") or []) if str(x)]
                    if rec_fids:
                        if f_fid and f_fid in rec_fids:
                            matched = True
                            break
                    else:
                        if f_pid and f_pid in _normalize_patched_slide_ids(
                            rec.get("patched_slides"), ordered_slide_ids
                        ):
                            matched = True
                            break
                if matched:
                    prior_resolved_fps.add(str(f["finding_fingerprint"]))

        for nf in norm_findings:
            if nf.get("carried_forward"):
                continue
            if nf.get("status") in {"open", "accepted", "regressed"} and nf.get("finding_fingerprint") in prior_resolved_fps:
                oscillation_detected = True
                if nf.get("status") in {"open", "accepted"}:
                    nf["status"] = "regressed"

    if strict_mode:
        verify_review_rework_evidence(
            rdir,
            render_rep,
            norm_findings,
            overall_verdict=overall_verdict,
            diff_fn=diff_render_pages,
        )

    if strict_mode and overall_verdict == "PASS":
        blocking = [
            nf
            for nf in norm_findings
            if nf.get("status") in _UNRESOLVED_STATUSES
            and (nf.get("severity") in {"fatal", "high"} or nf.get("decision") == "accept")
        ]
        if blocking:
            raise EngineError(
                "INVALID_REVIEW_REPORT",
                f"overall_verdict='PASS' rejected: {len(blocking)} unresolved blocking/accepted finding(s) remain.",
            )

    accepted_pages = sorted({nf["page_id"] for nf in norm_findings if nf["decision"] == "accept"})
    accepted_count = sum(1 for nf in norm_findings if nf["decision"] == "accept")
    round_num = len(history) + 1
    max_decision = "PASS" if is_isolated else "READY_FOR_HUMAN"
    review_cap = None if is_isolated else "READY_FOR_HUMAN"

    report_doc = {
        **report_payload,
        "schema_version": "2.0" if strict_mode else "1.0",
        "run_id": run_id,
        "round_number": round_num,
        "revision": revision,
        **({"export_sha256": export_sha} if export_sha else {}),
        **({"render_sha256": render_sha} if render_sha else {}),
        **({"page_png_hashes": page_png_map} if page_png_map else {}),
        "is_isolated": is_isolated,
        "delivery_eligible": bool(strict_mode),
        "max_decision": max_decision,
        "review_cap": review_cap,
        "oscillation_detected": oscillation_detected,
        "carried_forward_count": carried_count,
        **({"fatal_gates": fatal_gates_map} if fatal_gates_map else {}),
        **({"five_passes": five_passes_map} if five_passes_map else {}),
        "findings": norm_findings,
        "accepted_pages": accepted_pages,
        "recorded_at": _utc_now(),
    }
    report_sha = canonical_sha256({k: v for k, v in report_doc.items() if k != "recorded_at"})
    report_doc["report_sha256"] = report_sha

    if strict_mode:
        round_path = rdir / ".review" / "reviews" / f"round_{round_num:03d}.json"
        atomic_write_json(round_path, report_doc)

    out_path = rdir / "review_report.json"
    atomic_write_json(out_path, report_doc)
    return {
        "ok": True,
        "run_id": run_id,
        "round_number": round_num,
        "is_isolated": is_isolated,
        "delivery_eligible": bool(strict_mode),
        "max_decision": max_decision,
        "oscillation_detected": oscillation_detected,
        "carried_forward_count": carried_count,
        "findings_count": len(norm_findings),
        "accepted_count": accepted_count,
        "accepted_pages": accepted_pages,
        "report_path": str(out_path),
        "report_sha256": report_sha,
    }
