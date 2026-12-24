"""Template registry transactions, layered discovery, readiness projection, and human review confirmation gate."""

from __future__ import annotations

import json
import os
import re
import shutil
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

from .attestation import record_attestation, verify_attestation
from .distill_sanitize import sweep_assets
from .errors import EngineError
from .runtime_paths import (
    advisory_file_lock,
    get_builtin_templates_dir,
    get_template_search_dirs,
    get_templates_dir,
    resolve_client_candidate_dir,
    resolve_client_candidates_root,
    validate_client_alias,
)
from .security import atomic_write_json, atomic_write_text, file_sha256, resolve_contained_path
from .template_assets import verify_bundle

_ALIAS_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{1,48}$")
_V6_REV_RE = re.compile(r"^r_(\d{3,})$")

# Explicit built-in allowlist for legacy v4 compatibility; non-allowlisted entries cannot downgrade to legacy_v4.
LEGACY_V4_ALLOWLIST: dict[str, str] = {
    "corp-default": "e6a3840019231c5164978a2b1605c85409bf3a1b9e1c0d82590b02db5fcf6488",
}


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def get_active_templates_dir(templates_dir: Path | None = None) -> Path:
    """Return active writable templates dir (explicit override or runtime_paths.get_templates_dir)."""
    if templates_dir is not None:
        return Path(templates_dir)
    return get_templates_dir()


def registry_path(templates_dir: Path | None = None) -> Path:
    return get_active_templates_dir(templates_dir) / "template_registry.yaml"


def _load_single_registry(rp: Path) -> dict[str, Any]:
    if not rp.is_file():
        return {"version": "1.0", "templates": {}}
    return yaml.safe_load(rp.read_text(encoding="utf-8")) or {"version": "1.0", "templates": {}}


def load_registry(templates_dir: Path | None = None) -> dict[str, Any]:
    """Load template registry (single dir if specified, else layered builtin + data_root merge)."""
    if templates_dir is not None:
        return _load_single_registry(Path(templates_dir) / "template_registry.yaml")

    merged_templates: dict[str, Any] = {}
    version = "1.0"
    for search_dir in reversed(get_template_search_dirs()):
        reg = _load_single_registry(search_dir / "template_registry.yaml")
        if reg.get("version"):
            version = str(reg["version"])
        entries = reg.get("templates")
        if isinstance(entries, dict):
            merged_templates.update(entries)
    return {"version": version, "templates": merged_templates}


def resolve_template_location(alias: str, templates_dir: Path | None = None) -> tuple[Path, str]:
    """Resolve an explicit registered template alias across layered roots; returns (dir, root_kind)."""
    if not alias or not isinstance(alias, str) or not _ALIAS_RE.match(alias):
        raise EngineError("INVALID_PATH", f"Invalid template alias format: {alias!r}")

    search_dirs = [Path(templates_dir)] if templates_dir is not None else get_template_search_dirs()
    builtin_dir = get_builtin_templates_dir()

    for t_root in search_dirs:
        reg = _load_single_registry(t_root / "template_registry.yaml")
        entries = reg.get("templates", {})
        if not isinstance(entries, dict) or alias not in entries:
            continue
        tdir = resolve_contained_path(t_root / alias, [t_root])
        if tdir.exists():
            root_kind = "builtin" if t_root.resolve() == builtin_dir else "data"
            return tdir, root_kind

    raise EngineError("UNKNOWN_TEMPLATE_ALIAS", f"Unregistered template alias: '{alias}'")


def resolve_template_dir(alias: str, templates_dir: Path | None = None) -> Path:
    """Resolve an explicit registered template alias; never guess fuzzily."""
    tdir, _ = resolve_template_location(alias, templates_dir=templates_dir)
    return tdir


def get_template_readiness(
    alias: str,
    entry: dict[str, Any],
    tdir: Path | None = None,
    templates_dir: Path | None = None,
) -> dict[str, Any]:
    """Derive production_state ('legacy_v4' | 'review_pending' | 'production_ready' | 'rejected') from attestation."""
    if not isinstance(entry, dict):
        return {
            "alias": alias,
            "production_state": "review_pending",
            "selectable": False,
            "review_required": True,
        }

    if bool(entry.get("analysis_only")) or entry.get("mode") == "analysis_only":
        return {
            "alias": alias,
            "production_state": "analysis_only",
            "selectable": False,
            "review_required": True,
        }

    v5_rev = str(entry.get("v5_revision") or "")
    if (
        not v5_rev
        and alias in LEGACY_V4_ALLOWLIST
        and entry.get("tokens_hash") == LEGACY_V4_ALLOWLIST[alias]
    ):
        return {
            "alias": alias,
            "production_state": "legacy_v4",
            "selectable": True,
            "review_required": False,
        }

    if not v5_rev:
        return {
            "alias": alias,
            "production_state": "review_pending",
            "selectable": False,
            "review_required": True,
        }

    if tdir is not None:
        tpl_dir = tdir
    else:
        try:
            tpl_dir = resolve_template_dir(alias, templates_dir=templates_dir)
        except EngineError:
            tpl_dir = get_active_templates_dir(templates_dir) / alias

    review_path = tpl_dir / "template_review.json"
    report_path = tpl_dir / "distill_report.json"
    health_path = tpl_dir / "template_health.png"

    if not report_path.is_file() or not health_path.is_file():
        return {
            "alias": alias,
            "production_state": "review_pending",
            "selectable": False,
            "review_required": True,
            "v5_revision": v5_rev,
        }

    try:
        report_doc = json.loads(report_path.read_text(encoding="utf-8"))
        if isinstance(report_doc, dict) and (
            bool(report_doc.get("analysis_only"))
            or report_doc.get("mode") == "analysis_only"
            or report_doc.get("production_state") == "analysis_only"
        ):
            return {
                "alias": alias,
                "production_state": "analysis_only",
                "selectable": False,
                "review_required": True,
                "v5_revision": v5_rev,
            }
    except Exception:
        pass

    actual_health_sha = file_sha256(health_path)
    actual_report_sha = file_sha256(report_path)

    expected_health_sha = entry.get("health_image_sha256")
    expected_report_sha = entry.get("distill_report_sha256")
    if (expected_health_sha and expected_health_sha != actual_health_sha) or (
        expected_report_sha and expected_report_sha != actual_report_sha
    ):
        return {
            "alias": alias,
            "production_state": "review_pending",
            "selectable": False,
            "review_required": True,
            "v5_revision": v5_rev,
        }

    ok, _doc, reason = verify_attestation(
        review_path,
        subject_kind="template",
        subject_sha256=actual_report_sha,
        revision=v5_rev,
    )
    if ok:
        return {
            "alias": alias,
            "production_state": "production_ready",
            "selectable": True,
            "review_required": False,
            "v5_revision": v5_rev,
        }

    if reason == "rejected":
        return {
            "alias": alias,
            "production_state": "rejected",
            "selectable": False,
            "review_required": True,
            "v5_revision": v5_rev,
        }

    return {
        "alias": alias,
        "production_state": "review_pending",
        "selectable": False,
        "review_required": True,
        "v5_revision": v5_rev,
    }


def confirm_template(
    alias: str,
    review_token: str,
    ack_codes: list[str] | None = None,
    reviewer: str = "human",
    templates_dir: Path | None = None,
) -> dict[str, Any]:
    """Validate review_token + thumbnails_rendered + warning acks, and record template_review.json attestation."""
    tdir = resolve_template_dir(alias, templates_dir=templates_dir)
    parts = tdir.parts
    is_client_job_path = any(
        parts[i : i + 2] in (("private", "analysis"), ("private", "source_renders"))
        for i in range(max(0, len(parts) - 1))
    ) or any(
        parts[i] == "clients" and i + 2 < len(parts) and parts[i + 2] == "jobs"
        for i in range(len(parts))
    )
    if is_client_job_path:
        raise EngineError(
            "INVALID_PATH",
            f"Cannot confirm template outside approved templates directory: {tdir}",
            {"alias": alias},
        )

    report_path = tdir / "distill_report.json"
    health_path = tdir / "template_health.png"
    if not report_path.is_file() or not health_path.is_file():
        raise EngineError(
            "TEMPLATE_CORRUPT",
            f"Missing distill_report.json or template_health.png for template '{alias}'.",
        )

    try:
        report = json.loads(report_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise EngineError("TEMPLATE_CORRUPT", f"Invalid distill_report.json for '{alias}': {exc}") from exc

    if (
        bool(report.get("analysis_only"))
        or report.get("mode") == "analysis_only"
        or report.get("production_state") == "analysis_only"
    ):
        raise EngineError(
            "TEMPLATE_NOT_CONFIRMED",
            f"Template '{alias}' is marked analysis_only and cannot be confirmed for production.",
            {"alias": alias},
        )

    skip_render = os.environ.get("PPT_EXPERT_SKIP_HEALTH_RENDER", "").strip() == "1"
    thumbs_rendered = int(report.get("thumbnails_rendered") or 0)
    if thumbs_rendered <= 0 and not skip_render:
        raise EngineError(
            "HEALTH_RENDER_REQUIRED",
            f"Template '{alias}' has thumbnails_rendered={thumbs_rendered}; cannot confirm without rendered health thumbnails.",
            {"alias": alias, "thumbnails_rendered": thumbs_rendered},
        )

    reg = load_registry(templates_dir)
    entry = reg.get("templates", {}).get(alias)
    if not isinstance(entry, dict):
        raise EngineError("UNKNOWN_TEMPLATE_ALIAS", f"Unregistered template alias: '{alias}'")
    if bool(entry.get("analysis_only")) or entry.get("mode") == "analysis_only":
        raise EngineError(
            "TEMPLATE_NOT_CONFIRMED",
            f"Template '{alias}' is marked analysis_only in registry and cannot be confirmed.",
            {"alias": alias},
        )

    v5_rev = str(entry.get("v5_revision") or report.get("v5_revision") or "")
    report_sha = file_sha256(report_path)
    expected_token_sha256 = str(report.get("review_token_sha256") or "")
    required_warning_codes = [
        str(w.get("code") or "").strip()
        for w in (report.get("warnings") or [])
        if isinstance(w, dict) and str(w.get("code") or "").strip()
    ]
    channel = f"human_cli:{reviewer.strip()}" if reviewer and reviewer.strip() else "human_cli"

    review_path = tdir / "template_review.json"
    att_doc = record_attestation(
        review_path,
        subject_kind="template",
        subject_sha256=report_sha,
        revision=v5_rev,
        review_token=review_token,
        expected_token_sha256=expected_token_sha256,
        ack_codes=ack_codes,
        required_warning_codes=required_warning_codes,
        approver_channel=channel,
        decision="approved",
    )
    review_sha = file_sha256(review_path)

    return {
        "ok": True,
        "alias": alias,
        "v5_revision": v5_rev,
        "production_state": "production_ready",
        "selectable": True,
        "confirmed_at": att_doc["attested_at"],
        "attested_at": att_doc["attested_at"],
        "template_review_path": str(review_path),
        "review_sha256": review_sha,
    }


def reject_template(
    alias: str,
    review_token: str | None = None,
    reason: str = "",
    reviewer: str = "human",
    templates_dir: Path | None = None,
) -> dict[str, Any]:
    """Record a rejected decision in template_review.json for the given template alias."""
    tdir = resolve_template_dir(alias, templates_dir=templates_dir)
    report_path = tdir / "distill_report.json"
    if not report_path.is_file():
        raise EngineError(
            "TEMPLATE_CORRUPT",
            f"Missing distill_report.json for template '{alias}'.",
        )
    try:
        report = json.loads(report_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise EngineError("TEMPLATE_CORRUPT", f"Invalid distill_report.json for '{alias}': {exc}") from exc

    reg = load_registry(templates_dir)
    entry = reg.get("templates", {}).get(alias)
    if not isinstance(entry, dict):
        raise EngineError("UNKNOWN_TEMPLATE_ALIAS", f"Unregistered template alias: '{alias}'")
    if bool(entry.get("analysis_only")) or entry.get("mode") == "analysis_only":
        raise EngineError(
            "TEMPLATE_NOT_CONFIRMED",
            f"Template '{alias}' is marked analysis_only in registry and cannot be confirmed.",
            {"alias": alias},
        )

    v5_rev = str(entry.get("v5_revision") or report.get("v5_revision") or "")
    report_sha = file_sha256(report_path)
    channel = f"human_cli:{reviewer.strip()}" if reviewer and reviewer.strip() else "human_cli"
    reason_str = str(reason or "").strip()

    review_path = tdir / "template_review.json"
    if review_token is not None:
        expected_token_sha256 = str(report.get("review_token_sha256") or "")
        att_doc = record_attestation(
            review_path,
            subject_kind="template",
            subject_sha256=report_sha,
            revision=v5_rev,
            review_token=review_token,
            expected_token_sha256=expected_token_sha256,
            ack_codes=None,
            required_warning_codes=None,
            approver_channel=channel,
            decision="rejected",
        )
        if reason_str:
            att_doc["reason"] = reason_str
            atomic_write_json(review_path, att_doc)
        attested_at = att_doc["attested_at"]
    else:
        attested_at = _utc_now()
        doc = {
            "schema_version": "1.0",
            "subject_kind": "template",
            "subject_sha256": report_sha,
            "revision": v5_rev,
            "approver_channel": channel,
            "ack_codes": [],
            "decision": "rejected",
            "reason": reason_str,
            "attested_at": attested_at,
        }
        atomic_write_json(review_path, doc)

    return {
        "ok": True,
        "alias": alias,
        "v5_revision": v5_rev,
        "production_state": "rejected",
        "selectable": False,
        "reason": reason_str,
        "attested_at": attested_at,
        "template_review_path": str(review_path),
    }


def allocate_candidate_revision(
    alias: str,
    templates_dir: Path | None = None,
) -> tuple[str, Path]:
    """Allocate the next monotonic candidate revision (r_001, r_002, ...) under clients/<alias>/candidates/."""
    validate_client_alias(alias)
    cands_root = resolve_client_candidates_root(alias)
    cands_root.mkdir(parents=True, exist_ok=True)

    max_num = 0
    for child in cands_root.iterdir():
        if child.is_dir():
            m = _V6_REV_RE.match(child.name)
            if m:
                max_num = max(max_num, int(m.group(1)))

    reg = _load_single_registry(registry_path(templates_dir))
    entry = reg.get("templates", {}).get(alias)
    if isinstance(entry, dict):
        for key in ("active_revision", "v5_revision"):
            val = str(entry.get(key) or "")
            m = _V6_REV_RE.match(val)
            if m:
                max_num = max(max_num, int(m.group(1)))

    rev = f"r_{max_num + 1:03d}"
    cand_dir = resolve_client_candidate_dir(alias, rev)
    cand_dir.mkdir(parents=True, exist_ok=True)
    return rev, cand_dir


def confirm_v6_template(
    alias: str,
    revision: str,
    token: str,
    ack_codes: list[str] | None = None,
    expected_base_revision: str | None = None,
    *,
    reviewer: str = "human",
    force: bool = False,
    templates_dir: Path | None = None,
    _fail_after_swap_for_test: bool = False,
) -> dict[str, Any]:
    """Verify V6 candidate gate, token, acks, and base revision, then atomically promote to production_ready."""
    validate_client_alias(alias)
    if not isinstance(revision, str) or not _V6_REV_RE.match(revision.strip()):
        raise EngineError("INVALID_PATH", f"Invalid V6 candidate revision format: {revision!r}")
    rev = revision.strip()

    active_dir = get_active_templates_dir(templates_dir)
    active_dir.mkdir(parents=True, exist_ok=True)
    lock_path = active_dir / ".registry.lock"

    with advisory_file_lock(lock_path):
        cand_dir = resolve_client_candidate_dir(alias, rev)
        if not cand_dir.is_dir():
            raise EngineError(
                "UNKNOWN_TEMPLATE_ALIAS",
                f"Candidate revision '{rev}' not found for alias '{alias}'.",
                {"alias": alias, "revision": rev},
            )

        report_path = cand_dir / "distill_report.json"
        health_path = cand_dir / "template_health.png"
        if not report_path.is_file() or not health_path.is_file():
            raise EngineError(
                "TEMPLATE_CORRUPT",
                f"Candidate '{alias}/{rev}' missing distill_report.json or template_health.png.",
                {"alias": alias, "revision": rev},
            )

        try:
            report = json.loads(report_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise EngineError("TEMPLATE_CORRUPT", f"Invalid distill_report.json: {exc}") from exc

        if report.get("alias") != alias:
            raise EngineError(
                "JOB_SCOPE_MISMATCH",
                f"Candidate report alias {report.get('alias')!r} does not match '{alias}'.",
                {"expected_alias": alias, "actual_alias": report.get("alias")},
            )

        if (
            bool(report.get("analysis_only"))
            or report.get("mode") == "analysis_only"
            or report.get("production_state") == "analysis_only"
        ):
            raise EngineError(
                "TEMPLATE_NOT_CONFIRMED",
                f"Candidate '{alias}/{rev}' is marked analysis_only and cannot be promoted.",
                {"alias": alias, "revision": rev},
            )

        gate = report.get("gate") or {}
        red_flags = list(gate.get("red_flags") or report.get("red_flags") or [])
        if gate.get("status") == "red" or red_flags:
            raise EngineError(
                "TEMPLATE_RED_FLAGS",
                f"Candidate '{alias}/{rev}' has red flags and cannot be confirmed or acknowledged.",
                {"alias": alias, "revision": rev, "red_flags": red_flags},
            )

        skip_render = os.environ.get("PPT_EXPERT_SKIP_HEALTH_RENDER", "").strip() == "1"
        thumbs_rendered = int(report.get("thumbnails_rendered") or 0)
        if thumbs_rendered <= 0 and not skip_render:
            raise EngineError(
                "HEALTH_RENDER_REQUIRED",
                f"Candidate '{alias}/{rev}' has thumbnails_rendered={thumbs_rendered}; cannot confirm.",
                {"alias": alias, "revision": rev, "thumbnails_rendered": thumbs_rendered},
            )

        reg_file = registry_path(templates_dir)
        reg = _load_single_registry(reg_file)
        reg_templates = reg.setdefault("templates", {})
        existing_entry = reg_templates.get(alias)
        current_rev: str | None = None
        if isinstance(existing_entry, dict):
            raw_cur = existing_entry.get("active_revision") or existing_entry.get("v5_revision")
            current_rev = str(raw_cur) if raw_cur else None

        if expected_base_revision is not None:
            exp_base = expected_base_revision.strip() or None
            if current_rev != exp_base:
                raise EngineError(
                    "REVISION_CONFLICT",
                    f"Base revision conflict for '{alias}': expected {exp_base!r}, active is {current_rev!r}.",
                    {"alias": alias, "expected_base_revision": exp_base, "active_revision": current_rev},
                )
        elif current_rev == rev:
            raise EngineError(
                "REVISION_CONFLICT",
                f"Revision '{rev}' is already active for '{alias}'.",
                {"alias": alias, "revision": rev},
            )

        required_codes = list(gate.get("required_ack_codes") or [])
        for w in (report.get("warnings") or []):
            if isinstance(w, dict) and str(w.get("code") or "").strip():
                if str(w.get("severity") or "warning").lower() == "info":
                    continue
                required_codes.append(str(w["code"]).strip())
        required_codes = sorted(set(required_codes))

        report_sha = file_sha256(report_path)
        health_sha = file_sha256(health_path)
        expected_token_sha256 = str(report.get("review_token_sha256") or "")
        channel = f"human_cli:{reviewer.strip()}" if reviewer and reviewer.strip() else "human_cli"

        # Pre-promotion asset integrity & zero-leakage sweep on candidate (zero write to production on failure)
        clean_cand = cand_dir / "clean_template.pptx"
        if not clean_cand.is_file():
            raise EngineError(
                "TEMPLATE_ASSET_DRIFT",
                f"Candidate '{alias}/{rev}' missing clean_template.pptx.",
                {"alias": alias, "revision": rev},
            )
        expected_clean_sha = str(report.get("clean_template_sha256") or "").strip()
        actual_clean_sha = file_sha256(clean_cand)
        if not expected_clean_sha or actual_clean_sha != expected_clean_sha:
            raise EngineError(
                "TEMPLATE_ASSET_DRIFT",
                f"Candidate '{alias}/{rev}' clean_template.pptx SHA-256 mismatch against distill_report.json.",
                {
                    "alias": alias,
                    "revision": rev,
                    "expected_sha256": expected_clean_sha,
                    "actual_sha256": actual_clean_sha,
                },
            )

        cand_manifest_path = cand_dir / "template_assets_manifest.json"
        if cand_manifest_path.is_file():
            try:
                cand_manifest = json.loads(cand_manifest_path.read_text(encoding="utf-8"))
            except json.JSONDecodeError as exc:
                raise EngineError("TEMPLATE_ASSET_DRIFT", f"Corrupt template_assets_manifest.json: {exc}") from exc
            verify_bundle(cand_dir, cand_manifest)
        if isinstance(report.get("template_assets_manifest"), dict):
            verify_bundle(cand_dir, report["template_assets_manifest"])

        sweep_targets: list[Path] = [clean_cand]
        rep_pages_dir = cand_dir / "representative_pages"
        if rep_pages_dir.is_dir():
            sweep_targets.extend(sorted(rep_pages_dir.glob("*.svg")))
        sweep_assets(sweep_targets)

        staging_root = active_dir / ".staging"
        staging_root.mkdir(parents=True, exist_ok=True)
        stage_dir = staging_root / f"promote_{alias}_{rev}_{uuid.uuid4().hex[:8]}"
        backup_dir = staging_root / f"backup_{alias}_{uuid.uuid4().hex[:8]}"
        prod_dir = resolve_contained_path(active_dir / alias, [active_dir])

        try:
            shutil.copytree(cand_dir, stage_dir, ignore=shutil.ignore_patterns(".staging*", "*.tmp"))
            review_path = stage_dir / "template_review.json"
            att_doc = record_attestation(
                review_path,
                subject_kind="template",
                subject_sha256=report_sha,
                revision=rev,
                review_token=token,
                expected_token_sha256=expected_token_sha256,
                ack_codes=ack_codes,
                required_warning_codes=required_codes,
                approver_channel=channel,
                decision="approved",
                alias=alias,
            )

            clean_tpl = stage_dir / "clean_template.pptx"
            clean_sha = file_sha256(clean_tpl) if clean_tpl.is_file() else str(report.get("clean_template_sha256") or "")

            new_entry: dict[str, Any] = dict(existing_entry) if isinstance(existing_entry, dict) else {}
            new_entry.update(
                {
                    "alias": alias,
                    "v5_revision": rev,
                    "active_revision": rev,
                    "production_state": "production_ready",
                    "analysis_only": False,
                    "distill_report_sha256": report_sha,
                    "health_image_sha256": health_sha,
                    "clean_template_sha256": clean_sha,
                    "tokens_hash": str(report.get("tokens_hash") or new_entry.get("tokens_hash") or ""),
                    "geometry_hash": str(report.get("geometry_hash") or new_entry.get("geometry_hash") or ""),
                    "promoted_at": att_doc["attested_at"],
                }
            )
            reg_templates[alias] = new_entry

            # Atomic swap + rollback on failure
            swapped = False
            if prod_dir.exists():
                os.replace(prod_dir, backup_dir)
                swapped = True
            try:
                os.replace(stage_dir, prod_dir)
                if _fail_after_swap_for_test:
                    raise OSError("Simulated promotion failure for rollback test.")
                atomic_write_text(reg_file, yaml.safe_dump(reg, sort_keys=False, allow_unicode=True))
            except Exception as exc:
                if prod_dir.exists():
                    shutil.rmtree(prod_dir, ignore_errors=True)
                if swapped and backup_dir.exists():
                    os.replace(backup_dir, prod_dir)
                raise EngineError(
                    "DISTILL_FAILED",
                    f"Candidate promotion failed and rolled back cleanly: {exc}",
                    {"alias": alias, "revision": rev, "force": force},
                ) from exc

            if backup_dir.exists():
                shutil.rmtree(backup_dir, ignore_errors=True)

            return {
                "ok": True,
                "alias": alias,
                "revision": rev,
                "v5_revision": rev,
                "active_revision": rev,
                "previous_revision": current_rev,
                "production_state": "production_ready",
                "selectable": True,
                "confirmed_at": att_doc["attested_at"],
                "distill_report_sha256": report_sha,
                "clean_template_sha256": clean_sha,
                "template_dir": str(prod_dir),
                "template_review_path": str(prod_dir / "template_review.json"),
            }
        finally:
            if stage_dir.exists():
                shutil.rmtree(stage_dir, ignore_errors=True)
