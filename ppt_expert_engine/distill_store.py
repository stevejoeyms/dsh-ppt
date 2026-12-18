"""Client-scoped atomic checkpoint store and deterministic resume state machine for V6 distillation."""

from __future__ import annotations

import os
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Sequence

from .distill_schemas import (
    KNOWN_DOCUMENT_KINDS,
    SCHEMA_VERSION,
    safe_json_dumps,
    safe_json_loads,
    validate_document,
)
from .errors import EngineError
from .runtime_paths import advisory_file_lock, resolve_client_job_dir
from .security import canonical_sha256, file_sha256

DEFAULT_STAGE_ORDER: tuple[str, ...] = (
    "s0_preflight",
    "page_index",
    "s1_triage",
    "s2_catalog",
    "s3_prep",
    "preview",
)

V6_PRODUCTION_STAGE_ORDER: tuple[str, ...] = (
    "s0_preflight",
    "page_index",
    "s1_triage",
    "s2_catalog",
    "s3_prep",
    "s3_semantics",
    "s4_cleaning",
    "s5_theme_check",
    "s6_preview",
)

RERUN_DEPENDENCIES: dict[str, tuple[str, ...]] = {
    "R-COLOR": ("s5_theme_check", "s6_preview"),
    "R-SLIDE": ("s4_cleaning", "s5_theme_check", "s6_preview"),
    "R-TRACK": ("s4_cleaning", "s6_preview"),
    "R-TABOO": ("s3_semantics", "s4_cleaning", "s5_theme_check", "s6_preview"),
}


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _ensure_same_volume_staging(job_dir: Path) -> Path:
    staging_dir = job_dir / ".staging"
    staging_dir.mkdir(parents=True, exist_ok=True)
    if os.stat(staging_dir).st_dev != os.stat(job_dir).st_dev:
        raise EngineError(
            "STAGING_CROSS_VOLUME",
            f"Job staging directory '{staging_dir}' is on a different volume than '{job_dir}'.",
        )
    return staging_dir


def _atomic_write_via_staging(job_dir: Path, target: Path, data: bytes) -> None:
    """Write target atomically using job_dir/.staging/ + fsync + os.replace."""
    staging_dir = _ensure_same_volume_staging(job_dir)
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = staging_dir / f".{target.name}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp"
    try:
        with open(tmp, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, target)
    except Exception:
        if tmp.exists():
            tmp.unlink(missing_ok=True)
        raise


def _atomic_write_json_via_staging(job_dir: Path, target: Path, payload: Any) -> None:
    text = safe_json_dumps(payload, indent=2)
    _atomic_write_via_staging(job_dir, target, text.encode("utf-8"))


def _load_job_state_unlocked(job_dir: Path) -> dict[str, Any]:
    job_file = job_dir / "job.json"
    if not job_file.is_file():
        raise EngineError("CHECKPOINT_CORRUPT", f"Missing job.json in {job_dir}")
    try:
        raw = job_file.read_text(encoding="utf-8")
    except OSError as exc:
        raise EngineError("CHECKPOINT_CORRUPT", f"Cannot read job.json: {exc}") from exc
    data = safe_json_loads(raw, error_code="CHECKPOINT_CORRUPT")
    return validate_document("job_state", data, error_code="CHECKPOINT_CORRUPT")


def _assert_job_scope(
    state: dict[str, Any],
    *,
    alias: str,
    job_id: str,
    entry: str | None = None,
    mode: str | None = None,
    source_sha256: str | None = None,
) -> None:
    if state.get("alias") != alias or state.get("job_id") != job_id:
        raise EngineError(
            "JOB_SCOPE_MISMATCH",
            f"Job scope mismatch: expected alias={alias!r}, job_id={job_id!r}.",
            {
                "expected_alias": alias,
                "expected_job_id": job_id,
                "actual_alias": state.get("alias"),
                "actual_job_id": state.get("job_id"),
            },
        )
    if entry is not None and state.get("entry") != entry:
        raise EngineError(
            "ENTRY_MODE_MISMATCH",
            f"Cannot resume job {job_id!r} with entry={entry!r}; recorded entry is {state.get('entry')!r}.",
            {"expected_entry": state.get("entry"), "requested_entry": entry},
        )
    if mode is not None and state.get("mode") != mode:
        raise EngineError(
            "ENTRY_MODE_MISMATCH",
            f"Cannot resume job {job_id!r} with mode={mode!r}; recorded mode is {state.get('mode')!r}.",
            {"expected_mode": state.get("mode"), "requested_mode": mode},
        )
    if source_sha256 and state.get("source_sha256") != source_sha256:
        raise EngineError(
            "SOURCE_CHANGED",
            "Source PPTX SHA-256 changed since job creation; refusing resume without modifying checkpoints.",
            {
                "expected_source_sha256": state.get("source_sha256"),
                "actual_source_sha256": source_sha256,
            },
        )


def create_or_load_job(
    alias: str,
    job_id: str,
    *,
    entry: str = "case-deck",
    mode: str = "analysis_only",
    source_sha256: str = "",
) -> dict[str, Any]:
    """Create a new client-scoped job directory or load an existing one with scope/source checks."""
    job_dir = resolve_client_job_dir(alias, job_id)
    lock_path = job_dir / ".job.lock"
    with advisory_file_lock(lock_path):
        job_file = job_dir / "job.json"
        if not job_file.is_file():
            if not source_sha256:
                raise EngineError("DISTILL_FAILED", "source_sha256 is required when creating a new job.")
            (job_dir / "checkpoints").mkdir(parents=True, exist_ok=True)
            (job_dir / "private" / "source_renders").mkdir(parents=True, exist_ok=True)
            (job_dir / "private" / "analysis").mkdir(parents=True, exist_ok=True)
            _ensure_same_volume_staging(job_dir)
            now = _utc_now()
            state: dict[str, Any] = {
                "schema_version": SCHEMA_VERSION,
                "job_id": job_id,
                "alias": alias,
                "entry": entry,
                "mode": mode,
                "source_sha256": source_sha256,
                "status": "initialized",
                "stages": {},
                "created_at": now,
                "updated_at": now,
            }
            _atomic_write_json_via_staging(job_dir, job_file, state)
            return {"job_dir": job_dir, "job_state": state, "created": True}

        state = _load_job_state_unlocked(job_dir)
        _assert_job_scope(
            state,
            alias=alias,
            job_id=job_id,
            entry=entry,
            mode=mode,
            source_sha256=source_sha256 or None,
        )
        return {"job_dir": job_dir, "job_state": state, "created": False}


def commit_stage(
    job_dir: Path,
    stage_name: str,
    payload: dict[str, Any],
    source_sha256: str,
    *,
    schema_kind: str | None = None,
    artifacts: dict[str, Path] | None = None,
    job_status: str | None = None,
) -> dict[str, Any]:
    """Atomically commit a stage checkpoint and update job.json under advisory job lock."""
    kind = schema_kind or (stage_name if stage_name in KNOWN_DOCUMENT_KINDS else None)
    if kind is not None:
        validate_document(kind, payload, error_code="INVALID_JSON")

    lock_path = job_dir / ".job.lock"
    with advisory_file_lock(lock_path):
        state = _load_job_state_unlocked(job_dir)
        if state.get("source_sha256") != source_sha256:
            raise EngineError(
                "SOURCE_CHANGED",
                f"Source PPTX SHA-256 changed before committing stage '{stage_name}'.",
                {
                    "expected_source_sha256": state.get("source_sha256"),
                    "actual_source_sha256": source_sha256,
                },
            )

        rel_checkpoint = f"checkpoints/{stage_name}.json"
        checkpoint_path = job_dir / rel_checkpoint
        _atomic_write_json_via_staging(job_dir, checkpoint_path, payload)

        artifact_hashes: dict[str, str] = {}
        if artifacts:
            for key, art_path in artifacts.items():
                art_resolved = Path(art_path).resolve()
                try:
                    rel_art = art_resolved.relative_to(job_dir.resolve()).as_posix()
                except ValueError as exc:
                    raise EngineError(
                        "INVALID_PATH",
                        f"Stage artifact '{art_path}' escapes job directory '{job_dir}'.",
                    ) from exc
                if not art_resolved.is_file():
                    raise EngineError(
                        "DISTILL_FAILED",
                        f"Stage '{stage_name}' artifact missing on commit: {art_resolved}",
                    )
                artifact_hashes[rel_art] = file_sha256(art_resolved)

        stage_record: dict[str, Any] = {
            "status": "completed",
            "schema_kind": kind,
            "checkpoint": rel_checkpoint,
            "stage_sha256": canonical_sha256(payload),
            "artifacts": artifact_hashes,
            "committed_at": _utc_now(),
        }
        state.setdefault("stages", {})[stage_name] = stage_record
        if job_status is not None:
            state["status"] = job_status
        else:
            state["status"] = f"completed:{stage_name}"
        state["updated_at"] = _utc_now()
        _atomic_write_json_via_staging(job_dir, job_dir / "job.json", state)
        return state


def verify_checkpoint(
    job_dir: Path,
    stage_name: str,
    *,
    expected_source_sha256: str | None = None,
) -> tuple[bool, dict[str, Any] | None, str | None]:
    """Verify a committed stage checkpoint and its recorded artifacts."""
    state = _load_job_state_unlocked(job_dir)
    if expected_source_sha256 and state.get("source_sha256") != expected_source_sha256:
        raise EngineError(
            "SOURCE_CHANGED",
            "Source PPTX SHA-256 changed; existing checkpoints remain untouched.",
            {
                "expected_source_sha256": state.get("source_sha256"),
                "actual_source_sha256": expected_source_sha256,
            },
        )

    stage_info = state.get("stages", {}).get(stage_name)
    if not isinstance(stage_info, dict) or stage_info.get("status") != "completed":
        return False, None, "stage_not_completed"

    rel_checkpoint = stage_info.get("checkpoint")
    if not isinstance(rel_checkpoint, str) or not rel_checkpoint:
        raise EngineError("CHECKPOINT_CORRUPT", f"Invalid checkpoint pointer for stage '{stage_name}'.")

    checkpoint_path = job_dir / rel_checkpoint
    if not checkpoint_path.is_file():
        return False, None, "checkpoint_missing"

    try:
        raw = checkpoint_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise EngineError("CHECKPOINT_CORRUPT", f"Cannot read checkpoint '{rel_checkpoint}': {exc}") from exc

    doc = safe_json_loads(raw, error_code="CHECKPOINT_CORRUPT")
    kind = stage_info.get("schema_kind") or (stage_name if stage_name in KNOWN_DOCUMENT_KINDS else None)
    if kind is not None:
        validate_document(kind, doc, error_code="CHECKPOINT_CORRUPT")

    if canonical_sha256(doc) != stage_info.get("stage_sha256"):
        return False, None, "stage_sha256_mismatch"

    recorded_artifacts = stage_info.get("artifacts") or {}
    if not isinstance(recorded_artifacts, dict):
        raise EngineError("CHECKPOINT_CORRUPT", f"Invalid artifacts map for stage '{stage_name}'.")
    for rel_art, expected_sha in recorded_artifacts.items():
        art_path = job_dir / rel_art
        if not art_path.is_file():
            return False, None, f"artifact_missing:{rel_art}"
        if file_sha256(art_path) != expected_sha:
            return False, None, f"artifact_sha256_mismatch:{rel_art}"

    return True, doc, None


def resume_job(
    alias: str,
    job_id: str,
    *,
    entry: str,
    mode: str = "analysis_only",
    source_sha256: str,
    stage_order: Sequence[str] = DEFAULT_STAGE_ORDER,
) -> dict[str, Any]:
    """Load an existing job, enforce scope/entry/source invariants, and find the first invalid stage."""
    job_dir = resolve_client_job_dir(alias, job_id)
    job_file = job_dir / "job.json"
    if not job_file.is_file():
        raise EngineError(
            "JOB_NOT_FOUND",
            f"Job '{job_id}' not found for alias '{alias}'.",
            {"alias": alias, "job_id": job_id},
        )

    lock_path = job_dir / ".job.lock"
    with advisory_file_lock(lock_path):
        state = _load_job_state_unlocked(job_dir)
        _assert_job_scope(
            state,
            alias=alias,
            job_id=job_id,
            entry=entry,
            mode=mode,
            source_sha256=source_sha256,
        )

        completed_stages: list[str] = []
        checkpoints: dict[str, dict[str, Any]] = {}
        resume_from: str | None = None
        invalid_reason: str | None = None

        for stage_name in stage_order:
            ok, doc, reason = verify_checkpoint(
                job_dir,
                stage_name,
                expected_source_sha256=source_sha256,
            )
            if ok and doc is not None:
                completed_stages.append(stage_name)
                checkpoints[stage_name] = doc
            else:
                resume_from = stage_name
                invalid_reason = reason
                break

        return {
            "job_dir": job_dir,
            "job_state": state,
            "completed_stages": completed_stages,
            "resume_from": resume_from,
            "invalid_reason": invalid_reason,
            "checkpoints": checkpoints,
        }


def load_job_status(alias: str, job_id: str) -> dict[str, Any]:
    """Read-only status inspection for a client-scoped job."""
    job_dir = resolve_client_job_dir(alias, job_id)
    job_file = job_dir / "job.json"
    if not job_file.is_file():
        raise EngineError(
            "JOB_NOT_FOUND",
            f"Job '{job_id}' not found for alias '{alias}'.",
            {"alias": alias, "job_id": job_id},
        )
    with advisory_file_lock(job_dir / ".job.lock", exclusive=False):
        state = _load_job_state_unlocked(job_dir)
        _assert_job_scope(state, alias=alias, job_id=job_id)
        return {
            "ok": True,
            "job_id": state["job_id"],
            "alias": state["alias"],
            "entry": state["entry"],
            "mode": state["mode"],
            "status": state["status"],
            "source_sha256": state["source_sha256"],
            "completed_stages": [
                k for k, v in state.get("stages", {}).items()
                if isinstance(v, dict) and v.get("status") == "completed"
            ],
            "updated_at": state.get("updated_at"),
        }


def invalidate_stages_for_rerun(
    alias: str,
    job_id: str,
    rerun_mode: str,
) -> dict[str, Any]:
    """Invalidate only the declared dependent stages for R-COLOR|R-SLIDE|R-TRACK|R-TABOO."""
    if rerun_mode not in RERUN_DEPENDENCIES:
        raise EngineError(
            "INVALID_ARGUMENTS",
            f"Unsupported rerun_mode: {rerun_mode!r}. Expected one of {sorted(RERUN_DEPENDENCIES)}.",
            {"rerun_mode": rerun_mode},
        )
    target_stages = RERUN_DEPENDENCIES[rerun_mode]
    job_dir = resolve_client_job_dir(alias, job_id)
    job_file = job_dir / "job.json"
    if not job_file.is_file():
        raise EngineError(
            "JOB_NOT_FOUND",
            f"Job '{job_id}' not found for alias '{alias}'.",
            {"alias": alias, "job_id": job_id},
        )

    lock_path = job_dir / ".job.lock"
    with advisory_file_lock(lock_path):
        state = _load_job_state_unlocked(job_dir)
        _assert_job_scope(state, alias=alias, job_id=job_id)

        stages = state.setdefault("stages", {})
        preserved: list[str] = []
        invalidated: list[str] = []
        for sname in list(stages.keys()):
            if sname in target_stages:
                stages.pop(sname, None)
                invalidated.append(sname)
            else:
                preserved.append(sname)

        state["status"] = f"rerun_pending:{rerun_mode}"
        state["updated_at"] = _utc_now()
        _atomic_write_json_via_staging(job_dir, job_file, state)

        return {
            "job_dir": job_dir,
            "job_state": state,
            "rerun_mode": rerun_mode,
            "target_stages": list(target_stages),
            "invalidated_stages": invalidated,
            "preserved_stages": preserved,
        }
