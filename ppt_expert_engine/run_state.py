"""Run directory resolution, per-run file locking, and run_state persistence."""

from __future__ import annotations

import contextlib
import json
import os
import re
import threading
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterator

try:
    import fcntl
except ImportError:  # pragma: no cover - Windows fallback
    fcntl = None  # type: ignore[assignment]
try:
    import msvcrt
except ImportError:  # pragma: no cover - POSIX
    msvcrt = None  # type: ignore[assignment]

from .errors import EngineError
from .security import atomic_write_json, resolve_writable_workspace_path

_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{1,64}$")
_RUN_LOCK_STATE = threading.local()


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _validate_id(val: str, label: str) -> str:
    if not val or not isinstance(val, str) or not _ID_RE.match(val):
        raise EngineError("INVALID_PATH", f"Invalid {label}: {val!r}")
    return val


def run_dir_for(workspace_root: str | Path, run_id: str, *, create: bool = True) -> Path:
    """Resolve and validate the .ppt-expert/runs/<run_id> directory inside workspace_root."""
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


@contextlib.contextmanager
def run_lock(rdir: Path) -> Iterator[None]:
    """Serialize mutating operations on a single run directory (reentrant within thread)."""
    rdir.mkdir(parents=True, exist_ok=True)
    key = os.path.realpath(str(rdir))
    depths: dict[str, int] | None = getattr(_RUN_LOCK_STATE, "depths", None)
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


def load_run_state(rdir: Path) -> dict[str, Any]:
    """Load run_state.json from rdir or raise RUN_NOT_FOUND."""
    state_path = rdir / "run_state.json"
    if not state_path.exists():
        raise EngineError("RUN_NOT_FOUND", f"Run state not found in {rdir}")
    return json.loads(state_path.read_text(encoding="utf-8"))


def save_run_state(rdir: Path, state: dict[str, Any]) -> None:
    """Stamp updated_at and atomically persist run_state.json."""
    state["updated_at"] = _utc_now()
    atomic_write_json(rdir / "run_state.json", state)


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
