"""Runtime path resolution, same-volume staging checks, and 240-char path budget probes."""

from __future__ import annotations

import os
import re
import shutil
import sys
import uuid
from contextlib import contextmanager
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
from .security import project_root, resolve_contained_path

DEFAULT_WORST_RELATIVE_LEN = 200
_CLIENT_ALIAS_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{1,48}$")
_JOB_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{1,63}$")


def get_data_root() -> Path:
    """Return writable data root (PPT_EXPERT_DATA_ROOT if set, else project_root())."""
    raw = os.environ.get("PPT_EXPERT_DATA_ROOT", "").strip()
    if raw:
        return Path(raw).resolve()
    return project_root()


def get_builtin_templates_dir() -> Path:
    """Return the read-only built-in templates directory shipped with the engine."""
    return (project_root() / "templates").resolve()


def get_data_templates_dir() -> Path:
    """Return the writable templates directory under the active data root."""
    return (get_data_root() / "templates").resolve()


def get_template_search_dirs() -> list[Path]:
    """Return layered template search directories (writable data root first, then built-in)."""
    data_dir = get_data_templates_dir()
    builtin_dir = get_builtin_templates_dir()
    if data_dir == builtin_dir:
        return [data_dir]
    return [data_dir, builtin_dir]


def get_templates_dir() -> Path:
    """Return templates directory under the active data root."""
    return get_data_templates_dir()


def find_soffice() -> str | None:
    """SSOT binary discovery for LibreOffice soffice (env override -> portable -> PATH -> OS default)."""
    override = str(os.environ.get("PPT_EXPERT_SOFFICE") or "").strip().strip('"')
    if override and Path(override).is_file():
        return str(Path(override))
    portable_root = project_root() / "renderers" / "libreoffice"
    if portable_root.is_dir():
        exe_name = "soffice.exe" if sys.platform == "win32" else "soffice"
        for hit in sorted(portable_root.rglob(exe_name)):
            if hit.is_file():
                return str(hit)
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    if sys.platform == "darwin":
        mac_app = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        if mac_app.is_file() and os.access(mac_app, os.X_OK):
            return str(mac_app)
    return None


def find_pdftoppm() -> str | None:
    """SSOT binary discovery for Poppler pdftoppm (env override -> portable -> PATH -> OS default)."""
    override = str(os.environ.get("PPT_EXPERT_PDFTOPPM") or "").strip().strip('"')
    if override and Path(override).is_file():
        return str(Path(override))
    portable_root = project_root() / "renderers" / "poppler"
    if portable_root.is_dir():
        exe_name = "pdftoppm.exe" if sys.platform == "win32" else "pdftoppm"
        for hit in sorted(portable_root.rglob(exe_name)):
            if hit.is_file():
                return str(hit)
    found = shutil.which("pdftoppm")
    if found:
        return found
    for cand in ("/opt/homebrew/bin/pdftoppm", "/usr/local/bin/pdftoppm", "/usr/bin/pdftoppm"):
        p = Path(cand)
        if p.is_file() and os.access(p, os.X_OK):
            return str(p)
    return None


def utf16_path_len(p: Path | str) -> int:
    """Return path length in UTF-16 code units (matching Windows MAX_PATH semantics)."""
    return len(str(p).encode("utf-16-le")) // 2


def _nearest_existing_parent(p: Path) -> Path:
    """Walk up from p until an existing filesystem entry is found."""
    curr = p.resolve()
    while not curr.exists():
        parent = curr.parent
        if parent == curr:
            break
        curr = parent
    return curr


def get_staging_root(target_dir: Path | None = None) -> Path:
    """Return short staging root, verifying same-volume st_dev when target_dir is given."""
    raw = os.environ.get("PPT_EXPERT_STAGING_ROOT", "").strip()
    staging = Path(raw).resolve() if raw else (get_templates_dir() / ".staging").resolve()

    if target_dir is not None:
        staging_anchor = _nearest_existing_parent(staging)
        target_anchor = _nearest_existing_parent(Path(target_dir))
        staging_dev = os.stat(staging_anchor).st_dev
        target_dev = os.stat(target_anchor).st_dev
        if staging_dev != target_dev:
            raise EngineError(
                "STAGING_CROSS_VOLUME",
                f"Staging root '{staging}' is on a different volume than target '{target_dir}'.",
                {
                    "staging_root": str(staging),
                    "target_dir": str(target_dir),
                    "staging_dev": staging_dev,
                    "target_dev": target_dev,
                },
            )
    return staging


def _should_enforce_budget(enforce_budget: bool | None) -> bool:
    if enforce_budget is not None:
        return bool(enforce_budget)
    return sys.platform == "win32" or os.environ.get("PPT_EXPERT_ENFORCE_PATH_BUDGET") == "1"


def _build_nested_probe_paths(probe_root: Path, target_len: int) -> tuple[Path, Path]:
    """Build nested directory + file paths reaching target_len UTF-16 code units."""
    curr = probe_root
    remaining = target_len - utf16_path_len(curr / "a.tmp")
    while remaining > 50:
        seg = "d" * 48
        curr = curr / seg
        remaining -= 1 + len(seg)
    if remaining >= 2:
        curr = curr / ("d" * (remaining - 1))
        remaining = 0
    pad = max(0, remaining)
    src = curr / f"{'a' * (1 + pad)}.tmp"
    dst = curr / f"{'b' * (1 + pad)}.tmp"
    return src, dst


def check_path_budget(
    base_dir: Path,
    worst_relative_len: int = DEFAULT_WORST_RELATIVE_LEN,
    max_len: int = 240,
    probe_write: bool = True,
    enforce_budget: bool | None = None,
) -> dict[str, Any]:
    """Verify UTF-16 path budget and optionally run a real nested mkdir/write/rename/read/delete probe."""
    base = Path(base_dir).resolve()
    base_len = utf16_path_len(base)
    projected_len = base_len + worst_relative_len
    over_budget = projected_len > max_len
    enforce = _should_enforce_budget(enforce_budget)

    if over_budget and enforce:
        raise EngineError(
            "PATH_BUDGET_EXCEEDED",
            f"Path budget exceeded for '{base}': {base_len} + {worst_relative_len} = {projected_len} > {max_len} UTF-16 code units.",
            {
                "base_dir": str(base),
                "base_len": base_len,
                "worst_relative_len": worst_relative_len,
                "projected_len": projected_len,
                "max_len": max_len,
            },
        )

    probe_ok: bool | None = None
    probe_target_len: int | None = None
    if probe_write:
        probe_dir: Path | None = None
        try:
            base.mkdir(parents=True, exist_ok=True)
            probe_dir = base / f".pb_{uuid.uuid4().hex[:6]}"
            src, dst = _build_nested_probe_paths(probe_dir, projected_len)
            probe_target_len = utf16_path_len(src)
            src.parent.mkdir(parents=True, exist_ok=True)
            payload = b"ok"
            src.write_bytes(payload)
            os.replace(src, dst)
            if dst.read_bytes() != payload:
                raise OSError("Probe read-back mismatch")
            probe_ok = True
        except OSError as exc:
            raise EngineError(
                "PATH_BUDGET_EXCEEDED",
                f"Path write probe failed under '{base}': {exc}",
                {
                    "base_dir": str(base),
                    "base_len": base_len,
                    "worst_relative_len": worst_relative_len,
                    "projected_len": projected_len,
                    "max_len": max_len,
                    "os_error": str(exc),
                },
            ) from exc
        finally:
            if probe_dir is not None and probe_dir.exists():
                shutil.rmtree(probe_dir, ignore_errors=True)

    status = "WARN" if over_budget else "PASS"
    result: dict[str, Any] = {
        "ok": True,
        "status": status,
        "base_dir": str(base),
        "base_len": base_len,
        "worst_relative_len": worst_relative_len,
        "projected_len": projected_len,
        "max_len": max_len,
        "probe_write": probe_write,
        "probe_ok": probe_ok,
        "probe_target_len": probe_target_len,
    }
    if over_budget:
        result["error_code"] = "PATH_BUDGET_EXCEEDED"
        result["message"] = (
            f"Path budget exceeded for '{base}': {base_len} + {worst_relative_len} = "
            f"{projected_len} > {max_len} UTF-16 code units (non-blocking on POSIX)."
        )
    return result


def validate_client_alias(alias: str) -> str:
    """Validate client/template alias format; fail closed with INVALID_PATH."""
    if not isinstance(alias, str) or not _CLIENT_ALIAS_RE.match(alias):
        raise EngineError(
            "INVALID_PATH",
            f"Invalid client alias format: {alias!r}",
            {"alias": alias},
        )
    return alias


def validate_job_id(job_id: str) -> str:
    """Validate job_id format; fail closed with INVALID_PATH."""
    if not isinstance(job_id, str) or not _JOB_ID_RE.match(job_id):
        raise EngineError(
            "INVALID_PATH",
            f"Invalid job_id format: {job_id!r}",
            {"job_id": job_id},
        )
    return job_id


def _assert_no_symlink_escape(candidate: Path, expected_parent: Path, name: str) -> Path:
    """Ensure candidate is not a symlink and resolves strictly to expected_parent / name."""
    if candidate.is_symlink():
        raise EngineError(
            "INVALID_PATH",
            f"Symlink is not allowed for scoped directory: {candidate}",
            {"path": str(candidate)},
        )
    resolved_parent = Path(os.path.realpath(str(expected_parent)))
    resolved = resolve_contained_path(candidate, [resolved_parent])
    expected_resolved = resolved_parent / name
    if resolved != expected_resolved:
        raise EngineError(
            "INVALID_PATH",
            f"Scoped path traversal or symlink escape detected: {candidate}",
            {"resolved": str(resolved), "expected": str(expected_resolved)},
        )
    return resolved


def get_clients_root() -> Path:
    """Return the clients root directory under active data root."""
    return (get_data_root() / "clients").resolve()


def resolve_client_root(alias: str) -> Path:
    """Resolve clients/<alias>/ with strict alias validation and symlink/traversal containment."""
    clean_alias = validate_client_alias(alias)
    clients_root = get_clients_root()
    candidate = clients_root / clean_alias
    return _assert_no_symlink_escape(candidate, clients_root, clean_alias)


def resolve_client_jobs_root(alias: str) -> Path:
    """Resolve clients/<alias>/jobs/ with strict containment."""
    client_root = resolve_client_root(alias)
    candidate = client_root / "jobs"
    return _assert_no_symlink_escape(candidate, client_root, "jobs")


def resolve_client_job_dir(alias: str, job_id: str) -> Path:
    """Resolve clients/<alias>/jobs/<job_id>/ with strict alias, job_id, and symlink containment."""
    clean_job_id = validate_job_id(job_id)
    jobs_root = resolve_client_jobs_root(alias)
    candidate = jobs_root / clean_job_id
    return _assert_no_symlink_escape(candidate, jobs_root, clean_job_id)


def resolve_client_candidates_root(alias: str) -> Path:
    """Resolve clients/<alias>/candidates/ with strict containment."""
    client_root = resolve_client_root(alias)
    candidate = client_root / "candidates"
    return _assert_no_symlink_escape(candidate, client_root, "candidates")


def resolve_client_candidate_dir(alias: str, revision: str) -> Path:
    """Resolve clients/<alias>/candidates/<revision>/ with strict revision and symlink containment."""
    clean_rev = validate_job_id(revision)
    cands_root = resolve_client_candidates_root(alias)
    candidate = cands_root / clean_rev
    return _assert_no_symlink_escape(candidate, cands_root, clean_rev)


@contextmanager
def advisory_file_lock(lock_path: Path, exclusive: bool = True) -> Iterator[None]:
    """Cross-platform advisory file lock (fcntl on POSIX, msvcrt fallback on Windows)."""
    path = Path(lock_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "a+", encoding="utf-8") as fh:
        if fcntl is not None:
            mode = fcntl.LOCK_EX if exclusive else fcntl.LOCK_SH
            fcntl.flock(fh.fileno(), mode)
            try:
                yield
            finally:
                fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
        elif msvcrt is not None:  # pragma: no cover - Windows fallback
            fh.seek(0)
            lock_mode = msvcrt.LK_LOCK if exclusive else msvcrt.LK_RLCK
            msvcrt.locking(fh.fileno(), lock_mode, 1)
            try:
                yield
            finally:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
        else:  # pragma: no cover
            yield
