"""Pinned wrapper around third_party/ppt-master."""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from typing import Sequence

from .errors import EngineError
from .security import project_root


def get_ppt_master_skill_dir() -> Path:
    """Return the pinned ppt-master skill directory (env-overridable for tests)."""
    override = os.environ.get("PPT_MASTER_SKILL_DIR")
    if override:
        return Path(override).resolve()
    return (project_root() / "third_party" / "ppt-master" / "skills" / "ppt-master").resolve()


def verify_vendor_integrity(skill_dir: Path | None = None) -> None:
    """Run ppt-master attribution_guard.py preflight; fail closed on any non-zero exit."""
    sdir = skill_dir or get_ppt_master_skill_dir()
    guard = sdir / "scripts" / "attribution_guard.py"
    if not guard.exists():
        raise EngineError("VENDOR_INTEGRITY_FAILED", f"Missing attribution_guard.py at {guard}")
    proc = subprocess.run(
        [sys.executable, str(guard)],
        cwd=str(sdir),
        capture_output=True,
        text=True,
        timeout=30,
    )
    if proc.returncode != 0:
        raise EngineError(
            "VENDOR_INTEGRITY_FAILED",
            "ppt-master attribution_guard.py failed.",
            {"returncode": proc.returncode, "stderr": proc.stderr.strip()[-400:]},
        )


def run_ppt_master_script(
    script_rel: str,
    args: Sequence[str],
    cwd: Path | None = None,
    timeout: int = 120,
    check_attribution: bool = True,
) -> subprocess.CompletedProcess[str]:
    """Execute a pinned ppt-master script cleanly via subprocess."""
    sdir = get_ppt_master_skill_dir()
    if check_attribution:
        verify_vendor_integrity(sdir)
    script_path = sdir / "scripts" / script_rel
    if not script_path.exists():
        raise EngineError("VENDOR_SCRIPT_MISSING", f"Missing ppt-master script: {script_path}")

    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    if cwd is not None:
        cwd_str = str(cwd)
        env["TMP"] = cwd_str
        env["TEMP"] = cwd_str
        env["TMPDIR"] = cwd_str
    scripts_root = str(sdir / "scripts")
    existing_pp = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = f"{scripts_root}{os.pathsep}{existing_pp}" if existing_pp else scripts_root

    return subprocess.run(
        [sys.executable, str(script_path), *args],
        cwd=str(cwd or sdir),
        env=env,
        capture_output=True,
        text=True,
        timeout=timeout,
    )
