"""Fail-fast environment preflight checks for DSH PPT Expert."""

from __future__ import annotations

import importlib
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from .errors import EngineError
from .runtime_paths import (
    DEFAULT_WORST_RELATIVE_LEN,
    check_path_budget,
    get_data_root,
    get_data_templates_dir,
    get_staging_root,
)
from .security import project_root
from .vendor import verify_vendor_integrity

_REQUIRED_MODULES = (
    "defusedxml",
    "yaml",
    "pptx",
    "PIL",
    "lxml",
    "xlsxwriter",
    "ppt_expert_engine",
)

_MAC_CJK_FONT_CANDIDATES = (
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
)

_WIN_CJK_FONT_CANDIDATES = (
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/simsun.ttc",
    "C:/Windows/Fonts/simhei.ttf",
    "C:/Windows/Fonts/NotoSansSC-Regular.otf",
)


def _find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    if sys.platform == "darwin":
        mac_app = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        if mac_app.is_file() and os.access(mac_app, os.X_OK):
            return str(mac_app)
    return None


def _find_pdftoppm() -> str | None:
    found = shutil.which("pdftoppm")
    if found:
        return found
    for cand in ("/opt/homebrew/bin/pdftoppm", "/usr/local/bin/pdftoppm", "/usr/bin/pdftoppm"):
        p = Path(cand)
        if p.is_file() and os.access(p, os.X_OK):
            return str(p)
    return None


def _run_version_probe(cmd: list[str]) -> tuple[bool, str]:
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=10)
        output = (proc.stdout or proc.stderr or "").strip().splitlines()
        first_line = output[0].strip() if output else ""
        return proc.returncode == 0, first_line
    except (OSError, subprocess.SubprocessError) as exc:
        return False, str(exc)


def _check_python_and_pth() -> list[dict[str, Any]]:
    checks: list[dict[str, Any]] = []
    checks.append(
        {
            "name": "python_runtime",
            "status": "PASS",
            "executable": sys.executable,
            "version": sys.version.split()[0],
            "safe_path": bool(getattr(sys.flags, "safe_path", 0)),
        }
    )

    pth_files: list[Path] = []
    search_dirs = {Path(sys.executable).parent, Path(sys.executable).resolve().parent, Path(sys.prefix).resolve()}
    for d in sorted(search_dirs):
        if d.is_dir():
            pth_files.extend(sorted(d.glob("python*._pth")))

    unique_pth = sorted({p.resolve() for p in pth_files})
    engine_root = str(project_root().resolve())
    resolved_sys_path = {str(Path(p).resolve()) for p in sys.path if p}
    engine_reachable = engine_root in resolved_sys_path

    if unique_pth and not engine_reachable:
        checks.append(
            {
                "name": "python_embedded_pth",
                "status": "FAIL",
                "error_code": "PYTHON_EMBEDDED_PTH",
                "message": "Embedded Python ._pth isolation detected and engine root is not on sys.path.",
                "pth_files": [str(p) for p in unique_pth],
                "engine_root": engine_root,
            }
        )
    else:
        checks.append(
            {
                "name": "python_embedded_pth",
                "status": "PASS",
                "pth_files": [str(p) for p in unique_pth],
                "engine_reachable": engine_reachable,
            }
        )
    return checks


def _check_imports() -> dict[str, Any]:
    module_errors: dict[str, str] = {}
    loaded: list[str] = []
    for mod_name in _REQUIRED_MODULES:
        try:
            importlib.import_module(mod_name)
            loaded.append(mod_name)
        except Exception as exc:
            module_errors[mod_name] = f"{type(exc).__name__}: {exc}"

    if module_errors:
        return {
            "name": "python_imports",
            "status": "FAIL",
            "error_code": "MISSING_DEPENDENCY",
            "message": f"Failed to import required modules: {', '.join(sorted(module_errors))}",
            "loaded": loaded,
            "module_errors": module_errors,
        }
    return {
        "name": "python_imports",
        "status": "PASS",
        "loaded": loaded,
    }


def _check_vendor() -> dict[str, Any]:
    try:
        verify_vendor_integrity()
        return {"name": "vendor_integrity", "status": "PASS"}
    except EngineError as exc:
        return {
            "name": "vendor_integrity",
            "status": "FAIL",
            "error_code": exc.code,
            "message": exc.message,
            "detail": exc.detail,
        }


def _check_renderer(mode: str) -> dict[str, Any]:
    soffice = _find_soffice()
    pdftoppm = _find_pdftoppm()
    soffice_ok, soffice_ver = _run_version_probe([soffice, "--version"]) if soffice else (False, "not found")
    pdftoppm_ok, pdftoppm_ver = _run_version_probe([pdftoppm, "-v"]) if pdftoppm else (False, "not found")

    if soffice_ok and pdftoppm_ok:
        return {
            "name": "renderer",
            "status": "PASS",
            "soffice": soffice,
            "soffice_version": soffice_ver,
            "pdftoppm": pdftoppm,
            "pdftoppm_version": pdftoppm_ver,
        }

    strict = mode in {"render", "distill", "all"}
    return {
        "name": "renderer",
        "status": "FAIL" if strict else "WARN",
        "error_code": "RENDERER_UNAVAILABLE",
        "message": "LibreOffice (soffice) or pdftoppm is unavailable or failed version check.",
        "soffice": soffice,
        "soffice_ok": soffice_ok,
        "soffice_detail": soffice_ver,
        "pdftoppm": pdftoppm,
        "pdftoppm_ok": pdftoppm_ok,
        "pdftoppm_detail": pdftoppm_ver,
    }


def _check_cjk_fonts(mode: str) -> dict[str, Any]:
    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            proc = subprocess.run([fc_list, ":lang=zh", "family"], capture_output=True, text=True, timeout=10)
            families = sorted({line.strip() for line in (proc.stdout or "").splitlines() if line.strip()})
            if proc.returncode == 0 and families:
                return {
                    "name": "cjk_fonts",
                    "status": "PASS",
                    "source": "fc-list",
                    "count": len(families),
                    "sample": families[:5],
                }
        except (OSError, subprocess.SubprocessError):
            pass

    candidates = _MAC_CJK_FONT_CANDIDATES if sys.platform == "darwin" else (
        _WIN_CJK_FONT_CANDIDATES if sys.platform == "win32" else ()
    )
    found_files = [c for c in candidates if Path(c).is_file()]
    if found_files:
        return {
            "name": "cjk_fonts",
            "status": "PASS",
            "source": "system_fonts",
            "count": len(found_files),
            "sample": found_files[:5],
        }

    strict = mode in {"render", "distill", "all"}
    return {
        "name": "cjk_fonts",
        "status": "FAIL" if strict and fc_list else "WARN",
        "error_code": "CJK_FONTS_MISSING",
        "message": "No CJK fonts detected via fc-list or standard system font paths.",
    }


def _check_paths(
    data_root: str | Path | None,
    workspace: str | Path | None,
    source_pptx: str | Path | None,
) -> list[dict[str, Any]]:
    checks: list[dict[str, Any]] = []
    eff_data_root = Path(data_root).resolve() if data_root else get_data_root()
    eff_templates_dir = (eff_data_root / "templates").resolve() if data_root else get_data_templates_dir()

    if any(part.lower() == "node_modules" for part in eff_data_root.parts):
        checks.append(
            {
                "name": "data_root_location",
                "status": "WARN",
                "error_code": "DATA_ROOT_IN_NODE_MODULES",
                "message": (
                    f"Data root '{eff_data_root}' is inside node_modules; "
                    "configure PPT_EXPERT_DATA_ROOT or plugin config.dataRoot."
                ),
                "data_root": str(eff_data_root),
            }
        )
    else:
        checks.append(
            {
                "name": "data_root_location",
                "status": "PASS",
                "data_root": str(eff_data_root),
            }
        )

    try:
        budget = check_path_budget(eff_templates_dir, worst_relative_len=DEFAULT_WORST_RELATIVE_LEN)
        checks.append({"name": "data_root_budget", **budget})
    except EngineError as exc:
        checks.append(
            {
                "name": "data_root_budget",
                "status": "FAIL",
                "error_code": exc.code,
                "message": exc.message,
                "detail": exc.detail,
            }
        )

    try:
        staging_root = get_staging_root(target_dir=eff_templates_dir)
        staging_budget = check_path_budget(staging_root, worst_relative_len=DEFAULT_WORST_RELATIVE_LEN)
        checks.append({"name": "staging_root_budget", **staging_budget})
    except EngineError as exc:
        checks.append(
            {
                "name": "staging_root_budget",
                "status": "FAIL",
                "error_code": exc.code,
                "message": exc.message,
                "detail": exc.detail,
            }
        )

    if workspace is not None:
        ws_path = Path(workspace).resolve()
        try:
            ws_budget = check_path_budget(
                ws_path, worst_relative_len=DEFAULT_WORST_RELATIVE_LEN, probe_write=False
            )
            checks.append({"name": "workspace_budget", **ws_budget})
        except EngineError as exc:
            checks.append(
                {
                    "name": "workspace_budget",
                    "status": "FAIL",
                    "error_code": exc.code,
                    "message": exc.message,
                    "detail": exc.detail,
                }
            )

    if source_pptx is not None:
        src = Path(source_pptx).resolve()
        if src.is_file():
            checks.append({"name": "source_pptx", "status": "PASS", "path": str(src)})
        else:
            checks.append(
                {
                    "name": "source_pptx",
                    "status": "FAIL",
                    "error_code": "INVALID_PATH",
                    "message": f"Source PPTX does not exist: {src}",
                }
            )

    return checks


def run_preflight(
    workspace: str | Path | None = None,
    mode: str = "all",
    source_pptx: str | Path | None = None,
    data_root: str | Path | None = None,
) -> dict[str, Any]:
    """Run fail-fast environment, dependency, vendor, renderer, font, and path probes."""
    checks: list[dict[str, Any]] = []
    checks.extend(_check_python_and_pth())
    checks.append(_check_imports())
    checks.append(_check_vendor())
    checks.append(_check_renderer(mode))
    checks.append(_check_cjk_fonts(mode))
    checks.extend(_check_paths(data_root=data_root, workspace=workspace, source_pptx=source_pptx))

    blocking_errors = [
        {
            "check": c["name"],
            "error_code": c.get("error_code", "PREFLIGHT_FAILED"),
            "message": c.get("message", "Preflight check failed."),
        }
        for c in checks
        if c["status"] == "FAIL"
    ]
    warnings = [
        {
            "check": c["name"],
            "error_code": c.get("error_code", "PREFLIGHT_WARNING"),
            "message": c.get("message", "Preflight check warning."),
        }
        for c in checks
        if c["status"] == "WARN"
    ]

    return {
        "ok": len(blocking_errors) == 0,
        "mode": mode,
        "checks": checks,
        "blocking_errors": blocking_errors,
        "warnings": warnings,
    }
