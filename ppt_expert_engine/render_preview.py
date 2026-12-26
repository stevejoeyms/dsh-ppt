"""Visual rendering backend protocol, LibreOffice renderer, and Pillow post-render checks."""

from __future__ import annotations

import base64
import json
import math
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Protocol, runtime_checkable

from PIL import Image, ImageChops, ImageStat
from pptx import Presentation

from .errors import EngineError
from .rework_evidence import build_and_write_rework_receipt
from .security import (
    atomic_write_json,
    canonical_sha256,
    file_sha256,
    project_root,
    resolve_contained_path,
    resolve_writable_workspace_path,
    validate_pptx_archive,
)

_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{1,64}$")
_SLIDE_PNG_NUM_RE = re.compile(r"(\d+)")


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _slide_png_sort_key(path: Path) -> tuple[int, str]:
    m = _SLIDE_PNG_NUM_RE.search(path.stem)
    return (int(m.group(1)) if m else 10**9, path.name)


def _kill_process_group(proc: subprocess.Popen[str]) -> None:
    """Terminate a subprocess and all its children across POSIX and Windows."""
    try:
        if os.name == "nt":  # pragma: no cover - Windows
            subprocess.run(
                ["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                capture_output=True,
                check=False,
            )
        else:
            os.killpg(proc.pid, signal.SIGKILL)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


def _run_with_timeout(cmd: list[str], *, timeout_sec: int, label: str) -> subprocess.CompletedProcess[str]:
    """Run a command in its own session and kill its entire process group on timeout."""
    popen_kwargs: dict[str, Any] = {
        "stdout": subprocess.PIPE,
        "stderr": subprocess.PIPE,
        "text": True,
        "shell": False,
    }
    if os.name == "nt":  # pragma: no cover - Windows
        popen_kwargs["creationflags"] = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    else:
        popen_kwargs["start_new_session"] = True

    proc = subprocess.Popen(cmd, **popen_kwargs)
    try:
        stdout, stderr = proc.communicate(timeout=timeout_sec)
    except subprocess.TimeoutExpired as exc:
        _kill_process_group(proc)
        try:
            proc.communicate(timeout=5)
        except Exception:
            pass
        raise EngineError(
            "RENDER_PREVIEW_FAILED",
            f"{label} timed out after {timeout_sec}s.",
            {"command": cmd[0], "timeout_sec": timeout_sec},
        ) from exc
    return subprocess.CompletedProcess(cmd, proc.returncode, stdout, stderr)


@runtime_checkable
class RendererBackend(Protocol):
    """Pluggable visual renderer backend protocol."""

    backend_id: str
    fidelity_tier: str

    def probe(self) -> dict[str, Any] | None:
        """Return renderer metadata if available in this environment, else None."""
        ...

    def render(
        self,
        pptx_path: Path,
        work_dir: Path,
        dpi: int = 150,
        timeout_sec: int = 120,
    ) -> list[Path]:
        """Render PPTX pages to sorted PNG paths inside work_dir."""
        ...


class LibreOfficeRenderer:
    """LibreOffice headless + pdftoppm visual renderer."""

    backend_id = "libreoffice"
    fidelity_tier = "open_office"

    @staticmethod
    def _find_soffice() -> str | None:
        from .runtime_paths import find_soffice

        return find_soffice()

    @staticmethod
    def _find_pdftoppm() -> str | None:
        from .runtime_paths import find_pdftoppm

        return find_pdftoppm()

    def probe(self) -> dict[str, Any] | None:
        soffice = self._find_soffice()
        pdftoppm = self._find_pdftoppm()
        if not soffice or not pdftoppm:
            return None
        return {
            "backend_id": self.backend_id,
            "fidelity_tier": self.fidelity_tier,
            "soffice": soffice,
            "pdftoppm": pdftoppm,
        }

    def render(
        self,
        pptx_path: Path,
        work_dir: Path,
        dpi: int = 150,
        timeout_sec: int = 120,
    ) -> list[Path]:
        info = self.probe()
        if not info:
            raise EngineError(
                "RENDERER_UNAVAILABLE",
                "LibreOffice (soffice) or pdftoppm is unavailable in this environment.",
            )
        soffice = info["soffice"]
        pdftoppm = info["pdftoppm"]

        work_dir.mkdir(parents=True, exist_ok=True)
        for stale in work_dir.glob("slide-*.png"):
            stale.unlink(missing_ok=True)

        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            profile_dir = tmp_dir / "lo_profile"
            profile_dir.mkdir(parents=True, exist_ok=True)
            # Copy source to an ASCII filename inside temp dir to avoid CJK path issues (AC-20).
            ascii_pptx = tmp_dir / "deck.pptx"
            shutil.copy2(pptx_path, ascii_pptx)

            lo_proc = _run_with_timeout(
                [
                    soffice,
                    "--headless",
                    f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(tmp_dir),
                    str(ascii_pptx),
                ],
                timeout_sec=timeout_sec,
                label="LibreOffice PDF conversion",
            )
            pdf_path = tmp_dir / "deck.pdf"
            if lo_proc.returncode != 0 or not pdf_path.is_file():
                raise EngineError(
                    "RENDER_PREVIEW_FAILED",
                    f"LibreOffice PDF conversion failed (rc={lo_proc.returncode}).",
                    {"stderr": lo_proc.stderr.strip()[-400:]},
                )

            ppm_proc = _run_with_timeout(
                [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(work_dir / "slide")],
                timeout_sec=timeout_sec,
                label="pdftoppm PNG rendering",
            )
            if ppm_proc.returncode != 0:
                raise EngineError(
                    "RENDER_PREVIEW_FAILED",
                    f"pdftoppm PNG rendering failed (rc={ppm_proc.returncode}).",
                    {"stderr": ppm_proc.stderr.strip()[-400:]},
                )

        return sorted(work_dir.glob("slide-*.png"), key=_slide_png_sort_key)


_COM_EXPORT_PS = """
$ErrorActionPreference = 'Stop'
$src = $env:DSH_PPTX_SRC
$out = $env:DSH_PPT_OUT
$width = [int]$env:DSH_PPT_WIDTH
$app = New-Object -ComObject PowerPoint.Application
$app.AutomationSecurity = 3
try {
    try {
        Add-Type -Namespace DshWin32 -Name Native -MemberDefinition '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint lpdwProcessId);' -ErrorAction SilentlyContinue
        [uint32]$comPid = 0
        if ($app.Hwnd -ne 0) {
            [void][DshWin32.Native]::GetWindowThreadProcessId([System.IntPtr]$app.Hwnd, [ref]$comPid)
            if ($comPid -gt 0) { Write-Output ("COM_PID {0}" -f $comPid) }
        }
    } catch {}
    $pres = $app.Presentations.Open($src, $true, $false, $false)
    try {
        $i = 0
        foreach ($slide in $pres.Slides) {
            $i = $i + 1
            $name = 'slide-{0:d2}.png' -f $i
            try {
                $slide.Export((Join-Path $out $name), 'PNG', $width, [int]($width * 0.5625))
                Write-Output ("PAGE {0} OK" -f $i)
            } catch {
                Write-Output ("PAGE {0} FAIL {1}" -f $i, $_.Exception.Message)
            }
        }
    } finally {
        $pres.Close()
    }
} finally {
    $app.Quit()
}
"""


def _powerpnt_pids() -> set[str] | None:
    """Snapshot running POWERPNT.EXE PIDs (win32 only).

    Returns None when the snapshot cannot be reliably obtained so callers MUST
    skip POWERPNT cleanup rather than risking killing pre-existing user sessions.
    """
    if sys.platform != "win32":
        return set()
    try:
        proc = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            timeout=15,
        )
    except Exception:
        return None
    if proc.returncode != 0:
        return None
    pids: set[str] = set()
    for line in (proc.stdout or "").splitlines():
        parts = [p.strip().strip('"') for p in line.split('","')]
        if len(parts) >= 2 and parts[1].isdigit():
            pids.add(parts[1])
    return pids


def _extract_com_pid(stdout: str) -> str | None:
    for line in (stdout or "").splitlines():
        line = line.strip()
        if line.startswith("COM_PID "):
            tok = line.split(" ", 1)[1].strip()
            if tok.isdigit():
                return tok
    return None


def _select_owned_powerpnt_pids(
    pids_before: set[str] | None,
    pids_after: set[str] | None,
    com_pid: str | None = None,
) -> set[str]:
    """Return only POWERPNT PIDs proven to belong to this COM invocation."""
    if pids_before is None or pids_after is None:
        return set()
    new_pids = pids_after - pids_before
    if not new_pids:
        return set()
    if com_pid is not None:
        return {com_pid} if com_pid in new_pids else set()
    if len(new_pids) == 1:
        return new_pids
    return set()


def _kill_registered_pids(pids: set[str]) -> None:
    for pid in sorted(pids):
        try:
            subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True, timeout=15)
        except Exception:
            pass


def _parse_com_page_checks(stdout: str) -> list[dict[str, Any]]:
    checks: list[dict[str, Any]] = []
    for line in (stdout or "").splitlines():
        line = line.strip()
        if not line.startswith("PAGE "):
            continue
        parts = line.split(" ", 3)
        entry: dict[str, Any] = {
            "check": "com_page_export",
            "page": parts[1] if len(parts) > 1 else "?",
            "ok": len(parts) > 2 and parts[2] == "OK",
        }
        if not entry["ok"] and len(parts) > 3:
            entry["error"] = parts[3][:200]
        checks.append(entry)
    return checks


class PowerPointComRenderer:
    """EXPERIMENTAL Windows PowerPoint COM renderer (win32 only, AC-57).

    Security boundaries: paths travel via environment variables (never string-
    interpolated into script source), the deck opens read-only with no window and
    macros disabled, only this backend's own spawned process tree is killed on
    timeout (no global taskkill by image name), and Close/Quit run in finally.
    Must not be treated as a delivery dependency until real Windows E2E passes.
    """

    backend_id = "powerpoint_com"
    fidelity_tier = "ms_office"
    experimental = True

    @staticmethod
    def _find_powershell() -> str | None:
        if sys.platform != "win32":
            return None
        return shutil.which("powershell") or shutil.which("pwsh")

    def probe(self) -> dict[str, Any] | None:
        ps = self._find_powershell()
        if not ps:
            return None
        return {
            "backend_id": self.backend_id,
            "fidelity_tier": self.fidelity_tier,
            "powershell": ps,
            "experimental": True,
        }

    def render(
        self,
        pptx_path: Path,
        work_dir: Path,
        dpi: int = 150,
        timeout_sec: int = 120,
    ) -> list[Path]:
        info = self.probe()
        if not info:
            raise EngineError(
                "RENDERER_UNAVAILABLE",
                "PowerPoint COM backend requires win32 with PowerShell available.",
                {"backend_id": self.backend_id},
            )
        work_dir.mkdir(parents=True, exist_ok=True)
        for stale in work_dir.glob("slide-*.png"):
            stale.unlink(missing_ok=True)

        encoded = base64.b64encode(_COM_EXPORT_PS.encode("utf-16-le")).decode("ascii")
        env = dict(os.environ)
        env["DSH_PPTX_SRC"] = str(Path(pptx_path).resolve())
        env["DSH_PPT_OUT"] = str(work_dir.resolve())
        env["DSH_PPT_WIDTH"] = str(max(960, int(dpi * 13.333)))
        com_profile_dir = tempfile.mkdtemp(prefix="dsh_ppt_com_profile_")
        env["USERPROFILE"] = com_profile_dir

        pids_before = _powerpnt_pids()
        proc = subprocess.Popen(
            [info["powershell"], "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        try:
            try:
                stdout, stderr = proc.communicate(timeout=timeout_sec)
            except subprocess.TimeoutExpired:
                subprocess.run(
                    ["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True
                )
                owned = _select_owned_powerpnt_pids(pids_before, _powerpnt_pids())
                if owned:
                    _kill_registered_pids(owned)
                try:
                    proc.communicate(timeout=10)
                except Exception:
                    pass
                raise EngineError(
                    "RENDER_PREVIEW_FAILED",
                    f"PowerPoint COM export timed out after {timeout_sec}s; spawned process tree (PID {proc.pid}) terminated.",
                    {
                        "backend_id": self.backend_id,
                        "pid": proc.pid,
                        "powerpnt_registry_cleanup": bool(owned),
                        "checks": [
                            {
                                "check": "com_export_timeout",
                                "ok": False,
                                "timeout_sec": timeout_sec,
                            }
                        ],
                    },
                )

            checks = _parse_com_page_checks(stdout)
            failed_pages = [c for c in checks if not c.get("ok")]
            owned = _select_owned_powerpnt_pids(
                pids_before, _powerpnt_pids(), com_pid=_extract_com_pid(stdout)
            )
            if owned:
                _kill_registered_pids(owned)
        finally:
            shutil.rmtree(com_profile_dir, ignore_errors=True)

        pngs = sorted(work_dir.glob("slide-*.png"), key=_slide_png_sort_key)
        if not pngs and (proc.returncode != 0 or failed_pages):
            raise EngineError(
                "RENDERER_UNAVAILABLE",
                f"PowerPoint COM produced no pages (rc={proc.returncode}, failed_exports={len(failed_pages)}); COM backend unavailable.",
                {
                    "stderr": (stderr or "").strip()[-400:],
                    "backend_id": self.backend_id,
                    "checks": checks,
                },
            )
        if proc.returncode != 0 or failed_pages or not pngs:
            raise EngineError(
                "RENDER_PREVIEW_FAILED",
                f"PowerPoint COM export failed (rc={proc.returncode}, pages={len(pngs)}, failed_exports={len(failed_pages)}).",
                {
                    "stderr": (stderr or "").strip()[-400:],
                    "backend_id": self.backend_id,
                    "checks": checks,
                },
            )
        return pngs


_RENDERER_REGISTRY: dict[str, RendererBackend] = {}


def register_renderer(backend: RendererBackend) -> None:
    """Register a visual renderer backend by its backend_id."""
    _RENDERER_REGISTRY[backend.backend_id] = backend


def resolve_renderer(backend: str = "auto", *, allow_experimental: bool = False) -> RendererBackend | None:
    """Resolve a probed RendererBackend by name or 'auto' (auto skips experimental backends)."""
    if backend == "auto":
        for candidate in _RENDERER_REGISTRY.values():
            if not allow_experimental and getattr(candidate, "experimental", False) is True:
                continue
            if candidate.probe() is not None:
                return candidate
        return None
    candidate = _RENDERER_REGISTRY.get(backend)
    if candidate is None or candidate.probe() is None:
        return None
    return candidate


def is_experimental_backend(backend_id: str | None) -> bool:
    if not backend_id:
        return False
    cand = _RENDERER_REGISTRY.get(str(backend_id))
    return bool(cand is not None and getattr(cand, "experimental", False) is True)


register_renderer(LibreOfficeRenderer())
register_renderer(PowerPointComRenderer())


def check_page_count(png_paths: list[Path], expected_count: int | None) -> dict[str, Any]:
    """Verify rendered PNG count matches expected slide count."""
    actual = len(png_paths)
    if expected_count is not None and actual != expected_count:
        raise EngineError(
            "RENDER_PAGE_COUNT_MISMATCH",
            f"Rendered page count ({actual}) != expected slide count ({expected_count}).",
            {"actual": actual, "expected": expected_count},
        )
    return {"actual": actual, "expected": expected_count, "ok": True}


def check_blank_suspect(img: Image.Image) -> bool:
    """Advisory check for near-blank rendered slides (never hard-fails)."""
    gray = img.convert("L")
    stat = ImageStat.Stat(gray)
    return float(stat.stddev[0]) < 1.5


def check_dimensions_and_aspect(
    png_paths: list[Path],
    expected_aspect: float | None = None,
    tolerance: float = 0.05,
) -> list[dict[str, Any]]:
    """Inspect PNG dimensions, aspect ratio consistency, and advisory blank_suspect flag."""
    results: list[dict[str, Any]] = []
    baseline_aspect: float | None = expected_aspect
    for p in png_paths:
        with Image.open(p) as img:
            width, height = img.size
            if width <= 0 or height <= 0:
                raise EngineError("RENDER_PREVIEW_FAILED", f"Invalid PNG dimensions in {p.name}: {width}x{height}")
            aspect = width / height
            if baseline_aspect is None:
                baseline_aspect = aspect
            elif abs(aspect - baseline_aspect) > tolerance:
                raise EngineError(
                    "RENDER_ASPECT_MISMATCH",
                    f"Rendered page '{p.name}' aspect ratio {aspect:.3f} deviates from expected {baseline_aspect:.3f}.",
                    {"page": p.name, "width": width, "height": height, "expected_aspect": baseline_aspect},
                )
            blank = check_blank_suspect(img)
        results.append(
            {
                "path": p,
                "width": width,
                "height": height,
                "blank_suspect": blank,
            }
        )
    return results


def build_contact_sheet(
    png_paths: list[Path],
    out_dir: Path,
    *,
    page_ids: list[str] | None = None,
    max_per_sheet: int = 16,
) -> list[dict[str, Any]]:
    """Build paginated contact sheet PNGs (max 16 slides per sheet) using Pillow."""
    if not png_paths:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    ids = page_ids if page_ids and len(page_ids) == len(png_paths) else [f"p{i + 1:02d}" for i in range(len(png_paths))]
    total_sheets = math.ceil(len(png_paths) / max_per_sheet)
    sheets: list[dict[str, Any]] = []

    thumb_w, thumb_h = 480, 270
    pad = 16
    for sheet_idx in range(total_sheets):
        start = sheet_idx * max_per_sheet
        chunk_paths = png_paths[start : start + max_per_sheet]
        chunk_ids = ids[start : start + max_per_sheet]
        cols = min(4, len(chunk_paths))
        rows = math.ceil(len(chunk_paths) / cols)
        canvas = Image.new("RGB", (cols * thumb_w + (cols + 1) * pad, rows * thumb_h + (rows + 1) * pad), (240, 242, 245))

        for i, p in enumerate(chunk_paths):
            r, c = divmod(i, cols)
            x = pad + c * (thumb_w + pad)
            y = pad + r * (thumb_h + pad)
            with Image.open(p) as im:
                rgb = im.convert("RGB")
                rgb.thumbnail((thumb_w, thumb_h), Image.Resampling.LANCZOS)
                ox = x + (thumb_w - rgb.width) // 2
                oy = y + (thumb_h - rgb.height) // 2
                canvas.paste(rgb, (ox, oy))

        fname = "contact-sheet.png" if total_sheets == 1 else f"contact-sheet-{sheet_idx + 1:02d}.png"
        out_path = out_dir / fname
        canvas.save(out_path, format="PNG")
        sheets.append(
            {
                "sheet_index": sheet_idx + 1,
                "path": str(out_path),
                "sha256": file_sha256(out_path),
                "page_ids": chunk_ids,
            }
        )
    return sheets


def diff_render_pages(prev_report: dict[str, Any], curr_report: dict[str, Any]) -> dict[str, Any]:
    """Compare two render reports page-by-page using decoded RGB pixels (with SHA-256 fallback)."""
    prev_pages = {str(p["page_id"]): p for p in prev_report.get("pages", []) if isinstance(p, dict) and p.get("page_id")}
    curr_pages = {str(p["page_id"]): p for p in curr_report.get("pages", []) if isinstance(p, dict) and p.get("page_id")}

    changed_pages: list[str] = []
    unchanged_pages: list[str] = []
    added_pages: list[str] = []
    removed_pages = [pid for pid in prev_pages if pid not in curr_pages]

    for pid, curr_p in curr_pages.items():
        if pid not in prev_pages:
            changed_pages.append(pid)
            added_pages.append(pid)
            continue
        prev_p = prev_pages[pid]
        prev_path = Path(str(prev_p.get("path", "")))
        curr_path = Path(str(curr_p.get("path", "")))
        if prev_path.is_file() and curr_path.is_file():
            with Image.open(prev_path) as im1, Image.open(curr_path) as im2:
                if im1.size != im2.size:
                    changed_pages.append(pid)
                else:
                    diff = ImageChops.difference(im1.convert("RGB"), im2.convert("RGB"))
                    if diff.getbbox() is not None:
                        changed_pages.append(pid)
                    else:
                        unchanged_pages.append(pid)
        else:
            if prev_p.get("png_sha256") != curr_p.get("png_sha256"):
                changed_pages.append(pid)
            else:
                unchanged_pages.append(pid)

    return {
        "changed_pages": changed_pages,
        "unchanged_pages": unchanged_pages,
        "added_pages": added_pages,
        "removed_pages": removed_pages,
    }


def _run_dir_for(ws: Path, run_id: str) -> Path:
    if not run_id or not isinstance(run_id, str) or not _ID_RE.match(run_id):
        raise EngineError("INVALID_PATH", f"Invalid run_id: {run_id!r}")
    rdir = resolve_writable_workspace_path(ws / ".ppt-expert" / "runs" / run_id, ws)
    if not (rdir / "run_state.json").is_file():
        raise EngineError("RUN_NOT_FOUND", f"Run state not found in {rdir}")
    return rdir


def _expected_aspect_from_contract(rdir: Path) -> float | None:
    cpath = rdir / "design_contract.json"
    if not cpath.is_file():
        return None
    try:
        contract = json.loads(cpath.read_text(encoding="utf-8"))
        canvas = contract.get("canvas") or {}
        w = float(canvas.get("width_in", 0))
        h = float(canvas.get("height_in", 0))
        if w > 0 and h > 0:
            return w / h
    except Exception:
        return None
    return None


def _persist_unverified_render(
    rdir: Path,
    ws: Path,
    run_id: str,
    state: dict[str, Any],
    manifest: dict[str, Any],
    src: Path,
    export_sha: str,
    backend_req: str,
    checks: list[dict[str, Any]] | None = None,
    failure_code: str | None = None,
) -> None:
    render_id = f"r{int(state.get('revision', 1)):03d}_{export_sha[:8]}_unverified"
    render_dir = resolve_writable_workspace_path(rdir / ".review" / "renders" / render_id, ws)
    report = {
        "schema_version": "2.0",
        "render_id": render_id,
        "run_id": run_id,
        "revision": int(state.get("revision", 1)),
        "status": "UNVERIFIED",
        "visual_verified": False,
        "delivery_eligible": False,
        "pptx_path": str(src),
        "export_sha256": export_sha,
        "backend_id": backend_req,
        "fidelity_tier": None,
        "pages": [],
        "checks": checks or [],
        **({"failure_code": failure_code} if failure_code else {}),
        "contact_sheets": [],
        "render_sha256": None,
        "rendered_at": _utc_now(),
    }
    atomic_write_json(render_dir / "render_report.json", report)
    atomic_write_json(rdir / "render_report.json", report)


def render_pptx_preview(
    pptx_path: str | Path | None = None,
    workspace_root: str | Path = ".",
    output_dir: str | Path | None = None,
    *,
    run_id: str | None = None,
    required: bool = False,
    contact_sheet: bool = False,
    backend: str = "auto",
    timeout_sec: int = 120,
    dpi: int = 150,
) -> dict[str, Any]:
    """Render PPTX pages to PNG via RendererBackend; fails closed on --required or stale builds."""
    ws = Path(workspace_root).resolve()

    rdir: Path | None = None
    state: dict[str, Any] = {}
    manifest: dict[str, Any] = {}
    ordered_slide_ids: list[str] = []
    expected_aspect: float | None = None

    if run_id is not None:
        rdir = _run_dir_for(ws, run_id)
        state = json.loads((rdir / "run_state.json").read_text(encoding="utf-8"))
        bm_path = rdir / "build_manifest.json"
        if not bm_path.is_file():
            raise EngineError("STALE_BUILD_ARTIFACT", "build_manifest.json is missing; run build-pptx first.")
        manifest = json.loads(bm_path.read_text(encoding="utf-8"))
        if manifest.get("stale"):
            raise EngineError("STALE_BUILD_ARTIFACT", "build_manifest.json is stale; rebuild via build-pptx.")
        if int(manifest.get("revision", -1)) != int(state.get("revision", -2)):
            raise EngineError("STALE_BUILD_ARTIFACT", "build_manifest revision mismatch against run_state.json.")
        raw_export = manifest.get("export_path")
        if not raw_export:
            raise EngineError("STALE_BUILD_ARTIFACT", "build_manifest.json missing export_path.")
        src = resolve_contained_path(raw_export, [ws, project_root()])
        validate_pptx_archive(src, error_code="INVALID_PPTX")
        export_sha = file_sha256(src)
        if export_sha != manifest.get("export_sha256"):
            raise EngineError("STALE_BUILD_ARTIFACT", "Export PPTX digest does not match build_manifest.json.")
        if pptx_path is not None:
            explicit_src = resolve_contained_path(pptx_path, [ws, project_root()])
            validate_pptx_archive(explicit_src, error_code="INVALID_PPTX")
            if file_sha256(explicit_src) != export_sha:
                raise EngineError(
                    "STALE_BUILD_ARTIFACT",
                    "Provided --pptx does not match active build_manifest.json export_sha256.",
                )
        ordered_slide_ids = [str(s["slide_id"]) for s in manifest.get("ordered_slides", []) if s.get("slide_id")]
        expected_aspect = _expected_aspect_from_contract(rdir)
    else:
        if pptx_path is None:
            raise EngineError("INVALID_ARGUMENTS", "Either --pptx or --run-id must be provided.")
        src = resolve_contained_path(pptx_path, [ws, project_root()])
        validate_pptx_archive(src, error_code="INVALID_PPTX")
        export_sha = file_sha256(src)

    renderer = resolve_renderer(backend)
    if renderer is None:
        if required:
            if rdir is not None:
                _persist_unverified_render(rdir, ws, run_id, state, manifest, src, export_sha, backend)  # type: ignore[arg-type]
            raise EngineError(
                "RENDERER_UNAVAILABLE",
                "No visual renderer backend is available in this environment.",
                {"backend": backend, "run_id": run_id},
            )
        return {
            "ok": True,
            "status": "SKIPPED_NO_RENDERER",
            "visual_verified": False,
            "delivery_eligible": False,
            **({"run_id": run_id} if run_id is not None else {}),
            "pptx_path": str(src),
            "export_sha256": export_sha,
            "renderer": None,
            "pages": [],
            "reason": "LibreOffice (soffice) or pdftoppm is unavailable in this environment.",
        }

    convenience_dir: Path | None = None
    if rdir is not None:
        rev_num = int(state.get("revision", 1))
        base_rid = f"r{rev_num:03d}_{export_sha[:16]}"
        counter = 1
        while True:
            render_id = f"{base_rid}_r{counter}"
            out_dir = resolve_writable_workspace_path(rdir / ".review" / "renders" / render_id, ws)
            if not out_dir.exists():
                break
            counter += 1
        if output_dir is not None:
            convenience_dir = resolve_writable_workspace_path(output_dir, ws)
            renders_root = (rdir / ".review" / "renders").resolve()
            if convenience_dir == renders_root or renders_root in convenience_dir.parents:
                raise EngineError(
                    "INVALID_PATH",
                    "output_dir cannot resolve inside .review/renders when run_id is specified.",
                    {"output_dir": str(convenience_dir), "renders_root": str(renders_root)},
                )
    else:
        render_id = f"standalone_{export_sha[:12]}"
        out_dir = (
            resolve_writable_workspace_path(output_dir, ws)
            if output_dir is not None
            else resolve_writable_workspace_path(ws / ".ppt-expert" / "preview" / export_sha[:12], ws)
        )

    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        png_paths = renderer.render(src, out_dir, dpi=dpi, timeout_sec=timeout_sec)
    except EngineError as exc:
        if rdir is not None and required:
            detail = exc.detail if isinstance(exc.detail, dict) else {}
            _persist_unverified_render(
                rdir,
                ws,
                run_id,  # type: ignore[arg-type]
                state,
                manifest,
                src,
                export_sha,
                backend,
                checks=detail.get("checks"),
                failure_code=exc.code,
            )
        raise

    prs = Presentation(str(src))
    expected_count = len(ordered_slide_ids) if ordered_slide_ids else len(prs.slides)
    check_page_count(png_paths, expected_count)
    dim_checks = check_dimensions_and_aspect(png_paths, expected_aspect=expected_aspect)

    if len(ordered_slide_ids) != len(png_paths):
        ordered_slide_ids = [f"p{i + 1:02d}" for i in range(len(png_paths))]

    pages: list[dict[str, Any]] = []
    for sid, info in zip(ordered_slide_ids, dim_checks):
        png_p: Path = info["path"]
        entry: dict[str, Any] = {
            "page_id": sid,
            "path": str(png_p),
            "png_sha256": file_sha256(png_p),
            "width": info["width"],
            "height": info["height"],
            "blank_suspect": info["blank_suspect"],
            "media_type": "image/png",
        }
        if rdir is not None:
            try:
                entry["rel_path"] = str(png_p.relative_to(rdir))
            except ValueError:
                entry["rel_path"] = str(png_p)
        pages.append(entry)

    contact_sheets: list[dict[str, Any]] = []
    if contact_sheet and png_paths:
        contact_sheets = build_contact_sheet(png_paths, out_dir, page_ids=ordered_slide_ids)

    render_sha256 = canonical_sha256(
        {
            "export_sha256": export_sha,
            "backend_id": renderer.backend_id,
            "pages": [
                {
                    "page_id": p["page_id"],
                    "png_sha256": p["png_sha256"],
                    "width": p["width"],
                    "height": p["height"],
                }
                for p in pages
            ],
        }
    )

    probe_meta = renderer.probe() or {"backend_id": renderer.backend_id, "fidelity_tier": renderer.fidelity_tier}
    is_exp = bool(getattr(renderer, "experimental", False) is True or probe_meta.get("experimental") is True)
    report: dict[str, Any] = {
        "ok": True,
        "schema_version": "2.0",
        "render_id": render_id,
        **({"run_id": run_id, "revision": int(state.get("revision", 1))} if run_id is not None else {}),
        "status": "RENDERED",
        "visual_verified": True,
        "experimental": is_exp,
        "delivery_eligible": not is_exp,
        "pptx_path": str(src),
        "export_sha256": export_sha,
        "backend_id": renderer.backend_id,
        "fidelity_tier": renderer.fidelity_tier,
        "dpi": dpi,
        "renderer": probe_meta,
        "output_dir": str(out_dir),
        "pages": pages,
        "contact_sheets": contact_sheets,
        "render_sha256": render_sha256,
        "rendered_at": _utc_now(),
    }

    if rdir is not None:
        rework_res = build_and_write_rework_receipt(
            rdir,
            out_dir,
            report,
            ordered_slide_ids,
            diff_render_pages,
        )
        if rework_res is not None:
            receipt_path, receipt_doc = rework_res
            report["rework_receipt_path"] = str(receipt_path)
            report["rework_receipt"] = receipt_doc

        atomic_write_json(out_dir / "render_report.json", report)
        atomic_write_json(rdir / "render_report.json", report)
        if convenience_dir is not None and convenience_dir != out_dir:
            convenience_dir.mkdir(parents=True, exist_ok=True)
            for png_p in png_paths:
                shutil.copy2(png_p, convenience_dir / png_p.name)
            for cs in contact_sheets:
                cs_p = Path(cs["path"])
                if cs_p.is_file():
                    shutil.copy2(cs_p, convenience_dir / cs_p.name)
            if rework_res is not None and rework_res[0].is_file():
                shutil.copy2(rework_res[0], convenience_dir / rework_res[0].name)
            atomic_write_json(convenience_dir / "render_report.json", report)

    return report
