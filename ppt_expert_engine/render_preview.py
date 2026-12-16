"""Optional post-PPTX visual rendering interface (fails closed on unsafe inputs; never fakes PASS)."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from .errors import EngineError
from .security import project_root, resolve_contained_path, resolve_writable_workspace_path, validate_pptx_archive
from .workflow import file_sha256


def render_pptx_preview(
    pptx_path: str | Path,
    workspace_root: str | Path,
    output_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Render compiled PPTX pages to PNG when LibreOffice + pdftoppm are available; otherwise SKIPPED_NO_RENDERER."""
    ws = Path(workspace_root).resolve()
    src = resolve_contained_path(pptx_path, [ws, project_root()])
    validate_pptx_archive(src, error_code="INVALID_PPTX")
    export_sha = file_sha256(src)

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    if not soffice or not pdftoppm:
        return {
            "ok": True,
            "status": "SKIPPED_NO_RENDERER",
            "visual_verified": False,
            "pptx_path": str(src),
            "export_sha256": export_sha,
            "renderer": None,
            "pages": [],
            "reason": "LibreOffice (soffice) or pdftoppm is unavailable in this environment.",
        }

    out_dir = (
        resolve_writable_workspace_path(output_dir, ws)
        if output_dir is not None
        else resolve_writable_workspace_path(ws / ".ppt-expert" / "preview" / export_sha[:12], ws)
    )
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(src)],
            capture_output=True,
            text=True,
            shell=False,
            check=False,
        )
        pdf_path = tmp_dir / f"{src.stem}.pdf"
        if proc.returncode != 0 or not pdf_path.is_file():
            raise EngineError(
                "RENDER_PREVIEW_FAILED",
                f"LibreOffice PDF conversion failed (rc={proc.returncode}).",
                {"stderr": proc.stderr.strip()[-400:]},
            )
        png_prefix = out_dir / "slide"
        ppm_proc = subprocess.run(
            [pdftoppm, "-png", "-r", "150", str(pdf_path), str(png_prefix)],
            capture_output=True,
            text=True,
            shell=False,
            check=False,
        )
        if ppm_proc.returncode != 0:
            raise EngineError(
                "RENDER_PREVIEW_FAILED",
                f"pdftoppm PNG rendering failed (rc={ppm_proc.returncode}).",
                {"stderr": ppm_proc.stderr.strip()[-400:]},
            )

    pages = sorted(str(p) for p in out_dir.glob("slide-*.png"))
    return {
        "ok": True,
        "status": "RENDERED",
        "visual_verified": False,
        "pptx_path": str(src),
        "export_sha256": export_sha,
        "renderer": {"soffice": soffice, "pdftoppm": pdftoppm},
        "output_dir": str(out_dir),
        "pages": pages,
    }
