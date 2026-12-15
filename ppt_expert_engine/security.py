"""Security, path containment, atomic persistence, and safe XML/PPTX screening."""

from __future__ import annotations

import hashlib
import json
import os
import re
import uuid
import zipfile
from pathlib import Path
from typing import Any, Iterable

import defusedxml.ElementTree as DefusedET
import yaml

from .errors import EngineError

_EXTERNAL_URI_RE = re.compile(r"^(?:https?|ftp|file|javascript):", re.IGNORECASE)
_MAX_PPTX_UNCOMPRESSED_BYTES = 512 * 1024 * 1024  # 512 MB T1/T2 guard


def project_root() -> Path:
    """Return the canonical repository root (or packaged engine root)."""
    return Path(__file__).resolve().parent.parent


def resolve_contained_path(raw_path: str | Path, allowed_roots: Iterable[Path]) -> Path:
    """Resolve realpath and fail closed if outside allowed_roots or containing '..'."""
    if not raw_path or (isinstance(raw_path, str) and not raw_path.strip()):
        raise EngineError("INVALID_PATH", "Empty path is not allowed.")
    raw_str = str(raw_path)
    # Reject explicit parent traversal segments before resolution as defense-in-depth.
    if ".." in Path(raw_str).parts:
        raise EngineError("INVALID_PATH", f"Parent traversal '..' is forbidden: {raw_str}")
    resolved = Path(os.path.realpath(raw_str))
    roots = [Path(os.path.realpath(str(r))) for r in allowed_roots]
    for root in roots:
        try:
            resolved.relative_to(root)
            return resolved
        except ValueError:
            continue
    raise EngineError(
        "INVALID_PATH",
        f"Path escapes allowed roots: {raw_str}",
        {"resolved": str(resolved)},
    )


def canonical_json(obj: Any) -> str:
    """Return deterministic canonical JSON string."""
    return json.dumps(obj, sort_keys=True, separators=(",", ":"), ensure_ascii=False)


def canonical_sha256(obj: Any) -> str:
    """Compute SHA-256 over canonical JSON representation."""
    return hashlib.sha256(canonical_json(obj).encode("utf-8")).hexdigest()


def atomic_write_bytes(target: Path, data: bytes) -> None:
    """Write bytes atomically via same-directory temp file + fsync + os.replace."""
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.parent / f".{target.name}.tmp.{os.getpid()}.{uuid.uuid4().hex[:8]}"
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


def atomic_write_text(target: Path, text: str) -> None:
    atomic_write_bytes(target, text.encode("utf-8"))


def atomic_write_json(target: Path, obj: Any) -> None:
    atomic_write_text(target, json.dumps(obj, indent=2, ensure_ascii=False) + "\n")


def atomic_write_yaml(target: Path, obj: Any) -> None:
    atomic_write_text(target, yaml.safe_dump(obj, allow_unicode=True, sort_keys=False))


def parse_xml_safe(content: str | bytes):
    """Parse XML/SVG with defusedxml and reject external URI references."""
    try:
        root = DefusedET.fromstring(content)
    except Exception as exc:
        raise EngineError("UNSAFE_XML", f"XML parsing rejected: {exc}") from exc

    for elem in root.iter():
        for attr_name, attr_val in elem.attrib.items():
            local_attr = attr_name.split("}")[-1].lower()
            if local_attr in {"href", "src"} and _EXTERNAL_URI_RE.match(attr_val.strip()):
                raise EngineError(
                    "UNSAFE_XML_EXTERNAL_REF",
                    f"External URI reference is forbidden in {local_attr}: {attr_val}",
                )
    return root


def validate_pptx_archive(pptx_path: Path) -> None:
    """Fail-closed pre-screening for .pptx files before delegating to ppt-master."""
    if not pptx_path.exists() or not pptx_path.is_file():
        raise EngineError("DISTILL_FAILED", f"Source PPTX not found: {pptx_path}")
    if pptx_path.suffix.lower() == ".pptm":
        raise EngineError("UNSUPPORTED_MACRO_FORMAT", "Macro-enabled .pptm files are forbidden.")
    if pptx_path.suffix.lower() != ".pptx":
        raise EngineError("DISTILL_FAILED", f"Expected .pptx file, got: {pptx_path.suffix}")
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = zf.namelist()
            if "[Content_Types].xml" not in names:
                raise EngineError("DISTILL_FAILED", "Invalid PPTX: missing [Content_Types].xml")
            total_uncompressed = 0
            for info in zf.infolist():
                total_uncompressed += info.file_size
                if total_uncompressed > _MAX_PPTX_UNCOMPRESSED_BYTES:
                    raise EngineError("DISTILL_FAILED", "PPTX exceeds maximum uncompressed size limit.")
                if info.filename.lower().endswith("vbaproject.bin"):
                    raise EngineError(
                        "UNSUPPORTED_MACRO_FORMAT",
                        "Embedded vbaProject.bin macro payload is forbidden.",
                    )
            for info in zf.infolist():
                lower_name = info.filename.lower()
                if lower_name.endswith((".xml", ".rels", ".svg")):
                    parse_xml_safe(zf.read(info.filename))
    except EngineError:
        raise
    except zipfile.BadZipFile as exc:
        raise EngineError("DISTILL_FAILED", f"Corrupted PPTX archive: {exc}") from exc
