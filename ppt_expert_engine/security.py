"""Security, path containment, atomic persistence, and safe XML/PPTX screening."""

from __future__ import annotations

import hashlib
import json
import os
import posixpath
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
_READONLY_ENGINE_DIRS = (
    "presets",
    "themes",
    "ppt_expert_engine",
    "third_party",
    "scripts",
    "openspec",
    "plugins",
)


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


def resolve_writable_workspace_path(raw_path: str | Path, workspace_root: Path) -> Path:
    """Resolve a writable path inside workspace_root while protecting read-only engine dirs."""
    resolved = resolve_contained_path(raw_path, [workspace_root])
    root = project_root()
    for ro_dir in _READONLY_ENGINE_DIRS:
        ro_resolved = Path(os.path.realpath(str(root / ro_dir)))
        try:
            resolved.relative_to(ro_resolved)
            raise EngineError(
                "INVALID_PATH",
                f"Cannot write into read-only engine directory '{ro_dir}': {raw_path}",
            )
        except ValueError:
            continue
    return resolved


def canonical_json(obj: Any) -> str:
    """Return deterministic canonical JSON string (rejecting NaN/Infinity)."""
    try:
        return json.dumps(obj, sort_keys=True, separators=(",", ":"), ensure_ascii=False, allow_nan=False)
    except ValueError as exc:
        raise EngineError("INVALID_JSON", f"Non-finite or unserializable JSON value: {exc}") from exc


def canonical_sha256(obj: Any) -> str:
    """Compute SHA-256 over canonical JSON representation."""
    return hashlib.sha256(canonical_json(obj).encode("utf-8")).hexdigest()


def file_sha256(path: Path) -> str:
    """Compute hex SHA-256 digest of a file's raw bytes."""
    return hashlib.sha256(path.read_bytes()).hexdigest()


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
    try:
        payload = json.dumps(obj, indent=2, ensure_ascii=False, allow_nan=False) + "\n"
    except ValueError as exc:
        raise EngineError("INVALID_JSON", f"Non-finite or unserializable JSON value: {exc}") from exc
    atomic_write_text(target, payload)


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


def _validate_opc_rels(
    member_name: str,
    root: Any,
    *,
    collect_external_media: list[dict[str, str]] | None = None,
) -> None:
    """Reject external OOXML relationships and package-escaping relative targets."""
    base_dir = posixpath.dirname(member_name)
    if base_dir.endswith("/_rels"):
        source_dir = base_dir[: -len("/_rels")]
    elif base_dir == "_rels":
        source_dir = ""
    else:
        source_dir = base_dir

    for elem in root.iter():
        local_tag = elem.tag.split("}")[-1].lower()
        if local_tag != "relationship":
            continue
        target_mode = str(elem.attrib.get("TargetMode", "")).strip()
        target = str(elem.attrib.get("Target", "")).strip()
        rel_type = str(elem.attrib.get("Type", "")).strip().lower()
        if target_mode.lower() == "external" or _EXTERNAL_URI_RE.match(target):
            if collect_external_media is not None and any(
                k in rel_type for k in ("image", "media", "video", "audio")
            ):
                collect_external_media.append({"member": member_name, "target": target})
                continue
            raise EngineError(
                "UNSAFE_XML_EXTERNAL_REF",
                f"External OOXML relationship is forbidden in {member_name}: {target}",
            )
        if not target:
            continue
        if "\\" in target:
            raise EngineError(
                "UNSAFE_XML_EXTERNAL_REF",
                f"Backslash path is forbidden in OOXML relationship {member_name}: {target}",
            )
        rel_target = posixpath.normpath(target.lstrip("/")) if target.startswith("/") else posixpath.normpath(
            posixpath.join(source_dir, target)
        )
        if rel_target == ".." or rel_target.startswith("../"):
            raise EngineError(
                "UNSAFE_XML_EXTERNAL_REF",
                f"OOXML relationship target escapes package root in {member_name}: {target}",
            )


def validate_pptx_archive(
    pptx_path: Path,
    *,
    error_code: str = "DISTILL_FAILED",
    collect_external_media: bool = False,
) -> list[dict[str, str]]:
    """Fail-closed pre-screening for .pptx files before delegating to ppt-master or python-pptx."""
    if not pptx_path.exists() or not pptx_path.is_file():
        raise EngineError(error_code, f"Source PPTX not found: {pptx_path}")
    if pptx_path.suffix.lower() == ".pptm":
        raise EngineError("UNSUPPORTED_MACRO_FORMAT", "Macro-enabled .pptm files are forbidden.")
    if pptx_path.suffix.lower() != ".pptx":
        raise EngineError(error_code, f"Expected .pptx file, got: {pptx_path.suffix}")
    external_media: list[dict[str, str]] = []
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = zf.namelist()
            if len(names) != len(set(names)):
                raise EngineError(error_code, "Invalid PPTX: duplicate ZIP member names detected.")
            if "[Content_Types].xml" not in names:
                raise EngineError(error_code, "Invalid PPTX: missing [Content_Types].xml")
            total_uncompressed = 0
            for info in zf.infolist():
                if info.filename.startswith("/") or ".." in Path(info.filename).parts or "\\" in info.filename:
                    raise EngineError(error_code, f"Unsafe ZIP member path: {info.filename}")
                total_uncompressed += info.file_size
                if total_uncompressed > _MAX_PPTX_UNCOMPRESSED_BYTES:
                    raise EngineError(error_code, "PPTX exceeds maximum uncompressed size limit.")
                if info.filename.lower().endswith("vbaproject.bin"):
                    raise EngineError(
                        "UNSUPPORTED_MACRO_FORMAT",
                        "Embedded vbaProject.bin macro payload is forbidden.",
                    )
            for info in zf.infolist():
                lower_name = info.filename.lower()
                if lower_name.endswith((".xml", ".rels", ".svg")):
                    root = parse_xml_safe(zf.read(info.filename))
                    if lower_name.endswith(".rels"):
                        _validate_opc_rels(
                            info.filename,
                            root,
                            collect_external_media=external_media if collect_external_media else None,
                        )
    except EngineError:
        raise
    except zipfile.BadZipFile as exc:
        raise EngineError(error_code, f"Corrupted PPTX archive: {exc}") from exc
    return external_media
