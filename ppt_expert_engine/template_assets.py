"""V6 Template Asset Bundle Manifest, Tamper Detection, and Run Snapshot (Layer 1 & SSOT)."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .distill_schemas import SCHEMA_VERSION
from .errors import EngineError
from .security import atomic_write_json, canonical_sha256, file_sha256

_CORE_ASSET_FILES = (
    "clean_template.pptx",
    "tokens.json",
    "layout_catalog.yaml",
    "s3_semantic_spec.json",
    "track_manifest.json",
)


def is_v6_template(template_dir: Path | str) -> bool:
    """Return True when template_dir contains V6 semantic/track artifacts."""
    tdir = Path(template_dir)
    return (tdir / "s3_semantic_spec.json").is_file() or (tdir / "track_manifest.json").is_file()


def build_manifest(template_dir: Path | str) -> dict[str, Any]:
    """Compute SHA-256 manifest over core template assets and representative_pages/*.svg."""
    tdir = Path(template_dir)
    if not tdir.is_dir():
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            f"Template directory does not exist: {tdir}",
            {"template_dir": str(tdir)},
        )

    files: dict[str, str] = {}
    for rel in _CORE_ASSET_FILES:
        fpath = tdir / rel
        if fpath.is_file():
            files[rel] = file_sha256(fpath)

    rep_dir = tdir / "representative_pages"
    if rep_dir.is_dir():
        for svg_path in sorted(rep_dir.glob("*.svg"), key=lambda p: p.name):
            if svg_path.is_file():
                rel_key = f"representative_pages/{svg_path.name}"
                files[rel_key] = file_sha256(svg_path)

    if not files:
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            f"No template assets found in {tdir}",
            {"template_dir": str(tdir)},
        )

    return {
        "schema_version": SCHEMA_VERSION,
        "files": files,
        "bundle_sha256": canonical_sha256(files),
    }


def verify_bundle(template_dir: Path | str, expected_manifest: dict[str, Any]) -> dict[str, Any]:
    """Verify template_dir assets match expected_manifest; raise TEMPLATE_ASSET_DRIFT on missing/extra/modified."""
    if not isinstance(expected_manifest, dict) or not isinstance(expected_manifest.get("files"), dict):
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            "Expected template asset manifest is missing or malformed.",
        )

    actual = build_manifest(template_dir)
    expected_files: dict[str, str] = {str(k): str(v) for k, v in expected_manifest["files"].items()}
    actual_files: dict[str, str] = actual["files"]

    missing = sorted(set(expected_files) - set(actual_files))
    extra = sorted(set(actual_files) - set(expected_files))
    modified = sorted(k for k in set(expected_files) & set(actual_files) if expected_files[k] != actual_files[k])

    expected_bundle_sha = expected_manifest.get("bundle_sha256")
    bundle_mismatch = bool(expected_bundle_sha and expected_bundle_sha != actual["bundle_sha256"])

    if missing or extra or modified or bundle_mismatch:
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            "Template asset bundle drift detected against frozen manifest.",
            {
                "missing": missing,
                "extra": extra,
                "modified": modified,
                "expected_bundle_sha256": expected_bundle_sha,
                "actual_bundle_sha256": actual["bundle_sha256"],
            },
        )
    return actual


def snapshot_bundle(template_dir: Path | str, run_dir: Path | str) -> dict[str, Any]:
    """Freeze template asset bundle manifest snapshot into run_dir/template_assets_manifest.json."""
    rdir = Path(run_dir)
    rdir.mkdir(parents=True, exist_ok=True)
    manifest = build_manifest(template_dir)
    atomic_write_json(rdir / "template_assets_manifest.json", manifest)
    return manifest


def load_bundle_snapshot(run_dir: Path | str) -> dict[str, Any] | None:
    """Load frozen template_assets_manifest.json from run_dir if present."""
    snap_path = Path(run_dir) / "template_assets_manifest.json"
    if not snap_path.is_file():
        return None
    try:
        data = json.loads(snap_path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            f"Corrupt template_assets_manifest.json in {run_dir}: {exc}",
        ) from exc
    if not isinstance(data, dict) or not isinstance(data.get("files"), dict):
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            f"Malformed template_assets_manifest.json in {run_dir}.",
        )
    return data
