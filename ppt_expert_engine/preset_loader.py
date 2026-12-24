"""Preset loader and strict non-L1 override validator (SSOT)."""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

import yaml

from .errors import EngineError
from .security import canonical_sha256, file_sha256, project_root, resolve_contained_path

_PROFILE_ID_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{1,48}$")
_REF_ID_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{0,64}$")
_RULE_PACK_KEYS = {"style_ref", "visual_style_ref", "layout_mode"}
_ALLOWED_LAYOUT_MODES = {"structured_when_template", "structured", "flat"}


def _presets_dir() -> Path:
    return project_root() / "presets"


def list_presets() -> list[dict[str, Any]]:
    """Return available preset profiles."""
    profiles_dir = _presets_dir() / "profiles"
    items: list[dict[str, Any]] = []
    if not profiles_dir.exists():
        return items
    for p in sorted(profiles_dir.glob("*.yaml")):
        data = yaml.safe_load(p.read_text(encoding="utf-8")) or {}
        items.append(
            {
                "profile_id": data.get("profile_id", p.stem),
                "display_name": data.get("display_name", p.stem),
                "consumption_mode": data.get("consumption_mode"),
                "default_task_type": data.get("default_task_type"),
                "scan_pattern": data.get("scan_pattern"),
                "rule_pack": data.get("rule_pack"),
            }
        )
    return items


def _resolve_rule_pack(
    rule_pack: Any,
    l1_key_set: set[str],
    *,
    is_override: bool = False,
) -> tuple[dict[str, str], dict[str, str]]:
    """Validate rule_pack keys/L1 locks/vendor refs and compute content hashes."""
    err_code = "INVALID_PRESET_OVERRIDE" if is_override else "INVALID_PRESET_PROFILE"
    if not isinstance(rule_pack, dict):
        raise EngineError(err_code, "rule_pack must be a mapping.")
    _check_for_l1_keys(rule_pack, l1_key_set, prefix="rule_pack")

    unknown = sorted(set(rule_pack.keys()) - _RULE_PACK_KEYS)
    if unknown:
        raise EngineError(
            err_code,
            f"Unknown rule_pack key(s): {', '.join(unknown)}",
            {"unknown_keys": unknown, "allowed_keys": sorted(_RULE_PACK_KEYS)},
        )

    for req_key in ("style_ref", "visual_style_ref", "layout_mode"):
        val = rule_pack.get(req_key)
        if not isinstance(val, str) or not val.strip():
            raise EngineError(err_code, f"rule_pack.{req_key} must be a non-empty string.")

    style_ref = rule_pack["style_ref"].strip()
    visual_style_ref = rule_pack["visual_style_ref"].strip()
    layout_mode = rule_pack["layout_mode"].strip()

    if layout_mode not in _ALLOWED_LAYOUT_MODES:
        raise EngineError(
            err_code,
            f"rule_pack.layout_mode={layout_mode!r} must be one of {sorted(_ALLOWED_LAYOUT_MODES)}.",
        )
    if not _REF_ID_RE.match(style_ref):
        raise EngineError(err_code, f"Invalid rule_pack.style_ref: {style_ref!r}")
    if not _REF_ID_RE.match(visual_style_ref):
        raise EngineError(err_code, f"Invalid rule_pack.visual_style_ref: {visual_style_ref!r}")

    ppt_master_root = project_root() / "third_party" / "ppt-master" / "skills" / "ppt-master"
    styles_root = ppt_master_root / "templates" / "styles"
    style_dir = resolve_contained_path(styles_root / style_ref, [styles_root])
    if not style_dir.is_dir():
        raise EngineError(err_code, f"Unknown rule_pack.style_ref '{style_ref}' in {styles_root}")

    vstyles_root = ppt_master_root / "references" / "visual-styles"
    vstyle_file = resolve_contained_path(vstyles_root / f"{visual_style_ref}.md", [vstyles_root])
    if not vstyle_file.is_file():
        raise EngineError(err_code, f"Unknown rule_pack.visual_style_ref '{visual_style_ref}' in {vstyles_root}")

    style_files = {
        p.relative_to(style_dir).as_posix(): file_sha256(p)
        for p in sorted(style_dir.rglob("*"))
        if p.is_file()
    }
    hashes = {
        "style_ref_sha256": canonical_sha256(style_files),
        "visual_style_ref_sha256": file_sha256(vstyle_file),
    }
    resolved = {
        "style_ref": style_ref,
        "visual_style_ref": visual_style_ref,
        "layout_mode": layout_mode,
    }
    return resolved, hashes


def _check_for_l1_keys(obj: Any, l1_keys: set[str], prefix: str = "") -> None:
    """Recursively reject any attempt to override L1 keys at top-level or nested levels."""
    if not isinstance(obj, dict):
        return
    for key, val in obj.items():
        full_key = f"{prefix}.{key}" if prefix else str(key)
        lower = str(key).lower()
        if lower in {"l1", "l1_locks"} or str(key) in l1_keys:
            raise EngineError(
                "L1_OVERRIDE_FORBIDDEN",
                f"Overriding L1 invariant '{full_key}' is strictly forbidden.",
                {"key": full_key},
            )
        if isinstance(val, dict):
            _check_for_l1_keys(val, l1_keys, full_key)


_DICT_OVERRIDE_KEYS: dict[str, set[str]] = {
    "layout_checks": {"vertical_void_px", "conclusion_band_px"},
    "title_style_rules": {
        "min_slides",
        "short_title_max_chars",
        "ratio_threshold",
        "max_question_titles",
    },
}


def load_preset(
    profile_id: str = "consulting-async",
    override_path: str | Path | None = None,
    allowed_roots: list[Path] | None = None,
) -> dict[str, Any]:
    """Load SSOT preset + patterns + L1 locks and apply validated L2-L5 overrides."""
    if not profile_id or not isinstance(profile_id, str) or not _PROFILE_ID_RE.match(profile_id):
        raise EngineError("INVALID_PATH", f"Invalid preset profile_id: {profile_id!r}")
    pdir = _presets_dir()
    l1_doc = yaml.safe_load((pdir / "l1_locks.yaml").read_text(encoding="utf-8")) or {}
    l1_locks = l1_doc.get("l1_locks", {})

    profiles_root = pdir / "profiles"
    profile_file = resolve_contained_path(profiles_root / f"{profile_id}.yaml", [profiles_root])
    if not profile_file.exists():
        raise EngineError("UNKNOWN_PRESET_PROFILE", f"Unknown preset profile: {profile_id}")
    profile = yaml.safe_load(profile_file.read_text(encoding="utf-8")) or {}

    patterns_doc = yaml.safe_load((pdir / "slide_patterns.yaml").read_text(encoding="utf-8")) or {}
    l1_key_set = set(l1_locks.keys())

    base_rule_pack: dict[str, str] = {}
    base_rp_hashes: dict[str, str] = {}
    if "rule_pack" in profile and profile["rule_pack"] is not None:
        base_rule_pack, base_rp_hashes = _resolve_rule_pack(profile["rule_pack"], l1_key_set, is_override=False)

    base_payload = {
        "l1_locks": l1_locks,
        "profile": profile,
        "rule_pack_hashes": base_rp_hashes,
        "patterns": patterns_doc.get("patterns", []),
        "charts": patterns_doc.get("charts", {}),
    }
    base_preset_hash = canonical_sha256(base_payload)

    effective_profile = dict(profile)
    effective_rule_pack = dict(base_rule_pack)
    effective_rp_hashes = dict(base_rp_hashes)
    applied_overrides: dict[str, Any] = {}

    if override_path is not None:
        roots = allowed_roots or [project_root(), Path.cwd()]
        resolved_override = resolve_contained_path(override_path, roots)
        if not resolved_override.exists():
            raise EngineError("INVALID_PRESET_OVERRIDE", f"Override file not found: {resolved_override}")
        raw_override = yaml.safe_load(resolved_override.read_text(encoding="utf-8"))
        if raw_override is None:
            raw_override = {}
        if not isinstance(raw_override, dict):
            raise EngineError("INVALID_PRESET_OVERRIDE", "preset_override.yaml must be a YAML mapping.")

        _check_for_l1_keys(raw_override, l1_key_set)

        bounds = profile.get("override_bounds", {})
        for key, val in raw_override.items():
            if key == "rule_pack":
                if not isinstance(val, dict):
                    raise EngineError("INVALID_PRESET_OVERRIDE", "rule_pack override must be a YAML mapping.")
                unknown_rp = sorted(set(val.keys()) - _RULE_PACK_KEYS)
                if unknown_rp:
                    raise EngineError(
                        "INVALID_PRESET_OVERRIDE",
                        f"Unknown rule_pack key(s): {', '.join(unknown_rp)}",
                        {"unknown_keys": unknown_rp, "allowed_keys": sorted(_RULE_PACK_KEYS)},
                    )
                merged_rp = {**effective_rule_pack, **val}
                effective_rule_pack, effective_rp_hashes = _resolve_rule_pack(
                    merged_rp, l1_key_set, is_override=True
                )
                effective_profile["rule_pack"] = effective_rule_pack
                applied_overrides["rule_pack"] = val
                continue
            if key in _DICT_OVERRIDE_KEYS:
                if not isinstance(val, dict):
                    raise EngineError("INVALID_PRESET_OVERRIDE", f"'{key}' override must be a YAML mapping.")
                allowed_inner = _DICT_OVERRIDE_KEYS[key]
                unknown_inner = sorted(set(val.keys()) - allowed_inner)
                if unknown_inner:
                    raise EngineError(
                        "INVALID_PRESET_OVERRIDE",
                        f"Unknown '{key}' key(s): {', '.join(unknown_inner)}",
                        {"key": key, "unknown_keys": unknown_inner, "allowed_keys": sorted(allowed_inner)},
                    )
                for ik, iv in val.items():
                    if isinstance(iv, bool) or not isinstance(iv, (int, float, str)):
                        raise EngineError("INVALID_PRESET_OVERRIDE", f"'{key}.{ik}' must be a finite number or string.")
                    if isinstance(iv, float) and not math.isfinite(iv):
                        raise EngineError("INVALID_PRESET_OVERRIDE", f"'{key}.{ik}' must be a finite number.")
                effective_profile[key] = {**(profile.get(key) or {}), **val}
                applied_overrides[key] = val
                continue
            if key not in bounds:
                raise EngineError(
                    "INVALID_PRESET_OVERRIDE",
                    f"Unknown or non-overridable preset key: '{key}'",
                    {"key": key, "allowed_keys": sorted(bounds.keys())},
                )
            spec = bounds[key]
            if isinstance(spec, list) and len(spec) == 2 and all(isinstance(x, (int, float)) for x in spec):
                if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(float(val)):
                    raise EngineError("INVALID_PRESET_OVERRIDE", f"'{key}' must be a finite number.")
                if key == "max_rework_rounds" and not isinstance(val, int):
                    raise EngineError("INVALID_PRESET_OVERRIDE", "'max_rework_rounds' must be an integer.")
                lo, hi = spec[0], spec[1]
                if val < lo or val > hi:
                    raise EngineError(
                        "INVALID_PRESET_OVERRIDE",
                        f"'{key}'={val} is outside allowed bounds [{lo}, {hi}].",
                        {"key": key, "value": val, "bounds": spec},
                    )
            elif isinstance(spec, list):
                if val not in spec:
                    raise EngineError(
                        "INVALID_PRESET_OVERRIDE",
                        f"'{key}'={val!r} must be one of {spec}.",
                        {"key": key, "value": val, "allowed": spec},
                    )
            effective_profile[key] = val
            applied_overrides[key] = val

        if effective_profile["whitespace_min"] > effective_profile["whitespace_max"]:
            raise EngineError(
                "INVALID_PRESET_OVERRIDE",
                "whitespace_min cannot exceed whitespace_max.",
            )

    effective_payload = {
        "l1_locks": l1_locks,
        "profile": effective_profile,
        "rule_pack_hashes": effective_rp_hashes,
        "patterns": patterns_doc.get("patterns", []),
        "charts": patterns_doc.get("charts", {}),
    }
    effective_preset_hash = canonical_sha256(effective_payload)

    return {
        "profile_id": profile_id,
        "l1_locks": l1_locks,
        "profile": effective_profile,
        "rule_pack": effective_rule_pack,
        "rule_pack_hashes": effective_rp_hashes,
        "patterns": patterns_doc.get("patterns", []),
        "charts": patterns_doc.get("charts", {}),
        "applied_overrides": applied_overrides,
        "base_preset_hash": base_preset_hash,
        "effective_preset_hash": effective_preset_hash,
    }


def load_review_rules() -> dict[str, Any]:
    """Load SSOT review rules from presets/review_rules.yaml with canonical digest."""
    rules_path = _presets_dir() / "review_rules.yaml"
    if not rules_path.is_file():
        raise EngineError("REVIEW_RULES_MISSING", f"Missing SSOT review_rules.yaml at {rules_path}")
    raw = yaml.safe_load(rules_path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise EngineError("INVALID_REVIEW_RULES", "review_rules.yaml must be a YAML mapping.")
    return {
        "review_rules": raw,
        "review_rules_hash": canonical_sha256(raw),
    }
