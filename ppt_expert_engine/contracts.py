"""Contract freeze & asset listing (SSOT composition)."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .distill import load_registry, resolve_template_dir
from .errors import EngineError
from .preset_loader import list_presets, load_preset
from .security import atomic_write_json, canonical_sha256, project_root, resolve_contained_path
from .theme_validator import list_themes, load_and_validate_theme


def list_assets() -> dict[str, Any]:
    """Return unified JSON asset catalog for V1 chat and V2 UI."""
    reg = load_registry()
    templates = []
    for alias, entry in sorted(reg.get("templates", {}).items()):
        templates.append(
            {
                "alias": alias,
                "tokens_hash": entry.get("tokens_hash"),
                "default_theme": entry.get("default_theme"),
                "unique_layout_count": entry.get("unique_layout_count"),
                "anchor_a_svg": entry.get("anchor_a_svg"),
                "anchor_b_svg": entry.get("anchor_b_svg"),
            }
        )
    return {
        "ok": True,
        "presets": list_presets(),
        "themes": list_themes(),
        "templates": templates,
    }


def freeze_contract(
    template_alias: str,
    theme_id: str | None = None,
    preset_id: str = "consulting-async",
    override_path: str | Path | None = None,
    output_path: str | Path | None = None,
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Compose preset (+ validated non-L1 override) + template + theme into frozen design_contract.json."""
    ws_root = Path(workspace_root).resolve() if workspace_root else Path.cwd().resolve()
    allowed = [project_root(), ws_root]

    tdir = resolve_template_dir(template_alias)
    tokens_path = tdir / "tokens.json"
    if not tokens_path.exists():
        raise EngineError("TEMPLATE_CORRUPT", f"Missing tokens.json in {tdir}")
    tokens = json.loads(tokens_path.read_text(encoding="utf-8"))

    preset = load_preset(preset_id, override_path=override_path, allowed_roots=allowed)

    active_theme_id = theme_id or tokens.get("default_theme", "corp-navy")
    theme_res = load_and_validate_theme(active_theme_id, allowed_roots=allowed)
    theme = theme_res["theme"]
    theme_sha = theme_res["theme_sha256"]
    tokens_hash = tokens["tokens_hash"]
    effective_theme_hash = canonical_sha256({"tokens_hash": tokens_hash, "theme_sha256": theme_sha})

    contract_body = {
        "schema_version": "1.0",
        "template_alias": template_alias,
        "tokens_hash": tokens_hash,
        "theme_id": theme["theme_id"],
        "theme_sha256": theme_sha,
        "effective_theme_hash": effective_theme_hash,
        "preset_id": preset["profile_id"],
        "base_preset_hash": preset["base_preset_hash"],
        "effective_preset_hash": preset["effective_preset_hash"],
        "applied_overrides": preset["applied_overrides"],
        "l1_locks": preset["l1_locks"],
        "profile": preset["profile"],
        "patterns": preset["patterns"],
        "charts": preset["charts"],
        "canvas": tokens["canvas"],
        "grid": tokens["grid"],
        "zones_6": tokens["zones_6"],
        "typography": tokens["typography"],
        "color_slots": theme["color_slots"],
        "budget_ratio": theme["budget_ratio"],
        "dual_encoding": theme["dual_encoding"],
        "anchors": {
            "anchor_a_svg": f"templates/{template_alias}/anchors/anchor_a.svg",
            "anchor_b_svg": f"templates/{template_alias}/anchors/anchor_b.svg",
            "policy_yaml": f"templates/{template_alias}/anchors/policy.yaml",
        },
    }
    contract_sha256 = canonical_sha256(contract_body)
    contract = {**contract_body, "contract_sha256": contract_sha256}

    if output_path is not None:
        out_file = resolve_contained_path(output_path, allowed)
    else:
        out_file = resolve_contained_path(
            ws_root / f"design_contract.{theme['theme_id']}.json",
            allowed,
        )

    atomic_write_json(out_file, contract)
    return {
        "ok": True,
        "output_path": str(out_file),
        "contract_sha256": contract_sha256,
        "tokens_hash": tokens_hash,
        "effective_theme_hash": effective_theme_hash,
        "base_preset_hash": preset["base_preset_hash"],
        "effective_preset_hash": preset["effective_preset_hash"],
    }
