"""Contract freeze & asset listing (SSOT composition)."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

from .distill_schemas import validate_document
from .distill_semantics import validate_semantic_spec
from .errors import EngineError
from .preset_loader import list_presets, load_preset, load_review_rules
from .security import (
    atomic_write_json,
    canonical_sha256,
    file_sha256,
    project_root,
    resolve_writable_workspace_path,
)
from .template_assets import build_manifest, is_v6_template, verify_bundle
from .template_registry import (
    get_template_readiness,
    load_registry,
    resolve_template_location,
)
from .theme_derivation import assert_derived_theme_confirmed
from .theme_validator import list_themes, load_and_validate_theme


def _verify_v6_template_assets(alias: str, entry: dict[str, Any], tdir: Path) -> dict[str, Any]:
    clean_tpl = tdir / "clean_template.pptx"
    if not clean_tpl.is_file():
        raise EngineError("TEMPLATE_ASSET_DRIFT", f"Missing clean_template.pptx in {tdir}")
    expected_clean_sha = entry.get("clean_template_sha256")
    if expected_clean_sha and file_sha256(clean_tpl) != expected_clean_sha:
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            f"clean_template.pptx hash mismatch for V6 template '{alias}'.",
            {"alias": alias, "expected": expected_clean_sha, "actual": file_sha256(clean_tpl)},
        )

    s3_path = tdir / "s3_semantic_spec.json"
    tm_path = tdir / "track_manifest.json"
    if not s3_path.is_file() or not tm_path.is_file():
        raise EngineError(
            "TEMPLATE_ASSET_DRIFT",
            f"Missing V6 semantic/track manifests in {tdir}",
            {"alias": alias},
        )
    s3_spec = validate_semantic_spec(json.loads(s3_path.read_text(encoding="utf-8")))
    validate_document("track_manifest", json.loads(tm_path.read_text(encoding="utf-8")), error_code="TEMPLATE_CORRUPT")

    report_path = tdir / "distill_report.json"
    report = json.loads(report_path.read_text(encoding="utf-8")) if report_path.is_file() else {}
    tokens_hash = str(entry.get("tokens_hash") or report.get("tokens_hash") or s3_spec["s3_sha256"])

    typo_card = (s3_spec.get("design_language_card") or {}).get("typography_hierarchy") or {}
    safe_stack = typo_card.get("safe_font_stack")
    if isinstance(safe_stack, dict):
        typo_out = {
            "svg_font_family": str(safe_stack.get("svg_font_family") or "Arial, sans-serif"),
            "latin": str(safe_stack.get("latin") or "Arial"),
            "ea_win": str(safe_stack.get("ea_win") or "Microsoft YaHei"),
            "ea_mac": str(safe_stack.get("ea_mac") or "PingFang SC"),
        }
    elif isinstance(safe_stack, list) and safe_stack:
        typo_out = {
            "svg_font_family": ", ".join(str(f) for f in safe_stack),
            "latin": str(safe_stack[0]),
            "ea_win": "Microsoft YaHei",
            "ea_mac": "PingFang SC",
        }
    else:
        typo_out = {
            "svg_font_family": "Arial, sans-serif",
            "latin": "Arial",
            "ea_win": "Microsoft YaHei",
            "ea_mac": "PingFang SC",
        }

    return {
        "schema_version": "6.0",
        "alias": alias,
        "tokens_hash": tokens_hash,
        "default_theme": entry.get("default_theme") or ("template-native" if (tdir / "theme.json").is_file() else "corp-navy"),
        "canvas": {"width_px": 1280, "height_px": 720},
        "grid": {"columns": 12, "gutter_px": 16, "margin_px": 48},
        "zones_6": {},
        "typography": typo_out,
        "asset_hashes": entry.get("asset_hashes") or {},
    }


def _verify_template_assets(alias: str, entry: dict[str, Any], tdir: Path) -> dict[str, Any]:
    tokens_path = tdir / "tokens.json"
    if not tokens_path.exists():
        if is_v6_template(tdir):
            return _verify_v6_template_assets(alias, entry, tdir)
        raise EngineError("TEMPLATE_CORRUPT", f"Missing tokens.json in {tdir}")
    tokens = json.loads(tokens_path.read_text(encoding="utf-8"))
    immutable_keys = ("schema_version", "alias", "canvas", "grid", "zones_6", "typography", "color_slot_schema", "anchors_policy_version")
    immutable = {k: tokens[k] for k in immutable_keys if k in tokens}
    recomputed = canonical_sha256(immutable)
    if recomputed != tokens.get("tokens_hash") or tokens.get("tokens_hash") != entry.get("tokens_hash"):
        raise EngineError("TEMPLATE_CORRUPT", f"tokens_hash mismatch for template '{alias}'.")
    expected_hashes = entry.get("asset_hashes") or {}
    file_map = {
        "clean_template_sha256": tdir / "clean_template.pptx",
        "layout_catalog_sha256": tdir / "layout_catalog.yaml",
        "anchor_a_sha256": tdir / "anchors" / "anchor_a.svg",
        "anchor_b_sha256": tdir / "anchors" / "anchor_b.svg",
    }
    for key, fpath in file_map.items():
        if not fpath.is_file():
            raise EngineError("TEMPLATE_CORRUPT", f"Missing template asset '{fpath.name}' for '{alias}'.")
        if key in expected_hashes:
            actual = hashlib.sha256(fpath.read_bytes()).hexdigest()
            if actual != expected_hashes[key]:
                raise EngineError("TEMPLATE_CORRUPT", f"Asset hash mismatch for '{alias}/{fpath.name}'.")

    v2_file_map = {
        "design_spec_sha256": tdir / "design_spec.md",
        "spec_lock_sha256": tdir / "spec_lock.md",
        "native_theme_sha256": tdir / "native_theme.json",
    }
    for key, fpath in v2_file_map.items():
        if key in expected_hashes:
            if not fpath.is_file():
                raise EngineError("TEMPLATE_CORRUPT", f"Missing template asset '{fpath.name}' for '{alias}'.")
            actual = hashlib.sha256(fpath.read_bytes()).hexdigest()
            if actual != expected_hashes[key]:
                raise EngineError("TEMPLATE_CORRUPT", f"Asset hash mismatch for '{alias}/{fpath.name}'.")
    return tokens


def list_assets() -> dict[str, Any]:
    """Return unified JSON asset catalog for V1 chat and V2 UI."""
    reg = load_registry()
    templates = []
    for alias, entry in sorted(reg.get("templates", {}).items()):
        valid = True
        tdir: Path | None = None
        root_kind: str | None = None
        try:
            tdir, root_kind = resolve_template_location(alias)
            _verify_template_assets(alias, entry, tdir)
        except EngineError:
            valid = False
        readiness = get_template_readiness(alias, entry, tdir=tdir)
        templates.append(
            {
                "alias": alias,
                "tokens_hash": entry.get("tokens_hash"),
                "default_theme": entry.get("default_theme"),
                "unique_layout_count": entry.get("unique_layout_count"),
                "anchor_a_svg": entry.get("anchor_a_svg"),
                "anchor_b_svg": entry.get("anchor_b_svg"),
                "valid": valid,
                "template_root_kind": root_kind,
                "production_state": readiness["production_state"],
                "selectable": bool(valid and readiness["selectable"]),
            }
        )
    return {
        "ok": True,
        "engine_root": str(project_root()),
        "presets": list_presets(),
        "themes": list_themes(),
        "templates": templates,
    }


def compose_contract(
    template_alias: str,
    theme_id: str | None = None,
    preset_id: str = "consulting-async",
    override_path: str | Path | None = None,
    workspace_root: str | Path | None = None,
) -> tuple[dict[str, Any], dict[str, Any], Path, str]:
    """Validate and compose preset + template + theme into a contract dict without writing to disk."""
    ws_root = Path(workspace_root).resolve() if workspace_root else Path.cwd().resolve()
    allowed = [project_root(), ws_root]

    tdir, root_kind = resolve_template_location(template_alias)
    reg_entry = load_registry().get("templates", {}).get(template_alias, {})
    tokens = _verify_template_assets(template_alias, reg_entry, tdir)

    readiness = get_template_readiness(template_alias, reg_entry, tdir=tdir)
    if not readiness["selectable"] or readiness["production_state"] in ("review_pending", "rejected"):
        raise EngineError(
            "TEMPLATE_NOT_CONFIRMED",
            f"Template '{template_alias}' is '{readiness['production_state']}' and must be confirmed via confirm-template before use.",
            {"alias": template_alias, "production_state": readiness["production_state"]},
        )

    preset = load_preset(preset_id, override_path=override_path, allowed_roots=allowed)
    rules_bundle = load_review_rules()

    v6_mode = is_v6_template(tdir)
    active_theme_id = theme_id or tokens.get("default_theme") or reg_entry.get("default_theme") or "corp-navy"
    derived_theme_dir = tdir / "themes" / active_theme_id
    derived_theme_json = tdir / "themes" / f"{active_theme_id}.json"
    if active_theme_id == "template-native":
        native_path = tdir / "native_theme.json"
        if not native_path.is_file() and v6_mode and (tdir / "theme.json").is_file():
            native_path = tdir / "theme.json"
        theme_res = load_and_validate_theme(native_path, allowed_roots=[*allowed, tdir])
    elif (derived_theme_dir / "derivation.json").is_file() or derived_theme_json.is_file():
        assert_derived_theme_confirmed(template_alias, active_theme_id, templates_dir=tdir.parent)
        theme_res = load_and_validate_theme(derived_theme_json, allowed_roots=[*allowed, tdir])
    else:
        theme_res = load_and_validate_theme(active_theme_id, allowed_roots=allowed)
    theme = theme_res["theme"]
    theme_sha = theme_res["theme_sha256"]
    tokens_hash = tokens["tokens_hash"]
    effective_theme_hash = canonical_sha256({"tokens_hash": tokens_hash, "theme_sha256": theme_sha})

    asset_hashes = reg_entry.get("asset_hashes") or tokens.get("asset_hashes") or {}
    design_spec_sha256 = asset_hashes.get("design_spec_sha256")
    spec_lock_sha256 = asset_hashes.get("spec_lock_sha256")
    rule_pack = preset.get("rule_pack") or {}

    visual_references: dict[str, Any] = {
        "anchor_a_svg": f"templates/{template_alias}/anchors/anchor_a.svg",
        "anchor_b_svg": f"templates/{template_alias}/anchors/anchor_b.svg",
    }
    health_png = tdir / "template_health.png"
    if health_png.is_file():
        visual_references["health_image"] = f"templates/{template_alias}/template_health.png"
    report_json = tdir / "distill_report.json"
    if report_json.is_file():
        try:
            rep_data = json.loads(report_json.read_text(encoding="utf-8"))
            rep_pages = rep_data.get("representative_pages") or []
            visual_references["representative_pages"] = rep_pages
            visual_references["representative_svgs"] = [
                f"templates/{template_alias}/{p['representative_svg']}"
                for p in rep_pages
                if isinstance(p, dict) and p.get("representative_svg")
            ]
        except Exception:
            visual_references["representative_pages"] = []
            visual_references["representative_svgs"] = []

    brand_projection = {
        "priority_order": [
            "tier1_l1_locks",
            "tier2_template_shell_and_theme",
            "tier3_preset_rule_pack",
        ],
        "l1_enforced": True,
        "template_shell": {
            "template_alias": template_alias,
            "template_root_kind": root_kind,
            "clean_template": f"templates/{template_alias}/clean_template.pptx",
            "layout_catalog": f"templates/{template_alias}/layout_catalog.yaml",
            "design_spec_sha256": design_spec_sha256,
            "spec_lock_sha256": spec_lock_sha256,
            "color_source": "template-native" if active_theme_id == "template-native" else "explicit_theme",
            "theme_override_applied": active_theme_id != "template-native",
            "visual_references": visual_references,
        },
        "brand": {
            "primary_color": theme["color_slots"]["accent"],
            "bg_color": theme["color_slots"]["bg"],
            "surface_color": theme["color_slots"]["surface"],
            "text_primary": theme["color_slots"]["text_primary"],
            "text_muted": theme["color_slots"]["text_muted"],
            "ibcs_pos": theme["color_slots"]["ibcs_pos"],
            "ibcs_neg": theme["color_slots"]["ibcs_neg"],
            "ibcs_neutral": theme["color_slots"]["ibcs_neutral"],
            "series": theme["color_slots"]["series"],
            "font_family": tokens["typography"]["svg_font_family"],
            "latin_font": tokens["typography"]["latin"],
            "ea_win_font": tokens["typography"]["ea_win"],
            "ea_mac_font": tokens["typography"]["ea_mac"],
            "brand_compliance": theme["brand_compliance"],
        },
        "rule_pack": rule_pack,
    }

    # AC-54/AC-55 projection: template-declared layout thresholds and preset L2
    # title/layout rule overrides must be reachable from the frozen contract.
    layout_checks: dict[str, Any] = {}
    dspec_path = tdir / "design_spec.json"
    if dspec_path.is_file():
        try:
            dspec_doc = json.loads(dspec_path.read_text(encoding="utf-8"))
            if isinstance(dspec_doc.get("layout_checks"), dict):
                layout_checks.update(dspec_doc["layout_checks"])
        except Exception:
            pass
    title_style_rules: dict[str, Any] = {}
    profile_doc = preset.get("profile") or {}
    if isinstance(profile_doc.get("layout_checks"), dict):
        layout_checks.update(profile_doc["layout_checks"])
    if isinstance(profile_doc.get("title_style_rules"), dict):
        title_style_rules.update(profile_doc["title_style_rules"])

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
        "rule_pack": rule_pack,
        "layout_checks": layout_checks,
        "title_style_rules": title_style_rules,
        "patterns": preset["patterns"],
        "charts": preset["charts"],
        "review_rules": rules_bundle["review_rules"],
        "review_rules_hash": rules_bundle["review_rules_hash"],
        "canvas": tokens["canvas"],
        "grid": tokens["grid"],
        "zones_6": tokens["zones_6"],
        "typography": tokens["typography"],
        "color_slots": theme["color_slots"],
        "budget_ratio": theme["budget_ratio"],
        "dual_encoding": theme["dual_encoding"],
        "brand_compliance": theme["brand_compliance"],
        "brand_projection": brand_projection,
        "design_spec_sha256": design_spec_sha256,
        "spec_lock_sha256": spec_lock_sha256,
        "anchors": {
            "anchor_a_svg": f"templates/{template_alias}/anchors/anchor_a.svg",
            "anchor_b_svg": f"templates/{template_alias}/anchors/anchor_b.svg",
            "policy_yaml": f"templates/{template_alias}/anchors/policy.yaml",
        },
    }
    v6_summary_extra: dict[str, Any] = {}
    if v6_mode:
        s3_spec = validate_semantic_spec(json.loads((tdir / "s3_semantic_spec.json").read_text(encoding="utf-8")))
        tm_sha = file_sha256(tdir / "track_manifest.json")
        asset_manifest = build_manifest(tdir)
        if isinstance(reg_entry.get("template_assets_manifest"), dict):
            verify_bundle(tdir, reg_entry["template_assets_manifest"])
        contract_body["template_version"] = "v6"
        contract_body["s3_sha256"] = s3_spec["s3_sha256"]
        contract_body["track_manifest_sha256"] = tm_sha
        contract_body["template_assets_manifest"] = asset_manifest
        contract_body["layout_usage_guide"] = s3_spec["layout_usage_guide"]
        contract_body["design_language_card"] = s3_spec["design_language_card"]
        v6_summary_extra = {
            "template_version": "v6",
            "s3_sha256": s3_spec["s3_sha256"],
            "template_assets_bundle_sha256": asset_manifest["bundle_sha256"],
        }

    contract_sha256 = canonical_sha256(contract_body)
    contract = {**contract_body, "contract_sha256": contract_sha256}
    summary = {
        "ok": True,
        "contract_sha256": contract_sha256,
        "tokens_hash": tokens_hash,
        "effective_theme_hash": effective_theme_hash,
        "base_preset_hash": preset["base_preset_hash"],
        "effective_preset_hash": preset["effective_preset_hash"],
        "review_rules_hash": rules_bundle["review_rules_hash"],
        **v6_summary_extra,
    }
    return contract, summary, ws_root, theme["theme_id"]


def freeze_contract(
    template_alias: str,
    theme_id: str | None = None,
    preset_id: str = "consulting-async",
    override_path: str | Path | None = None,
    output_path: str | Path | None = None,
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Compose preset (+ validated non-L1 override) + template + theme into frozen design_contract.json."""
    contract, summary, ws_root, resolved_theme_id = compose_contract(
        template_alias=template_alias,
        theme_id=theme_id,
        preset_id=preset_id,
        override_path=override_path,
        workspace_root=workspace_root,
    )

    if output_path is not None:
        out_file = resolve_writable_workspace_path(output_path, ws_root)
    else:
        out_file = resolve_writable_workspace_path(
            ws_root / f"design_contract.{resolved_theme_id}.json",
            ws_root,
        )

    atomic_write_json(out_file, contract)
    return {
        **summary,
        "output_path": str(out_file),
    }
