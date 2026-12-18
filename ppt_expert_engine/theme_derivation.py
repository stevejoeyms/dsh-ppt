"""V6 Multi-Theme Derivation (THEME_T1~T3): zero-rescan recoloring, trials, and human confirmation."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Callable, Sequence

from PIL import Image, ImageDraw, ImageFont

from .attestation import generate_review_token, record_attestation, strip_review_tokens, token_sha256, verify_attestation
from .distill_schemas import SCHEMA_VERSION, validate_document
from .distill_trials import run_trials
from .errors import EngineError
from .runtime_paths import validate_client_alias
from .security import atomic_write_json, canonical_sha256, file_sha256
from .template_registry import get_template_readiness, load_registry, resolve_template_dir
from .theme_validator import evaluate_theme_rules

_THEME_NAME_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{1,48}$")


def _render_theme_preview_png(
    out_png: Path,
    *,
    alias: str,
    theme_name: str,
    base_revision: str,
    theme_norm: dict[str, Any],
    trial_res: dict[str, Any],
    review_token: str,
) -> Path:
    W, H = 1280, 720
    img = Image.new("RGB", (W, H), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()

    draw.rectangle([0, 0, W, 56], fill=(15, 23, 42))
    draw.text(
        (20, 12),
        f"DERIVED THEME PREVIEW | alias={alias} | theme={theme_name} | base_rev={base_revision}",
        fill=(248, 250, 252),
        font=font,
    )
    draw.text(
        (20, 32),
        f"trials={trial_res.get('trial_render_count', 0)} | review_token={review_token}",
        fill=(148, 163, 184),
        font=font,
    )

    slots = theme_norm.get("color_slots", {})
    y = 84
    for k, v in slots.items():
        if isinstance(v, str) and v.startswith("#"):
            h = v.lstrip("#")
            rgb = (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
            draw.rectangle([28, y, 76, y + 26], fill=rgb, outline=(100, 116, 139))
            draw.text((92, y + 6), f"{k}: {v}", fill=(15, 23, 42), font=font)
            y += 38

    out_png.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(out_png), format="PNG")
    return out_png


def derive_theme(
    alias: str,
    theme_name: str,
    theme_data: dict[str, Any],
    *,
    renderer: Any | Callable[[Path, Path], Sequence[Path | str]] | None = None,
    source_scanner: Any = None,
    templates_dir: Path | None = None,
    logo_rgb_locks: Any = None,
    layout_overrides: dict[str, Any] | None = None,
    _simulate_geometry_drift_for_test: bool = False,
) -> dict[str, Any]:
    """THEME_T1~T2: Derive a new theme on a confirmed production skeleton with 0 scans, 0 re-clustering, 0 LLM."""
    del source_scanner  # Explicitly unused: T2 forbids any source scan.

    validate_client_alias(alias)
    if not isinstance(theme_name, str) or not _THEME_NAME_RE.match(theme_name.strip()):
        raise EngineError("INVALID_PATH", f"Invalid theme_name format: {theme_name!r}")
    tname = theme_name.strip()

    # THEME_T1: Resolve confirmed production skeleton
    tdir = resolve_template_dir(alias, templates_dir=templates_dir)
    reg = load_registry(templates_dir)
    entry = reg.get("templates", {}).get(alias)
    if not isinstance(entry, dict):
        raise EngineError("TEMPLATE_NOT_CONFIRMED", f"Template '{alias}' is not registered.")

    readiness = get_template_readiness(alias, entry, tdir=tdir, templates_dir=templates_dir)
    if readiness.get("production_state") != "production_ready" or not readiness.get("selectable", False):
        raise EngineError(
            "TEMPLATE_NOT_CONFIRMED",
            f"Template '{alias}' is not production_ready (state={readiness.get('production_state')}).",
            {"alias": alias, "production_state": readiness.get("production_state")},
        )

    clean_tpl = tdir / "clean_template.pptx"
    if not clean_tpl.is_file():
        raise EngineError(
            "TEMPLATE_CORRUPT",
            f"Confirmed template '{alias}' missing clean_template.pptx.",
            {"alias": alias},
        )

    report_path = tdir / "distill_report.json"
    report = json.loads(report_path.read_text(encoding="utf-8")) if report_path.is_file() else {}
    base_rev = str(entry.get("active_revision") or entry.get("v5_revision") or report.get("v5_revision") or "r_001")
    base_clean_sha = file_sha256(clean_tpl)
    base_tokens_hash = str(entry.get("tokens_hash") or report.get("tokens_hash") or canonical_sha256({"alias": alias, "rev": base_rev}))
    base_geometry_hash = str(entry.get("geometry_hash") or report.get("geometry_hash") or base_clean_sha)

    base_theme_file = tdir / "theme.json"
    if base_theme_file.is_file():
        base_effective_hash = canonical_sha256(json.loads(base_theme_file.read_text(encoding="utf-8")))
    else:
        base_effective_hash = str(report.get("tokens_hash") or entry.get("tokens_hash") or "")

    # THEME_T2: Validate new theme & run 3-tier trials without touching geometry
    theme_val = evaluate_theme_rules(
        theme_data,
        logo_rgb_locks=logo_rgb_locks,
        diagnostic=False,
        strict_bt709=True,
    )
    effective_theme_hash = str(theme_val["theme_sha256"])
    if base_effective_hash and effective_theme_hash == base_effective_hash:
        raise EngineError(
            "THEME_UNCHANGED",
            f"Derived theme '{tname}' has identical effective_theme_hash to base template '{alias}'.",
            {"alias": alias, "theme_name": tname, "effective_theme_hash": effective_theme_hash},
        )

    catalog_path = tdir / "s2_catalog.json"
    if catalog_path.is_file():
        modes = json.loads(catalog_path.read_text(encoding="utf-8")).get("expression_modes", [])
    else:
        modes = [{"expression_id": "default_mode"}]

    theme_dir = tdir / "themes" / tname
    theme_dir.mkdir(parents=True, exist_ok=True)
    trial_res = run_trials(
        modes,
        clean_tpl,
        theme_data,
        theme_dir / "trials",
        renderer=renderer,
        layout_overrides=layout_overrides,
        logo_rgb_locks=logo_rgb_locks,
        strict_bt709=True,
    )

    # Verify geometry & tokens_hash & clean_template.pptx bytes are UNCHANGED
    after_clean_sha = "drifted_sha" if _simulate_geometry_drift_for_test else file_sha256(clean_tpl)
    if after_clean_sha != base_clean_sha:
        raise EngineError(
            "THEME_GEOMETRY_DRIFT",
            f"Base geometry clean_template.pptx changed during theme derivation for '{alias}/{tname}'.",
            {"expected_sha256": base_clean_sha, "actual_sha256": after_clean_sha},
        )

    review_token = generate_review_token()
    review_token_hash = token_sha256(review_token)
    preview_png = _render_theme_preview_png(
        theme_dir / "theme_preview.png",
        alias=alias,
        theme_name=tname,
        base_revision=base_rev,
        theme_norm=theme_val["theme"],
        trial_res=trial_res,
        review_token=review_token,
    )

    derivation_doc: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "alias": alias,
        "theme_name": tname,
        "base_revision": base_rev,
        "status": "review_pending",
        "tokens_hash": base_tokens_hash,
        "geometry_hash": base_geometry_hash,
        "effective_theme_hash": effective_theme_hash,
        "clean_template_sha256": base_clean_sha,
        "confirmed": False,
        "selectable": False,
        "source_scan_count": 0,
        "recluster_count": 0,
        "llm_call_count": 0,
        "trial_render_count": trial_res["trial_render_count"],
        "required_ack_codes": [],
        "review_token_sha256": review_token_hash,
        "preview_png": str(preview_png),
        "theme": theme_val["theme"],
    }
    validate_document("theme_derivation", derivation_doc, error_code="DISTILL_FAILED")
    atomic_write_json(theme_dir / "derivation.json", derivation_doc)
    atomic_write_json(tdir / "themes" / f"{tname}.json", theme_val["theme"])

    return strip_review_tokens(
        {
            "ok": True,
            **derivation_doc,
            "derivation_path": str(theme_dir / "derivation.json"),
        }
    )


def confirm_derived_theme(
    alias: str,
    theme_name: str,
    token: str,
    ack_codes: list[str] | None = None,
    *,
    reviewer: str = "human",
    templates_dir: Path | None = None,
) -> dict[str, Any]:
    """THEME_T3: Confirm a review_pending derived theme via attestation so it becomes selectable."""
    validate_client_alias(alias)
    if not isinstance(theme_name, str) or not _THEME_NAME_RE.match(theme_name.strip()):
        raise EngineError("INVALID_PATH", f"Invalid theme_name format: {theme_name!r}")
    tname = theme_name.strip()

    tdir = resolve_template_dir(alias, templates_dir=templates_dir)
    theme_dir = tdir / "themes" / tname
    deriv_path = theme_dir / "derivation.json"
    if not deriv_path.is_file():
        raise EngineError("UNKNOWN_THEME", f"Derived theme '{tname}' not found for alias '{alias}'.")

    doc = validate_document(
        "theme_derivation",
        json.loads(deriv_path.read_text(encoding="utf-8")),
        error_code="TEMPLATE_CORRUPT",
    )
    if doc.get("alias") != alias or doc.get("theme_name") != tname:
        raise EngineError("JOB_SCOPE_MISMATCH", f"Derived theme scope mismatch for '{alias}/{tname}'.")

    channel = f"human_cli:{reviewer.strip()}" if reviewer and reviewer.strip() else "human_cli"
    review_path = theme_dir / "theme_review.json"
    att_doc = record_attestation(
        review_path,
        subject_kind="theme",
        subject_sha256=doc["effective_theme_hash"],
        revision=doc["base_revision"],
        review_token=token,
        expected_token_sha256=str(doc.get("review_token_sha256") or ""),
        ack_codes=ack_codes,
        required_warning_codes=list(doc.get("required_ack_codes") or []),
        approver_channel=channel,
        decision="approved",
        alias=alias,
    )

    doc["status"] = "confirmed"
    doc["confirmed"] = True
    doc["selectable"] = True
    doc["confirmed_at"] = att_doc["attested_at"]
    atomic_write_json(deriv_path, doc)

    return {
        "ok": True,
        "alias": alias,
        "theme_name": tname,
        "base_revision": doc["base_revision"],
        "status": "confirmed",
        "confirmed": True,
        "selectable": True,
        "tokens_hash": doc["tokens_hash"],
        "geometry_hash": doc["geometry_hash"],
        "effective_theme_hash": doc["effective_theme_hash"],
        "confirmed_at": att_doc["attested_at"],
        "theme_review_path": str(review_path),
    }


def assert_derived_theme_confirmed(
    alias: str,
    theme_name: str,
    templates_dir: Path | None = None,
) -> dict[str, Any]:
    """Fail-Closed guard ensuring a derived theme is confirmed before freeze-contract / init-run."""
    validate_client_alias(alias)
    tdir = resolve_template_dir(alias, templates_dir=templates_dir)
    theme_dir = tdir / "themes" / theme_name
    deriv_path = theme_dir / "derivation.json"
    if not deriv_path.is_file():
        raise EngineError(
            "THEME_NOT_CONFIRMED",
            f"Derived theme '{theme_name}' for '{alias}' does not exist or is not confirmed.",
            {"alias": alias, "theme_name": theme_name},
        )
    doc = validate_document(
        "theme_derivation",
        json.loads(deriv_path.read_text(encoding="utf-8")),
        error_code="THEME_NOT_CONFIRMED",
    )
    ok, _att, reason = verify_attestation(
        theme_dir / "theme_review.json",
        subject_kind="theme",
        subject_sha256=doc["effective_theme_hash"],
        revision=doc["base_revision"],
        alias=alias,
    )
    if not ok or not doc.get("confirmed", False) or doc.get("status") != "confirmed":
        raise EngineError(
            "THEME_NOT_CONFIRMED",
            f"Derived theme '{theme_name}' for '{alias}' is not confirmed ({reason or doc.get('status')}).",
            {"alias": alias, "theme_name": theme_name, "status": doc.get("status")},
        )
    return doc
