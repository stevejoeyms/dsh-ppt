"""V6 M1 end-to-end distillation pipeline orchestrator and client-scoped job status."""

from __future__ import annotations

import shutil
import uuid
from pathlib import Path
from typing import Any, Callable, Iterable, Sequence

from .attestation import generate_review_token, strip_review_tokens, token_sha256
from .distill_assist import AssistConfig, AssistTracker, parse_assist_nodes
from .distill_catalog import build_catalog
from .distill_index import index_pages, preflight_source, triage
from .distill_preview import (
    build_mode_review_manifest,
    build_preview_deck,
    evaluate_m1_gate,
    evaluate_v6_gate,
)
from .distill_render import render_selected
from .distill_sanitize import sanitize_package
from .distill_schemas import SCHEMA_VERSION, validate_document
from .distill_semantics import extract_semantics, verify_s3_lock
from .distill_shell import build_shell
from .distill_store import (
    DEFAULT_STAGE_ORDER,
    RERUN_DEPENDENCIES,
    V6_PRODUCTION_STAGE_ORDER,
    commit_stage,
    create_or_load_job,
    invalidate_stages_for_rerun,
    load_job_status,
    resume_job,
    verify_checkpoint,
)
from .distill_tracks import materialize_variants
from .distill_trials import run_trials
from .errors import EngineError
from .runtime_paths import resolve_client_job_dir, validate_client_alias
from .security import atomic_write_json, canonical_sha256, file_sha256, project_root, resolve_contained_path, validate_pptx_archive
from .template_health import render_v6_template_health
from .template_registry import allocate_candidate_revision
from .theme_validator import load_and_validate_theme


def run_v6_m1_pipeline(
    src_path: Path | str,
    alias: str,
    *,
    entry: str = "case-deck",
    analysis_only: bool = True,
    resume_job_id: str | None = None,
    renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    check_vendor: bool = True,
    allowed_roots: Iterable[Path] | None = None,
    assist_nodes: str | Sequence[str] | None = None,
    assist_config: AssistConfig | None = None,
) -> dict[str, Any]:
    """Execute V6 M1 pipeline: S0 -> page_index -> S1 -> S2 -> S3_PREP -> PREVIEW."""
    validate_client_alias(alias)
    eff_assist = assist_config or AssistConfig(enabled_nodes=parse_assist_nodes(assist_nodes))
    assist_tracker = AssistTracker()
    if entry not in ("standard", "case-deck"):
        raise EngineError("INVALID_ARGUMENTS", f"Unsupported distill entry: {entry!r}")

    if entry == "case-deck" and not analysis_only:
        raise EngineError(
            "ANALYSIS_ONLY_REQUIRED",
            "V6 M1 case-deck distillation requires --analysis-only; production registration is disabled in M1.",
            {"entry": entry, "analysis_only": analysis_only},
        )

    mode = "analysis_only" if analysis_only else "production"
    roots = list(allowed_roots) if allowed_roots is not None else [Path.cwd(), project_root()]
    resolved_src = resolve_contained_path(src_path, roots)

    if resume_job_id is not None:
        validate_pptx_archive(resolved_src, error_code="DISTILL_FAILED")
        source_sha256 = file_sha256(resolved_src)
        resumed = resume_job(
            alias,
            resume_job_id,
            entry=entry,
            mode=mode,
            source_sha256=source_sha256,
            stage_order=DEFAULT_STAGE_ORDER,
        )
        job_id = resume_job_id
        job_dir: Path = resumed["job_dir"]
        completed_stages = set(resumed["completed_stages"])
        checkpoints: dict[str, dict[str, Any]] = dict(resumed["checkpoints"])
        if "s0_preflight" in completed_stages:
            s0 = checkpoints["s0_preflight"]
        else:
            s0 = preflight_source(
                resolved_src,
                alias,
                entry=entry,
                check_vendor=check_vendor,
                allowed_roots=roots,
            )
            commit_stage(job_dir, "s0_preflight", s0, source_sha256)
    else:
        # S0 preflight (zero side effects if rejected)
        s0 = preflight_source(
            resolved_src,
            alias,
            entry=entry,
            check_vendor=check_vendor,
            allowed_roots=roots,
        )
        source_sha256 = s0["source_sha256"]
        job_id = f"job_{uuid.uuid4().hex[:12]}"
        created = create_or_load_job(
            alias,
            job_id,
            entry=entry,
            mode=mode,
            source_sha256=source_sha256,
        )
        job_dir = created["job_dir"]
        completed_stages = set()
        checkpoints = {}
        commit_stage(job_dir, "s0_preflight", s0, source_sha256)

    if "page_index" in completed_stages:
        page_idx = checkpoints["page_index"]
    else:
        page_idx = index_pages(resolved_src, job_salt=f"{alias}:{job_id}", source_sha256=source_sha256)
        commit_stage(job_dir, "page_index", page_idx, source_sha256)

    if "s1_triage" in completed_stages:
        s1_triage = checkpoints["s1_triage"]
    else:
        s1_triage = triage(s0, page_idx)
        commit_stage(job_dir, "s1_triage", s1_triage, source_sha256)

    if "s2_catalog" in completed_stages:
        s2_catalog = checkpoints["s2_catalog"]
        assist_tracker.restore_from_checkpoint(s2_catalog)
    else:
        s2_catalog = build_catalog(
            page_idx,
            s1_triage,
            alias=alias,
            job_dir=job_dir,
            assist_config=eff_assist,
            assist_tracker=assist_tracker,
        )
        commit_stage(job_dir, "s2_catalog", s2_catalog, source_sha256)

    if "s3_prep" in completed_stages:
        s3_res = checkpoints["s3_prep"]
    else:
        renders_dir = job_dir / "private" / "source_renders"
        selected_variants = s2_catalog.get("selected_variants", [])
        s3_res = render_selected(resolved_src, selected_variants, renders_dir, renderer=renderer)
        png_artifacts = {f"png_{pid}": Path(p) for pid, p in s3_res["rendered_png_map"].items()}
        commit_stage(job_dir, "s3_prep", s3_res, source_sha256, artifacts=png_artifacts)

    analysis_dir = job_dir / "private" / "analysis"
    preview_pptx = analysis_dir / "preview_by_mode.pptx"
    health_png = analysis_dir / "template_health.png"
    report_json = analysis_dir / "distill_report.json"

    if "preview" in completed_stages:
        report = checkpoints["preview"]
        gate = report.get("gate") or evaluate_m1_gate(s2_catalog)
    else:
        gate = evaluate_m1_gate(s2_catalog)
        build_preview_deck(
            s2_catalog,
            s3_res["rendered_png_map"],
            preview_pptx,
            analysis_only=True,
        )
        build_mode_review_manifest(
            s2_catalog,
            s3_res["rendered_png_map"],
            analysis_dir / "mode_review_manifest.json",
            base_dir=analysis_dir,
        )

        mode_counts_by_pattern: dict[str, int] = {}
        for m in s2_catalog.get("expression_modes", []):
            pat = str(m.get("mapped_pattern", "unknown"))
            mode_counts_by_pattern[pat] = mode_counts_by_pattern.get(pat, 0) + 1

        review_token = generate_review_token()
        review_token_hash = token_sha256(review_token)

        report = {
            "schema_version": SCHEMA_VERSION,
            "alias": alias,
            "job_id": job_id,
            "entry": entry,
            "mode": mode,
            "analysis_only": True,
            "selectable": False,
            "production_state": "analysis_only",
            "triage_path": s1_triage["path"],
            "triage_metrics": s1_triage["metrics"],
            "source_sha256": source_sha256,
            "source_slide_count": s2_catalog["source_slide_count"],
            "hidden_count": s2_catalog["hidden_count"],
            "excluded_visible_count": s2_catalog["excluded_visible_count"],
            "assigned_visible_count": s2_catalog["assigned_visible_count"],
            "expression_mode_count": s2_catalog["expression_mode_count"],
            "selected_variant_count": s2_catalog["selected_variant_count"],
            "coverage_ratio": s2_catalog["coverage_ratio"],
            "gate": gate,
            "mode_counts_by_pattern": mode_counts_by_pattern,
            "warnings": s2_catalog["warnings"],
            "full_source_import_count": s3_res["full_source_import_count"],
            "full_source_render_count": s3_res["full_source_render_count"],
            "batch_count": s3_res["batch_count"],
            "review_token_sha256": review_token_hash,
            "assist_status": assist_tracker.assist_status,
            "llm_call_count": assist_tracker.llm_call_count,
            "preview_pptx": "preview_by_mode.pptx",
            "preview_purpose": "human_preview_only",
            "mode_review_manifest": "mode_review_manifest.json",
            "health_image": "template_health.png",
        }
        validate_document("distill_report", report, error_code="DISTILL_FAILED")
        render_v6_template_health(
            s3_res["rendered_png_map"],
            report,
            health_png,
            review_token=review_token,
        )
        atomic_write_json(report_json, report)
        commit_stage(
            job_dir,
            "preview",
            report,
            source_sha256,
            schema_kind="distill_report",
            artifacts={
                "preview_pptx": preview_pptx,
                "health_png": health_png,
                "distill_report": report_json,
            },
            job_status="completed",
        )

    return {
        "ok": True,
        "job_id": job_id,
        "alias": alias,
        "entry": entry,
        "mode": mode,
        "analysis_only": True,
        "selectable": False,
        "production_state": "analysis_only",
        "triage_path": s1_triage["path"],
        "source_slide_count": s2_catalog["source_slide_count"],
        "expression_mode_count": s2_catalog["expression_mode_count"],
        "selected_variant_count": s2_catalog["selected_variant_count"],
        "coverage_ratio": s2_catalog["coverage_ratio"],
        "gate": gate,
        "full_source_import_count": s3_res["full_source_import_count"],
        "full_source_render_count": s3_res["full_source_render_count"],
        "batch_count": s3_res["batch_count"],
        "assist_status": report.get("assist_status", assist_tracker.assist_status),
        "llm_call_count": report.get("llm_call_count", assist_tracker.llm_call_count),
        "completed_stages": list(DEFAULT_STAGE_ORDER),
        "skipped_stages": sorted(completed_stages),
        "job_dir": str(job_dir),
        "preview_pptx": str(preview_pptx),
        "health_image": str(health_png),
        "distill_report": str(report_json),
    }


def get_job_status(alias: str, job_id: str) -> dict[str, Any]:
    """Read-only status lookup strictly scoped to clients/<alias>/jobs/<job_id>/."""
    return load_job_status(alias, job_id)


def _resolve_v6_theme(theme_data: dict[str, Any] | str | Path | None) -> dict[str, Any]:
    if isinstance(theme_data, dict):
        return theme_data
    if isinstance(theme_data, (str, Path)):
        return load_and_validate_theme(theme_data)["theme"]
    return load_and_validate_theme("corp-navy")["theme"]


def _execute_v6_production_stages(
    *,
    alias: str,
    job_id: str,
    job_dir: Path,
    entry: str,
    mode: str,
    resolved_src: Path | None,
    source_sha256: str,
    completed_stages: set[str],
    checkpoints: dict[str, dict[str, Any]],
    theme_data: dict[str, Any] | str | Path | None = None,
    renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    trial_renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    layout_overrides: dict[str, Any] | None = None,
    logo_rgb_locks: Any = None,
    forbidden_tokens: Sequence[str] | None = None,
    check_vendor: bool = True,
    roots: list[Path] | None = None,
    executed_stages: list[str] | None = None,
    assist_config: AssistConfig | None = None,
    assist_tracker: AssistTracker | None = None,
) -> dict[str, Any]:
    """Execute or resume S0..S6 for V6 production pipeline."""
    exec_log = executed_stages if executed_stages is not None else []
    eff_assist = assist_config or AssistConfig()
    tracker = assist_tracker if assist_tracker is not None else AssistTracker()

    if "s0_preflight" in completed_stages:
        s0 = checkpoints["s0_preflight"]
    else:
        assert resolved_src is not None
        s0 = preflight_source(
            resolved_src,
            alias,
            entry=entry,
            check_vendor=check_vendor,
            allowed_roots=roots,
        )
        commit_stage(job_dir, "s0_preflight", s0, source_sha256)
        exec_log.append("s0_preflight")

    if "page_index" in completed_stages:
        page_idx = checkpoints["page_index"]
    else:
        assert resolved_src is not None
        page_idx = index_pages(resolved_src, job_salt=f"{alias}:{job_id}", source_sha256=source_sha256)
        commit_stage(job_dir, "page_index", page_idx, source_sha256)
        exec_log.append("page_index")

    if "s1_triage" in completed_stages:
        s1_triage = checkpoints["s1_triage"]
    else:
        s1_triage = triage(s0, page_idx)
        commit_stage(job_dir, "s1_triage", s1_triage, source_sha256)
        exec_log.append("s1_triage")

    if "s2_catalog" in completed_stages:
        s2_catalog = checkpoints["s2_catalog"]
        tracker.restore_from_checkpoint(s2_catalog)
    else:
        s2_catalog = build_catalog(
            page_idx,
            s1_triage,
            alias=alias,
            job_dir=job_dir,
            assist_config=eff_assist,
            assist_tracker=tracker,
            forbidden_tokens=forbidden_tokens,
        )
        commit_stage(job_dir, "s2_catalog", s2_catalog, source_sha256)
        exec_log.append("s2_catalog")

    if "s3_prep" in completed_stages:
        s3_res = checkpoints["s3_prep"]
    else:
        assert resolved_src is not None
        renders_dir = job_dir / "private" / "source_renders"
        selected_variants = s2_catalog.get("selected_variants", [])
        s3_res = render_selected(resolved_src, selected_variants, renders_dir, renderer=renderer)
        png_artifacts = {f"png_{pid}": Path(p) for pid, p in s3_res["rendered_png_map"].items()}
        commit_stage(job_dir, "s3_prep", s3_res, source_sha256, artifacts=png_artifacts)
        exec_log.append("s3_prep")

    # S3 Semantics
    if "s3_semantics" in completed_stages:
        s3_spec = checkpoints["s3_semantics"]
        tracker.restore_from_checkpoint(s3_spec)
    else:
        s3_spec = extract_semantics(
            s2_catalog,
            page_idx,
            s3_res["rendered_png_map"],
            s1_triage,
            source_pptx=resolved_src,
            alias=alias,
            job_dir=job_dir,
            assist_config=eff_assist,
            assist_tracker=tracker,
            forbidden_tokens=forbidden_tokens,
        )
        commit_stage(job_dir, "s3_semantics", s3_spec, source_sha256, schema_kind="s3_semantic_spec")
        exec_log.append("s3_semantics")

    # S4 Cleaning + Shell + Tracks
    s4_dir = job_dir / "private" / "s4_cleaning"
    if "s4_cleaning" in completed_stages:
        s4_cleaning = checkpoints["s4_cleaning"]
        track_manifest_path = Path(s4_cleaning["track_manifest_path"])
        track_manifest = validate_document(
            "track_manifest",
            __import__("json").loads(track_manifest_path.read_text(encoding="utf-8")),
        )
    else:
        assert resolved_src is not None
        verify_s3_lock(s3_spec, s3_spec.get("s3_sha256"))
        san_res = sanitize_package(
            resolved_src,
            s2_catalog.get("selected_variants", []),
            s3_spec,
            s4_dir,
            expected_s3_sha256=s3_spec["s3_sha256"],
            forbidden_tokens=forbidden_tokens,
        )
        shell_pptx = s4_dir / "clean_template.pptx"
        shell_res = build_shell(
            s1_triage["path"],
            san_res["sanitized_pptx"],
            page_idx,
            shell_pptx,
            forbidden_tokens=forbidden_tokens,
        )
        track_manifest = materialize_variants(
            s2_catalog,
            s3_spec,
            {**san_res, "clean_template_path": shell_res["clean_template_path"]},
            s4_dir,
        )
        track_manifest_path = s4_dir / "track_manifest.json"
        s4_cleaning = {
            "schema_version": SCHEMA_VERSION,
            "path": s1_triage["path"],
            "clean_template_path": str(shell_pptx),
            "clean_template_slide_count": int(shell_res["slide_count"]),
            "sanitized_variant_count": len(san_res["representative_svgs"]),
            "sweep_passed": bool(san_res["sweep_result"]["passed"]),
            "representative_svgs": san_res["representative_svgs"],
            "sanitized_pptx": san_res["sanitized_pptx"],
            "track_manifest_path": str(track_manifest_path),
            "track_a_count": int(track_manifest["track_a_count"]),
            "track_b_count": int(track_manifest["track_b_count"]),
            "s3_sha256": s3_spec["s3_sha256"],
        }
        commit_stage(
            job_dir,
            "s4_cleaning",
            s4_cleaning,
            source_sha256,
            schema_kind="s4_cleaning",
            artifacts={
                "clean_template_pptx": shell_pptx,
                "sanitized_pptx": Path(san_res["sanitized_pptx"]),
                "track_manifest": track_manifest_path,
            },
        )
        exec_log.append("s4_cleaning")

    # S5 Theme & 3-Tier Trials
    s5_dir = job_dir / "private" / "s5_trials"
    resolved_theme = _resolve_v6_theme(theme_data)
    if "s5_theme_check" in completed_stages:
        s5_theme_check = checkpoints["s5_theme_check"]
        tracker.restore_from_checkpoint(s5_theme_check)
    else:
        s5_theme_check = run_trials(
            s2_catalog.get("expression_modes", []),
            s4_cleaning["clean_template_path"],
            resolved_theme,
            s5_dir,
            renderer=trial_renderer,
            layout_overrides=layout_overrides,
            logo_rgb_locks=logo_rgb_locks,
            strict_bt709=True,
            alias=alias,
            job_dir=job_dir,
            assist_config=eff_assist,
            assist_tracker=tracker,
            forbidden_tokens=forbidden_tokens,
        )
        commit_stage(
            job_dir,
            "s5_theme_check",
            s5_theme_check,
            source_sha256,
            schema_kind="s5_theme_check",
            artifacts={"s5_trials_pptx": Path(s5_theme_check["trial_pptx_path"])},
        )
        exec_log.append("s5_theme_check")

    # S6 Gate, Candidate Revision, Preview & Health
    if "s6_preview" in completed_stages:
        s6_review = checkpoints["s6_preview"]
        rev = s6_review["revision"]
        cand_dir = Path(s6_review["candidate_dir"])
        report = __import__("json").loads((cand_dir / "distill_report.json").read_text(encoding="utf-8"))
        gate = report["gate"]
    else:
        gate = evaluate_v6_gate(s2_catalog, s4_cleaning, s5_theme_check, track_manifest=track_manifest)
        rev, cand_dir = allocate_candidate_revision(alias)

        clean_dst = cand_dir / "clean_template.pptx"
        shutil.copy2(s4_cleaning["clean_template_path"], clean_dst)
        rep_src = s4_dir / "representative_pages"
        if rep_src.is_dir():
            rep_dst = cand_dir / "representative_pages"
            if rep_dst.exists():
                shutil.rmtree(rep_dst)
            shutil.copytree(rep_src, rep_dst)

        atomic_write_json(cand_dir / "s2_catalog.json", s2_catalog)
        atomic_write_json(cand_dir / "s3_semantic_spec.json", s3_spec)
        atomic_write_json(cand_dir / "s4_cleaning.json", s4_cleaning)
        atomic_write_json(cand_dir / "s5_theme_check.json", s5_theme_check)
        atomic_write_json(cand_dir / "track_manifest.json", track_manifest)
        atomic_write_json(cand_dir / "theme.json", s5_theme_check["theme_validation"]["theme"])

        preview_pptx = cand_dir / "preview_by_mode.pptx"
        health_png = cand_dir / "template_health.png"
        report_json = cand_dir / "distill_report.json"

        build_preview_deck(
            s2_catalog,
            s3_res["rendered_png_map"],
            preview_pptx,
            analysis_only=False,
        )
        build_mode_review_manifest(
            s2_catalog,
            s3_res["rendered_png_map"],
            cand_dir / "mode_review_manifest.json",
            base_dir=cand_dir,
            track_manifest=track_manifest,
        )

        review_token = generate_review_token()
        review_token_hash = token_sha256(review_token)
        clean_sha = file_sha256(clean_dst)
        tokens_hash = str(s5_theme_check["theme_validation"]["theme_sha256"])
        geometry_hash = canonical_sha256(
            {
                "clean_template_sha256": clean_sha,
                "selected_variants": s2_catalog.get("selected_variants", []),
            }
        )

        mode_counts_by_pattern: dict[str, int] = {}
        for m in s2_catalog.get("expression_modes", []):
            pat = str(m.get("mapped_pattern", "unknown"))
            mode_counts_by_pattern[pat] = mode_counts_by_pattern.get(pat, 0) + 1

        report = {
            "schema_version": SCHEMA_VERSION,
            "alias": alias,
            "job_id": job_id,
            "entry": entry,
            "mode": mode,
            "v5_revision": rev,
            "active_revision": rev,
            "analysis_only": False,
            "selectable": False,
            "production_state": "review_pending",
            "triage_path": s1_triage["path"],
            "triage_metrics": s1_triage["metrics"],
            "source_sha256": source_sha256,
            "clean_template_sha256": clean_sha,
            "tokens_hash": tokens_hash,
            "geometry_hash": geometry_hash,
            "source_slide_count": s2_catalog["source_slide_count"],
            "hidden_count": s2_catalog["hidden_count"],
            "excluded_visible_count": s2_catalog["excluded_visible_count"],
            "assigned_visible_count": s2_catalog["assigned_visible_count"],
            "expression_mode_count": s2_catalog["expression_mode_count"],
            "selected_variant_count": s2_catalog["selected_variant_count"],
            "coverage_ratio": s2_catalog["coverage_ratio"],
            "thumbnails_rendered": len(s3_res["rendered_png_map"]),
            "gate": gate,
            "red_flags": gate["red_flags"],
            "warnings": gate["warnings"],
            "mode_counts_by_pattern": mode_counts_by_pattern,
            "review_token_sha256": review_token_hash,
            "assist_status": tracker.assist_status,
            "llm_call_count": tracker.llm_call_count,
            "preview_pptx": "preview_by_mode.pptx",
            "preview_purpose": "human_preview_only",
            "mode_review_manifest": "mode_review_manifest.json",
            "health_image": "template_health.png",
        }
        validate_document("distill_report", report, error_code="DISTILL_FAILED")
        render_v6_template_health(
            s3_res["rendered_png_map"],
            report,
            health_png,
            review_token=review_token,
        )
        atomic_write_json(report_json, report)

        s6_review = {
            "schema_version": SCHEMA_VERSION,
            "alias": alias,
            "revision": rev,
            "status": "red_flagged" if gate["status"] == "red" else "pending_review",
            "red_flags": gate["red_flags"],
            "warnings": gate["warnings"],
            "preview_pptx_path": str(preview_pptx),
            "health_png_path": str(health_png),
            "candidate_dir": str(cand_dir),
            "gate": gate,
        }
        validate_document("s6_review", s6_review, error_code="DISTILL_FAILED")
        commit_stage(
            job_dir,
            "s6_preview",
            s6_review,
            source_sha256,
            schema_kind="s6_review",
            job_status="completed",
        )
        exec_log.append("s6_preview")

    return strip_review_tokens(
        {
            "ok": True,
            "job_id": job_id,
            "alias": alias,
            "entry": entry,
            "mode": mode,
            "revision": rev,
            "analysis_only": False,
            "selectable": False,
            "production_state": "review_pending",
            "gate": gate,
            "s3_sha256": s3_spec["s3_sha256"],
            "assist_status": report.get("assist_status", tracker.assist_status),
            "llm_call_count": report.get("llm_call_count", tracker.llm_call_count),
            "clean_template_sha256": report["clean_template_sha256"],
            "tokens_hash": report["tokens_hash"],
            "geometry_hash": report["geometry_hash"],
            "executed_stages": exec_log,
            "skipped_stages": sorted(completed_stages),
            "job_dir": str(job_dir),
            "candidate_dir": str(cand_dir),
            "preview_pptx": str(cand_dir / "preview_by_mode.pptx"),
            "mode_review_manifest": str(cand_dir / "mode_review_manifest.json"),
            "health_image": str(cand_dir / "template_health.png"),
            "distill_report": str(cand_dir / "distill_report.json"),
        }
    )


def run_v6_pipeline(
    src_path: Path | str,
    alias: str,
    *,
    entry: str = "standard",
    analysis_only: bool = False,
    resume_job_id: str | None = None,
    theme_data: dict[str, Any] | str | Path | None = None,
    renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    trial_renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    layout_overrides: dict[str, Any] | None = None,
    logo_rgb_locks: Any = None,
    forbidden_tokens: Sequence[str] | None = None,
    check_vendor: bool = True,
    allowed_roots: Iterable[Path] | None = None,
    assist_nodes: str | Sequence[str] | None = None,
    assist_config: AssistConfig | None = None,
) -> dict[str, Any]:
    """Execute V6 pipeline: analysis_only (M1) or full production S0..S6."""
    eff_assist = assist_config or AssistConfig(enabled_nodes=parse_assist_nodes(assist_nodes))
    if analysis_only:
        return run_v6_m1_pipeline(
            src_path,
            alias,
            entry=entry,
            analysis_only=True,
            resume_job_id=resume_job_id,
            renderer=renderer,
            check_vendor=check_vendor,
            allowed_roots=allowed_roots,
            assist_nodes=assist_nodes,
            assist_config=eff_assist,
        )

    validate_client_alias(alias)
    if entry not in ("standard", "case-deck"):
        raise EngineError("INVALID_ARGUMENTS", f"Unsupported distill entry: {entry!r}")

    mode = "production"
    roots = list(allowed_roots) if allowed_roots is not None else [Path.cwd(), project_root()]
    resolved_src = resolve_contained_path(src_path, roots)

    if resume_job_id is not None:
        validate_pptx_archive(resolved_src, error_code="DISTILL_FAILED")
        source_sha256 = file_sha256(resolved_src)
        resumed = resume_job(
            alias,
            resume_job_id,
            entry=entry,
            mode=mode,
            source_sha256=source_sha256,
            stage_order=V6_PRODUCTION_STAGE_ORDER,
        )
        job_id = resume_job_id
        job_dir = resumed["job_dir"]
        completed_stages = set(resumed["completed_stages"])
        checkpoints = dict(resumed["checkpoints"])
    else:
        s0 = preflight_source(
            resolved_src,
            alias,
            entry=entry,
            check_vendor=check_vendor,
            allowed_roots=roots,
        )
        source_sha256 = s0["source_sha256"]
        job_id = f"job_{uuid.uuid4().hex[:12]}"
        created = create_or_load_job(
            alias,
            job_id,
            entry=entry,
            mode=mode,
            source_sha256=source_sha256,
        )
        job_dir = created["job_dir"]
        completed_stages = {"s0_preflight"}
        checkpoints = {"s0_preflight": s0}
        commit_stage(job_dir, "s0_preflight", s0, source_sha256)

    return _execute_v6_production_stages(
        alias=alias,
        job_id=job_id,
        job_dir=job_dir,
        entry=entry,
        mode=mode,
        resolved_src=resolved_src,
        source_sha256=source_sha256,
        completed_stages=completed_stages,
        checkpoints=checkpoints,
        theme_data=theme_data,
        renderer=renderer,
        trial_renderer=trial_renderer,
        layout_overrides=layout_overrides,
        logo_rgb_locks=logo_rgb_locks,
        forbidden_tokens=forbidden_tokens,
        check_vendor=check_vendor,
        roots=roots,
        assist_config=eff_assist,
    )


def rerun_stage(
    alias: str,
    job_id: str,
    rerun_mode: str,
    *,
    src_path: Path | str | None = None,
    theme_data: dict[str, Any] | str | Path | None = None,
    renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    trial_renderer: Any | Callable[[Path, Path], list[Path]] | None = None,
    layout_overrides: dict[str, Any] | None = None,
    logo_rgb_locks: Any = None,
    forbidden_tokens: Sequence[str] | None = None,
    allowed_roots: Iterable[Path] | None = None,
    assist_nodes: str | Sequence[str] | None = None,
    assist_config: AssistConfig | None = None,
) -> dict[str, Any]:
    """Partially re-run only declared dependent stages for R-COLOR|R-SLIDE|R-TRACK|R-TABOO."""
    eff_assist = assist_config or AssistConfig(enabled_nodes=parse_assist_nodes(assist_nodes))
    inv = invalidate_stages_for_rerun(alias, job_id, rerun_mode)
    job_dir: Path = inv["job_dir"]
    state: dict[str, Any] = inv["job_state"]
    source_sha256 = str(state["source_sha256"])
    entry = str(state["entry"])
    mode = str(state["mode"])

    resolved_src: Path | None = None
    if src_path is not None:
        roots = list(allowed_roots) if allowed_roots is not None else [Path.cwd(), project_root()]
        resolved_src = resolve_contained_path(src_path, roots)
        validate_pptx_archive(resolved_src, error_code="DISTILL_FAILED")
        if file_sha256(resolved_src) != source_sha256:
            raise EngineError("SOURCE_CHANGED", "Source PPTX SHA-256 changed; cannot partial rerun.")

    completed_stages: set[str] = set()
    checkpoints: dict[str, dict[str, Any]] = {}
    for stage_name in V6_PRODUCTION_STAGE_ORDER:
        if stage_name in inv["target_stages"]:
            continue
        ok, doc, _reason = verify_checkpoint(job_dir, stage_name, expected_source_sha256=source_sha256)
        if ok and doc is not None:
            completed_stages.add(stage_name)
            checkpoints[stage_name] = doc

    executed_stages: list[str] = []
    res = _execute_v6_production_stages(
        alias=alias,
        job_id=job_id,
        job_dir=job_dir,
        entry=entry,
        mode=mode,
        resolved_src=resolved_src,
        source_sha256=source_sha256,
        completed_stages=completed_stages,
        checkpoints=checkpoints,
        theme_data=theme_data,
        renderer=renderer,
        trial_renderer=trial_renderer,
        layout_overrides=layout_overrides,
        logo_rgb_locks=logo_rgb_locks,
        forbidden_tokens=forbidden_tokens,
        roots=list(allowed_roots) if allowed_roots is not None else None,
        executed_stages=executed_stages,
        assist_config=eff_assist,
    )
    res["rerun_mode"] = rerun_mode
    res["preserved_stages"] = sorted(completed_stages)
    res["executed_stages"] = executed_stages
    return strip_review_tokens(res)
