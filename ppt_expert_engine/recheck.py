"""V7 AC-56: read-only recheck of human-edited PPTX decks (independent immutable reports).

Never signs or renews delivery eligibility; run_state and prior artifacts must be
byte-identical before and after the call. Invalid input returns INVALID_INPUT via
CLI JSON only (zero disk writes, no recheck directory).
"""

from __future__ import annotations

import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from pptx import Presentation

from .errors import EngineError
from .qa_lint import lint_post_pptx
from .run_state import run_dir_for
from .security import atomic_write_json
from .semantic_bindings import SEMANTIC_RULES_VERSION


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _is_blocking(finding: dict[str, Any]) -> bool:
    return str(finding.get("severity") or "error").lower() != "warning"


def _invalid_input(exc: EngineError) -> dict[str, Any]:
    return {
        "ok": False,
        "recheck_verdict": "INVALID_INPUT",
        "error_code": exc.code,
        "message": exc.message,
    }


def _duplicate_title_findings_from_prs(prs: Any) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    titles: list[tuple[int, str]] = []
    for idx, slide in enumerate(prs.slides):
        text = ""
        try:
            if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
                text = slide.shapes.title.text_frame.text.strip()
        except Exception:
            text = ""
        if text:
            titles.append((idx + 1, " ".join(text.split()).lower()))
    seen: dict[str, list[int]] = {}
    for num, norm in titles:
        seen.setdefault(norm, []).append(num)
    for _, nums in sorted(seen.items(), key=lambda kv: kv[1]):
        if len(nums) > 1:
            findings.append(
                {
                    "rule_id": "LAYOUT_DUPLICATE_TITLE",
                    "severity": "warning",
                    "pages": nums,
                    "message": f"Identical slide title across pages {nums}.",
                }
            )
    return findings


def _vertical_void_findings(prs: Any) -> list[dict[str, Any]]:
    """Post-hoc structural vertical-void check: same 150px@720p default as pre-lint, scaled to slide height."""
    findings: list[dict[str, Any]] = []
    slide_h = getattr(prs, "slide_height", None)
    if not slide_h:
        return findings
    threshold_px = 150.0
    scale = 720.0 / float(slide_h)
    for idx, slide in enumerate(prs.slides):
        intervals: list[tuple[float, float]] = []
        for shape in slide.shapes:
            top = getattr(shape, "top", None)
            height = getattr(shape, "height", None)
            if top is None or height is None or height <= 0:
                continue
            has_text = False
            try:
                has_text = bool(shape.has_text_frame) and bool(shape.text_frame.text.strip())
            except Exception:
                has_text = False
            if not (has_text or shape.shape_type == 13):  # 13 == PICTURE
                continue
            intervals.append((float(top) * scale, float(top + height) * scale))
        if len(intervals) < 2:
            continue
        intervals.sort()
        merged: list[list[float]] = []
        for a, b in intervals:
            if merged and a <= merged[-1][1]:
                merged[-1][1] = max(merged[-1][1], b)
            else:
                merged.append([a, b])
        if len(merged) < 2:
            continue
        max_gap = max(((cur[0] - prev[1]) for prev, cur in zip(merged, merged[1:])), default=0.0)
        if max_gap > threshold_px:
            findings.append(
                {
                    "rule_id": "LAYOUT_VERTICAL_VOID",
                    "severity": "warning",
                    "page": idx + 1,
                    "gap_px": round(max_gap, 1),
                    "threshold": threshold_px,
                    "threshold_source": "default",
                    "message": f"Slide {idx + 1}: structural vertical void {max_gap:.0f}px exceeds {threshold_px:.0f}px.",
                }
            )
    return findings


def _shape_style_families(shape: Any) -> tuple[str | None, str | None]:
    fill_family: str | None = None
    stroke_family: str | None = None
    try:
        fill = shape.fill
        ftype = fill.type
        if ftype is not None:
            try:
                fill_family = f"solid:{fill.fore_color.rgb}"
            except Exception:
                fill_family = f"type:{ftype}"
    except Exception:
        fill_family = None
    try:
        line = shape.line
        try:
            stroke_family = f"solid:{line.color.rgb}"
        except Exception:
            width = line.width
            stroke_family = None if width in (None, 0) else f"line:{width}"
    except Exception:
        stroke_family = None
    return fill_family, stroke_family


def _sibling_style_drift_findings(prs: Any) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides):
        groups: dict[tuple[int, int, str], list[Any]] = {}
        for shape in slide.shapes:
            w = getattr(shape, "width", None)
            h = getattr(shape, "height", None)
            if not w or not h:
                continue
            try:
                stype = str(shape.shape_type)
            except Exception:
                stype = "unknown"
            groups.setdefault((int(w), int(h), stype), []).append(shape)
        for _, group in groups.items():
            if len(group) < 3:
                continue
            fills: set[str] = set()
            strokes: set[str] = set()
            for sh in group:
                fill_family, stroke_family = _shape_style_families(sh)
                if fill_family:
                    fills.add(fill_family)
                if stroke_family:
                    strokes.add(stroke_family)
            if len(fills) >= 2 or len(strokes) >= 2:
                findings.append(
                    {
                        "rule_id": "LAYOUT_SIBLING_STYLE_DRIFT",
                        "severity": "warning",
                        "page": idx + 1,
                        "fills": sorted(fills)[:4],
                        "strokes": sorted(strokes)[:4],
                        "message": (
                            f"Slide {idx + 1}: {len(group)} same-size sibling shapes differ in "
                            f"fill/stroke families (fills={sorted(fills)[:4]}, strokes={sorted(strokes)[:4]})."
                        ),
                    }
                )
    return findings


def _structural_layout_findings(pptx: Path) -> list[dict[str, Any]]:
    prs = Presentation(str(pptx))
    return (
        _duplicate_title_findings_from_prs(prs)
        + _vertical_void_findings(prs)
        + _sibling_style_drift_findings(prs)
    )


def recheck_deck(workspace_root: str | Path, run_id: str, pptx_path: str | Path) -> dict[str, Any]:
    """Recheck a human-edited deck read-only; write only .review/rechecks/<recheck_id>/."""
    ws = Path(workspace_root).resolve()
    rdir = run_dir_for(ws, run_id, create=False)
    state_path = rdir / "run_state.json"
    state_before = state_path.read_bytes() if state_path.is_file() else None

    resolved = Path(pptx_path).resolve()
    if ws not in resolved.parents:
        return _invalid_input(
            EngineError("INVALID_PATH", f"PPTX path escapes workspace: {pptx_path}")
        )
    if not resolved.is_file():
        return _invalid_input(EngineError("INVALID_PATH", f"PPTX not found: {resolved}"))
    if resolved.suffix.lower() != ".pptx":
        return _invalid_input(
            EngineError(
                "INVALID_PATH",
                f"recheck-deck accepts .pptx only (got '{resolved.suffix}'); macro-enabled or legacy formats are rejected.",
            )
        )

    fact_doc: dict[str, Any] | None = None
    fact_base_sha: str | None = None
    fb_path = rdir / "fact_base.json"
    if fb_path.is_file():
        try:
            loaded_fb = json.loads(fb_path.read_text(encoding="utf-8"))
            if isinstance(loaded_fb, dict):
                fact_doc = loaded_fb
                from .facts import canonical_fact_base_sha256

                fact_base_sha = canonical_fact_base_sha256(fact_doc)
        except Exception:
            fact_doc = None
            fact_base_sha = None

    try:
        post = lint_post_pptx(resolved, fact_doc=fact_doc)
    except EngineError as exc:
        return _invalid_input(exc)

    try:
        layout_findings = _structural_layout_findings(resolved)
    except EngineError:
        raise
    except Exception as exc:
        layout_findings = [
            {
                "rule_id": "LAYOUT_STRUCTURAL_PARSE",
                "severity": "warning",
                "message": f"Structural title parse failed: {exc}",
            }
        ]

    post_blocking = [f for f in post.get("findings", []) if _is_blocking(f)]
    verdict = "ISSUES_FOUND" if (post_blocking or layout_findings) else "PASS"

    input_sha = _sha256_file(resolved)
    recheck_id = f"rc_{input_sha[:16]}"
    out_dir = rdir / ".review" / "rechecks" / recheck_id
    report_path = out_dir / "recheck_report.json"

    if report_path.is_file():
        existing = report_path.read_text(encoding="utf-8")
        try:
            cached_doc = json.loads(existing)
        except Exception:
            cached_doc = {}
        if (
            cached_doc.get("semantic_rules_version") == SEMANTIC_RULES_VERSION
            and cached_doc.get("fact_base_sha256") == fact_base_sha
        ):
            cached_verdict = str(cached_doc.get("recheck_verdict") or "ISSUES_FOUND")
            state_after = state_path.read_bytes() if state_path.is_file() else None
            if state_before != state_after:
                raise EngineError(
                    "RECHECK_STATE_MUTATED",
                    "run_state.json changed during recheck; read-only invariant violated.",
                )
            return {
                "ok": cached_verdict == "PASS",
                "recheck_verdict": cached_verdict,
                "recheck_id": recheck_id,
                "recheck_report": str(report_path),
                "input_pptx_sha256": input_sha,
                "cached": True,
                "cached_report_sha256": hashlib.sha256(existing.encode("utf-8")).hexdigest(),
            }

    report = {
        "schema_version": "1.0",
        "semantic_rules_version": SEMANTIC_RULES_VERSION,
        "fact_base_sha256": fact_base_sha,
        "run_id": run_id,
        "recheck_id": recheck_id,
        "input_pptx_sha256": input_sha,
        "rechecked_at": _utc_now(),
        "recheck_verdict": verdict,
        "post_gate": post,
        "layout_findings": layout_findings,
        "pass_scope": "structure_and_post_gate_only",
        "semantic_bindings": "NOT_VERIFIED",
        "semantic_bindings_note": (
            "data-fact-* attributes are not reliably persisted in OOXML by the vendor "
            "compiler; semantic binding recheck requires original build evidence and is "
            "honestly reported as NOT_VERIFIED."
        ),
    }
    out_dir.mkdir(parents=True, exist_ok=True)
    atomic_write_json(report_path, report)

    state_after = state_path.read_bytes() if state_path.is_file() else None
    if state_before != state_after:
        raise EngineError(
            "RECHECK_STATE_MUTATED",
            "run_state.json changed during recheck; read-only invariant violated.",
        )

    return {
        "ok": verdict == "PASS",
        "recheck_verdict": verdict,
        "recheck_id": recheck_id,
        "recheck_report": str(report_path),
        "input_pptx_sha256": input_sha,
        "post_blocking_count": len(post_blocking),
        "layout_finding_count": len(layout_findings),
    }
