"""Deterministic 0-Token source budget checks, cross-master geometry deduplication, and representative page selection."""

from __future__ import annotations

from dataclasses import dataclass
import hashlib
from pathlib import Path
from typing import Any

from pptx import Presentation

from .errors import EngineError

MAX_SOURCE_BYTES = 128 * 1024 * 1024  # 128 MiB
MAX_SLIDE_COUNT = 20
WARN_SLIDE_COUNT_THRESHOLD = 16
MAX_MASTER_COUNT = 4
MAX_RAW_LAYOUT_COUNT = 64


@dataclass(frozen=True)
class SourceBudgetPolicy:
    """Explicit entry budget policy (SSOT for standard vs case-deck routing)."""

    entry: str
    max_bytes: int
    min_slides: int
    max_slides: int | None
    max_masters: int | None
    max_raw_layouts: int | None
    warn_slide_threshold: int | None


STANDARD_POLICY = SourceBudgetPolicy(
    entry="standard",
    max_bytes=MAX_SOURCE_BYTES,
    min_slides=0,
    max_slides=MAX_SLIDE_COUNT,
    max_masters=MAX_MASTER_COUNT,
    max_raw_layouts=MAX_RAW_LAYOUT_COUNT,
    warn_slide_threshold=WARN_SLIDE_COUNT_THRESHOLD,
)

CASE_DECK_POLICY = SourceBudgetPolicy(
    entry="case-deck",
    max_bytes=MAX_SOURCE_BYTES,
    min_slides=MAX_SLIDE_COUNT + 1,
    max_slides=None,
    max_masters=None,
    max_raw_layouts=None,
    warn_slide_threshold=None,
)


def get_budget_policy(entry: str) -> SourceBudgetPolicy:
    """Return the SourceBudgetPolicy for the given entry channel."""
    if entry == "standard":
        return STANDARD_POLICY
    if entry == "case-deck":
        return CASE_DECK_POLICY
    raise EngineError(
        "SOURCE_ENTRY_MISMATCH",
        f"Unsupported distillation entry channel: {entry!r} (expected 'standard' or 'case-deck').",
        {"entry": entry},
    )


def _suggest_feasible_entry(entry: str, file_size_bytes: int, slide_count: int) -> dict[str, str] | None:
    """Return an actionable alternate-entry suggestion when the other channel fits the source."""
    if entry == "standard":
        alt = CASE_DECK_POLICY
        if slide_count >= alt.min_slides and file_size_bytes <= alt.max_bytes:
            return {
                "suggested_entry": alt.entry,
                "suggested_command": f"distill <source.pptx> --alias <alias> --entry {alt.entry}",
            }
    return None


def check_entry_budget(
    entry: str,
    file_size_bytes: int,
    slide_count: int,
    master_count: int,
    raw_layout_count: int,
) -> dict[str, Any]:
    """Enforce explicit entry budget policy without implicit fallback between standard and case-deck."""
    policy = get_budget_policy(entry)

    if entry == "case-deck" and slide_count < policy.min_slides:
        raise EngineError(
            "SOURCE_ENTRY_MISMATCH",
            f"case-deck entry requires > {MAX_SLIDE_COUNT} slides (got {slide_count}); use standard entry instead.",
            {
                "entry": entry,
                "slide_count": slide_count,
                "min_slides": policy.min_slides,
                "max_standard_slides": MAX_SLIDE_COUNT,
            },
        )

    violations: list[str] = []
    exceeded_dimensions: list[dict[str, Any]] = []
    if file_size_bytes > policy.max_bytes:
        violations.append(f"file_size_bytes={file_size_bytes} > {policy.max_bytes}")
        exceeded_dimensions.append(
            {"dimension": "file_size_bytes", "actual": file_size_bytes, "limit": policy.max_bytes}
        )
    if policy.max_slides is not None and slide_count > policy.max_slides:
        violations.append(f"slide_count={slide_count} > {policy.max_slides}")
        exceeded_dimensions.append(
            {"dimension": "slide_count", "actual": slide_count, "limit": policy.max_slides}
        )
    if policy.max_masters is not None and master_count > policy.max_masters:
        violations.append(f"master_count={master_count} > {policy.max_masters}")
        exceeded_dimensions.append(
            {"dimension": "master_count", "actual": master_count, "limit": policy.max_masters}
        )
    if policy.max_raw_layouts is not None and raw_layout_count > policy.max_raw_layouts:
        violations.append(f"raw_layout_count={raw_layout_count} > {policy.max_raw_layouts}")
        exceeded_dimensions.append(
            {
                "dimension": "raw_layout_count",
                "actual": raw_layout_count,
                "limit": policy.max_raw_layouts,
            }
        )

    if violations:
        details: dict[str, Any] = {
            "entry": entry,
            "file_size_bytes": file_size_bytes,
            "max_bytes": policy.max_bytes,
            "slide_count": slide_count,
            "master_count": master_count,
            "raw_layout_count": raw_layout_count,
            "violations": violations,
            "exceeded_dimensions": exceeded_dimensions,
        }
        message = f"Source PPTX exceeds {entry} distillation budget: {'; '.join(violations)}."
        suggestion = _suggest_feasible_entry(entry, file_size_bytes, slide_count)
        if suggestion is not None:
            details.update(suggestion)
            message += f" Feasible alternative: rerun with --entry {suggestion['suggested_entry']}."
        else:
            message += " No entry channel can accept this source: both standard and case-deck limits are exceeded."
        raise EngineError("SOURCE_BUDGET_EXCEEDED", message, details)

    warnings: list[dict[str, str]] = []
    if policy.warn_slide_threshold is not None and slide_count >= policy.warn_slide_threshold:
        warnings.append(
            {
                "code": "SOURCE_SLIDE_COUNT_HIGH",
                "message": f"Source has {slide_count} slides (recommended <= 15, hard limit {policy.max_slides}).",
            }
        )
    if master_count > 1:
        warnings.append(
            {
                "code": "SOURCE_MULTI_MASTER",
                "message": f"Source has {master_count} slide masters; cross-master geometry deduplication applied.",
            }
        )

    return {
        "ok": True,
        "entry": entry,
        "file_size_bytes": file_size_bytes,
        "slide_count": slide_count,
        "master_count": master_count,
        "raw_layout_count": raw_layout_count,
        "warnings": warnings,
    }


def check_source_budget(src_path: Path, prs: Presentation | None = None) -> dict[str, Any]:
    """Enforce input budget limits before invoking ppt-master."""
    if not src_path.exists() or not src_path.is_file():
        raise EngineError("DISTILL_FAILED", f"Source PPTX not found: {src_path}")

    file_size_bytes = src_path.stat().st_size
    if file_size_bytes > MAX_SOURCE_BYTES:
        raise EngineError(
            "SOURCE_BUDGET_EXCEEDED",
            f"Source PPTX size {file_size_bytes} bytes exceeds 128 MiB limit ({MAX_SOURCE_BYTES} bytes).",
            {"file_size_bytes": file_size_bytes, "max_bytes": MAX_SOURCE_BYTES},
        )

    if prs is None:
        try:
            prs = Presentation(str(src_path))
        except Exception as exc:
            raise EngineError("DISTILL_FAILED", f"Cannot open PPTX via python-pptx: {exc}") from exc

    slide_count = len(prs.slides)
    master_count = len(prs.slide_masters)
    raw_layout_count = sum(len(m.slide_layouts) for m in prs.slide_masters)

    violations: list[str] = []
    if slide_count > MAX_SLIDE_COUNT:
        violations.append(f"slide_count={slide_count} > {MAX_SLIDE_COUNT}")
    if master_count > MAX_MASTER_COUNT:
        violations.append(f"master_count={master_count} > {MAX_MASTER_COUNT}")
    if raw_layout_count > MAX_RAW_LAYOUT_COUNT:
        violations.append(f"raw_layout_count={raw_layout_count} > {MAX_RAW_LAYOUT_COUNT}")

    if violations:
        raise EngineError(
            "SOURCE_BUDGET_EXCEEDED",
            f"Source PPTX exceeds distillation budget: {'; '.join(violations)}.",
            {
                "file_size_bytes": file_size_bytes,
                "slide_count": slide_count,
                "master_count": master_count,
                "raw_layout_count": raw_layout_count,
                "violations": violations,
            },
        )

    warnings: list[dict[str, str]] = []
    if slide_count >= WARN_SLIDE_COUNT_THRESHOLD:
        warnings.append(
            {
                "code": "SOURCE_SLIDE_COUNT_HIGH",
                "message": f"Source has {slide_count} slides (recommended <= 15, hard limit {MAX_SLIDE_COUNT}).",
            }
        )
    if master_count > 1:
        warnings.append(
            {
                "code": "SOURCE_MULTI_MASTER",
                "message": f"Source has {master_count} slide masters; cross-master geometry deduplication applied.",
            }
        )

    return {
        "ok": True,
        "file_size_bytes": file_size_bytes,
        "slide_count": slide_count,
        "master_count": master_count,
        "raw_layout_count": raw_layout_count,
        "warnings": warnings,
    }


def map_pattern_for_layout(layout_name: str, roles: list[str]) -> tuple[str, str]:
    """Map a PPTX layout name and placeholder roles to a core pattern ID and tier."""
    lname = layout_name.lower()
    if any(k in lname for k in ("cover", "title slide", "封面")):
        return "P01_cover_scope_nav", "core"
    if any(k in lname for k in ("section", "divider", "目录", "过渡", "ending", "封底")):
        return "P01_cover_scope_nav", "core"
    if any(k in lname for k in ("summary", "摘要")):
        return "P02_exec_summary", "core"
    if any(k in lname for k in ("chart", "data", "图表", "数据")) or any("chart" in r for r in roles):
        return "P03_chart_insight", "core"
    if any(k in lname for k in ("compare", "two content", "comparison", "对比")):
        return "P09_current_vs_target", "core"
    if any(k in lname for k in ("table", "matrix", "矩阵", "表格")) or any("table" in r for r in roles):
        return "P04_option_matrix", "core"
    if any(k in lname for k in ("process", "flow", "流程")):
        return "P11_process_service_blueprint", "core"
    if any(k in lname for k in ("blank", "空白", "content", "正文")):
        return "P02_exec_summary", "core"
    return "P14_concept_mechanism", "long_tail"


def _layout_geometry_signature(layout: Any) -> tuple[tuple[tuple[str, int, tuple[int, int, int, int]], ...], list[str], list[list[int]]]:
    """Compute cross-master geometry signature from sorted (role, idx, quantized_bbox)."""
    roles: list[str] = []
    ph_items: list[tuple[str, int, tuple[int, int, int, int]]] = []
    qboxes: list[list[int]] = []
    for ph in layout.placeholders:
        ph_type = str(ph.placeholder_format.type).split(".")[-1].lower()
        ph_idx = int(getattr(ph.placeholder_format, "idx", 0) or 0)
        qbox = (
            round((ph.left or 0) / 100000),
            round((ph.top or 0) / 100000),
            round((ph.width or 0) / 100000),
            round((ph.height or 0) / 100000),
        )
        roles.append(ph_type)
        ph_items.append((ph_type, ph_idx, qbox))
        qboxes.append(list(qbox))
    return tuple(sorted(ph_items)), roles, qboxes


def _family_id_from_sig(sig: tuple[tuple[str, int, tuple[int, int, int, int]], ...]) -> str:
    digest = hashlib.sha256(repr(sig).encode("utf-8")).hexdigest()[:8]
    return f"gf_{digest}"


def catalog_layouts_and_families(prs: Presentation) -> dict[str, Any]:
    """Build full layout_instances and cross-master deduplicated geometry_families."""
    layout_instances: list[dict[str, Any]] = []
    families_by_sig: dict[tuple[Any, ...], dict[str, Any]] = {}
    total_raw = 0

    for m_idx, master in enumerate(prs.slide_masters):
        for l_idx, layout in enumerate(master.slide_layouts):
            total_raw += 1
            sig, roles, qboxes = _layout_geometry_signature(layout)
            layout_id = f"m{m_idx}_l{l_idx}"
            layout_name = layout.name or f"Layout {l_idx}"
            pattern_id, tier = map_pattern_for_layout(layout_name, roles)

            if sig not in families_by_sig:
                family_id = _family_id_from_sig(sig)
                families_by_sig[sig] = {
                    "family_id": family_id,
                    "layout_id": layout_id,
                    "name": layout_name,
                    "master_index": m_idx,
                    "layout_index": l_idx,
                    "master_indices": [m_idx],
                    "member_layout_ids": [layout_id],
                    "member_count": 1,
                    "placeholder_roles": roles,
                    "placeholder_boxes": qboxes,
                    "mapped_pattern": pattern_id,
                    "tier": tier,
                }
            else:
                fam = families_by_sig[sig]
                fam["member_layout_ids"].append(layout_id)
                fam["member_count"] += 1
                if m_idx not in fam["master_indices"]:
                    fam["master_indices"].append(m_idx)
                family_id = fam["family_id"]

            layout_instances.append(
                {
                    "layout_id": layout_id,
                    "name": layout_name,
                    "master_index": m_idx,
                    "layout_index": l_idx,
                    "placeholder_roles": roles,
                    "placeholder_boxes": qboxes,
                    "mapped_pattern": pattern_id,
                    "tier": tier,
                    "geometry_family_id": family_id,
                }
            )

    geometry_families = list(families_by_sig.values())
    return {
        "layout_instances": layout_instances,
        "geometry_families": geometry_families,
        "raw_layout_count": total_raw,
        "geometry_family_count": len(geometry_families),
        "master_count": len(prs.slide_masters),
    }


def _slide_content_score(slide: Any) -> tuple[int, int, int, int]:
    """Deterministic richness score (has_chart, has_table, shape_count, -slide_idx) helper."""
    has_chart = 0
    has_table = 0
    has_pic = 0
    shape_count = len(slide.shapes)
    for sh in slide.shapes:
        if getattr(sh, "has_chart", False):
            has_chart = 1
        if getattr(sh, "has_table", False):
            has_table = 1
        if getattr(sh, "shape_type", None) == 13:  # PICTURE
            has_pic = 1
    return (has_chart, has_table, has_pic, shape_count)


def select_representative_pages(
    prs: Presentation,
    layout_instances: list[dict[str, Any]],
    geometry_families: list[dict[str, Any]],
    max_pages: int = 6,
) -> list[dict[str, Any]]:
    """Deterministically select up to max_pages representative slides with selection_reason."""
    slides = list(prs.slides)
    if not slides or max_pages <= 0:
        return []

    # Map (master_obj_id, layout_obj_id) -> layout_instance
    layout_lookup: dict[tuple[int, int], dict[str, Any]] = {}
    inst_by_id = {inst["layout_id"]: inst for inst in layout_instances}
    for m_idx, master in enumerate(prs.slide_masters):
        for l_idx, layout in enumerate(master.slide_layouts):
            lid = f"m{m_idx}_l{l_idx}"
            if lid in inst_by_id:
                layout_lookup[(id(master), id(layout))] = inst_by_id[lid]

    candidates: list[dict[str, Any]] = []
    for s_idx, slide in enumerate(slides):
        sl_layout = slide.slide_layout
        sl_master = getattr(sl_layout, "slide_master", None)
        inst = layout_lookup.get((id(sl_master), id(sl_layout)))
        if inst is None:
            sig, roles, _ = _layout_geometry_signature(sl_layout)
            fam_id = _family_id_from_sig(sig)
            pattern_id, _ = map_pattern_for_layout(getattr(sl_layout, "name", "") or "", roles)
            inst_info = {
                "layout_id": f"slide_{s_idx}",
                "name": getattr(sl_layout, "name", "") or f"Layout {s_idx}",
                "geometry_family_id": fam_id,
                "mapped_pattern": pattern_id,
            }
        else:
            inst_info = inst
        candidates.append(
            {
                "page_number": s_idx + 1,
                "slide_index": s_idx,
                "layout_id": inst_info["layout_id"],
                "layout_name": inst_info["name"],
                "geometry_family_id": inst_info["geometry_family_id"],
                "mapped_pattern": inst_info["mapped_pattern"],
                "score": _slide_content_score(slide),
            }
        )

    selected: dict[int, dict[str, Any]] = {}
    seen_families: set[str] = set()
    seen_patterns: set[str] = set()

    def _pick(cand: dict[str, Any], reason: str) -> None:
        pnum = int(cand["page_number"])
        selected[cand["slide_index"]] = {
            "page_number": pnum,
            "slide_index": cand["slide_index"],
            "layout_id": cand["layout_id"],
            "layout_name": cand["layout_name"],
            "geometry_family_id": cand["geometry_family_id"],
            "mapped_pattern": cand["mapped_pattern"],
            "selection_reason": reason,
            "representative_svg": f"representative_pages/page_{pnum:02d}.svg",
        }
        if cand["geometry_family_id"]:
            seen_families.add(cand["geometry_family_id"])
        seen_patterns.add(cand["mapped_pattern"])

    # 1. Always include first slide (cover / opening anchor)
    _pick(candidates[0], "first_slide_cover")

    # 2. Cover distinct geometry families (preferring richer content, tie-broken by slide_index)
    remaining = [c for c in candidates[1:]]
    for cand in sorted(remaining, key=lambda c: (-c["score"][0], -c["score"][1], -c["score"][2], -c["score"][3], c["slide_index"])):
        if len(selected) >= max_pages:
            break
        fam_id = cand["geometry_family_id"]
        if fam_id and fam_id not in seen_families:
            _pick(cand, f"distinct_family:{fam_id}")

    # 3. Cover distinct mapped patterns if slots remain
    if len(selected) < max_pages:
        for cand in sorted(remaining, key=lambda c: (-c["score"][0], -c["score"][1], -c["score"][2], -c["score"][3], c["slide_index"])):
            if len(selected) >= max_pages:
                break
            if cand["slide_index"] not in selected and cand["mapped_pattern"] not in seen_patterns:
                _pick(cand, f"distinct_pattern:{cand['mapped_pattern']}")

    # 4. Fill remaining slots by content richness
    if len(selected) < max_pages:
        for cand in sorted(remaining, key=lambda c: (-c["score"][0], -c["score"][1], -c["score"][2], -c["score"][3], c["slide_index"])):
            if len(selected) >= max_pages:
                break
            if cand["slide_index"] not in selected:
                _pick(cand, "content_diversity")

    return [selected[idx] for idx in sorted(selected)]
