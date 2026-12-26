"""V6 S2 full expression-mode deduplication, 4-level identity clustering, and coverage gate."""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any, Mapping, Sequence

from .distill_assist import AssistConfig, AssistTracker, extract_page_text_bboxes, judge_candidates
from .distill_geometry import map_pattern_for_layout
from .distill_schemas import SCHEMA_VERSION, validate_document
from .errors import EngineError

DISTANCE_THRESHOLD = 0.12
NEAR_DUPLICATE_PROBE_THRESHOLD = 0.30
MIN_VARIANTS_PER_MODE = 3
MAX_VARIANTS_PER_MODE = 5


def _is_blank_page(page: dict[str, Any]) -> bool:
    objs = page.get("objects", [])
    if not objs:
        return True
    has_meaningful_content = any(
        (o.get("text_char_count", 0) > 0)
        or (o.get("category") in ("chart", "table", "image", "connector", "group"))
        or (o.get("bbox_emu", [0, 0, 0, 0])[2] > 0 and o.get("bbox_emu", [0, 0, 0, 0])[3] > 0)
        for o in objs
    )
    return not has_meaningful_content


def _grid_cell(bbox: list[float]) -> tuple[int, int]:
    cx = bbox[0] + bbox[2] / 2.0
    cy = bbox[1] + bbox[3] / 2.0
    col = min(2, max(0, int(cx / 640.0)))
    row = min(2, max(0, int(cy / 360.0)))
    return col, row


def _infer_topology_and_reading_order(objects: list[dict[str, Any]]) -> tuple[str, str]:
    content_objs = [
        o for o in objects
        if o.get("role") not in ("dt", "ftr", "sldnum")
        and (o.get("bbox", [0, 0, 0, 0])[2] > 0 and o.get("bbox", [0, 0, 0, 0])[3] > 0)
    ]
    if len(content_objs) <= 1:
        return "single_panel", "top_to_bottom"

    cols = sorted({_grid_cell(o["bbox"])[0] for o in content_objs})
    rows = sorted({_grid_cell(o["bbox"])[1] for o in content_objs})

    if len(cols) >= 3:
        topology = "three_column"
    elif len(cols) == 2 and len(rows) >= 2:
        topology = "grid_2x2"
    elif len(cols) == 2:
        topology = "two_column"
    elif len(rows) >= 2:
        topology = "two_row"
    else:
        topology = "single_panel"

    xs = [o["bbox"][0] + o["bbox"][2] / 2.0 for o in content_objs]
    ys = [o["bbox"][1] + o["bbox"][3] / 2.0 for o in content_objs]
    x_span = max(xs) - min(xs) if xs else 0.0
    y_span = max(ys) - min(ys) if ys else 0.0

    if x_span > y_span * 1.35:
        reading_order = "left_to_right"
    elif len(cols) >= 2 and len(rows) >= 2:
        reading_order = "grid"
    else:
        reading_order = "top_to_bottom"

    return topology, reading_order


def _extract_expression_features(page: dict[str, Any]) -> dict[str, Any]:
    counts = page.get("shape_counts", {})
    objects = page.get("objects", [])

    charts = [o.get("chart_type") for o in objects if o.get("category") == "chart" and o.get("chart_type")]
    if counts.get("chart", 0) > 0:
        primary_carrier = "chart"
        subtype = ",".join(sorted(set(charts))) if charts else "chart_generic"
    elif counts.get("table", 0) > 0:
        primary_carrier = "table"
        subtype = "table"
    elif counts.get("connector", 0) > 0:
        primary_carrier = "diagram_connector"
        subtype = "none"
    elif counts.get("image", 0) > 0 and counts.get("text", 0) <= 2:
        primary_carrier = "image"
        subtype = "none"
    elif counts.get("group", 0) > 0:
        primary_carrier = "grouped_diagram"
        subtype = "none"
    elif counts.get("image", 0) > 0 and counts.get("text", 0) > 2:
        primary_carrier = "mixed_image_text"
        subtype = "none"
    else:
        primary_carrier = "text_blocks"
        subtype = "none"

    topology, reading_order = _infer_topology_and_reading_order(objects)

    role_pos_pairs: list[tuple[str, int, int]] = []
    for o in objects:
        role = str(o.get("role", "free_shape"))
        if role in ("dt", "ftr", "sldnum"):
            continue
        col, row = _grid_cell(o.get("bbox", [0.0, 0.0, 0.0, 0.0]))
        if o.get("is_placeholder") or role in ("chart", "table", "image"):
            role_pos_pairs.append((role, col, row))
    role_pos_tuple = tuple(sorted(set(role_pos_pairs)))

    total_shapes = len(objects)
    if total_shapes <= 3:
        density_bucket = "low"
    elif total_shapes <= 9:
        density_bucket = "medium"
    else:
        density_bucket = "high"

    layout_name = str(page.get("layout_name", ""))
    roles = [str(o.get("role", "")) for o in objects]
    is_blank_layout = "blank" in layout_name.lower() or "空白" in layout_name
    if not is_blank_layout and layout_name:
        mapped_pattern, tier = map_pattern_for_layout(layout_name, roles)
    else:
        if primary_carrier == "chart":
            mapped_pattern, tier = "P03_chart_insight", "core"
        elif primary_carrier == "table":
            mapped_pattern, tier = "P04_option_matrix", "core"
        elif primary_carrier == "diagram_connector":
            mapped_pattern, tier = "P11_process_service_blueprint", "core"
        elif topology in ("two_column", "grid_2x2"):
            mapped_pattern, tier = "P09_current_vs_target", "core"
        elif total_shapes <= 2 and counts.get("text", 0) >= 1:
            mapped_pattern, tier = "P01_cover_scope_nav", "core"
        elif primary_carrier == "text_blocks":
            mapped_pattern, tier = "P02_exec_summary", "core"
        else:
            mapped_pattern, tier = "P14_concept_mechanism", "long_tail"

    geom_boxes = frozenset(
        (
            str(o.get("role", "")),
            round(o.get("bbox", [0.0, 0.0, 0.0, 0.0])[0] / 80.0),
            round(o.get("bbox", [0.0, 0.0, 0.0, 0.0])[1] / 80.0),
            round(o.get("bbox", [0.0, 0.0, 0.0, 0.0])[2] / 80.0),
            round(o.get("bbox", [0.0, 0.0, 0.0, 0.0])[3] / 80.0),
        )
        for o in objects
    )

    return {
        "primary_visual_carrier": primary_carrier,
        "chart_or_table_subtype": subtype,
        "reading_order": reading_order,
        "content_region_topology": topology,
        "role_position_pairs": [list(item) for item in role_pos_tuple],
        "role_position_key": role_pos_tuple,
        "density_bucket": density_bucket,
        "mapped_pattern": mapped_pattern,
        "tier": tier,
        "_geom_boxes": geom_boxes,
    }


def _density_distance(a: str, b: str) -> float:
    if a == b:
        return 0.0
    order = {"low": 0, "medium": 1, "high": 2}
    return 0.5 * abs(order.get(a, 1) - order.get(b, 1))


def _tolerant_matched_count(boxes_a: frozenset, boxes_b: frozenset) -> int:
    """Count boxes of A matched in B within +/-1 quantization grid cell (same role)."""
    remaining = list(boxes_b)
    matched = 0
    for ba in boxes_a:
        for i, bb in enumerate(remaining):
            if ba[0] == bb[0] and all(abs(ba[k] - bb[k]) <= 1 for k in (1, 2, 3, 4)):
                matched += 1
                remaining.pop(i)
                break
    return matched


def _is_text_duplicate(
    anchor_page: dict[str, Any],
    anchor_feat: dict[str, Any],
    page: dict[str, Any],
    feat: dict[str, Any],
) -> bool:
    """Verbatim-duplicate pages (modulo page-number digits) sharing identical hard-split keys."""
    sig_a = anchor_page.get("text_signature")
    sig_b = page.get("text_signature")
    if not sig_a or not sig_b or sig_a != sig_b:
        return False
    return (
        anchor_feat["role_position_key"] == feat["role_position_key"]
        and anchor_feat["primary_visual_carrier"] == feat["primary_visual_carrier"]
        and anchor_feat["chart_or_table_subtype"] == feat["chart_or_table_subtype"]
    )


def _expression_distance(
    page_a: dict[str, Any],
    feat_a: dict[str, Any],
    page_b: dict[str, Any],
    feat_b: dict[str, Any],
) -> float | None:
    """Compute weighted clustering distance; return None on hard split.

    A3 over-merge defense: differing normalized text signatures contribute a
    0.15 penalty term, which alone exceeds DISTANCE_THRESHOLD (0.12) so pages
    with different text are never merged even when geometry coincides, while
    landing inside the NEAR_DUPLICATE_MODE_SPLIT probe band (<= 0.30) so the
    split pair is surfaced to humans as a possible missed merge.
    """
    if feat_a["role_position_key"] != feat_b["role_position_key"]:
        return None
    if feat_a["primary_visual_carrier"] != feat_b["primary_visual_carrier"]:
        return None
    if feat_a["chart_or_table_subtype"] != feat_b["chart_or_table_subtype"]:
        return None

    if page_a.get("geometry_signature") == page_b.get("geometry_signature"):
        geom_dist = 0.0
    else:
        boxes_a = feat_a["_geom_boxes"]
        boxes_b = feat_b["_geom_boxes"]
        union_size = max(len(boxes_a), len(boxes_b))
        matched = _tolerant_matched_count(boxes_a, boxes_b)
        geom_dist = 1.0 - (matched / union_size) if union_size else 0.0

    topo_match = feat_a["content_region_topology"] == feat_b["content_region_topology"]
    order_match = feat_a["reading_order"] == feat_b["reading_order"]
    if topo_match and order_match:
        topo_dist = 0.0
    elif topo_match or order_match:
        topo_dist = 0.5
    else:
        topo_dist = 1.0

    carrier_dist = 0.0  # guaranteed equal after hard split
    dens_dist = _density_distance(feat_a["density_bucket"], feat_b["density_bucket"])
    sig_a = page_a.get("text_signature")
    sig_b = page_b.get("text_signature")
    text_dist = 1.0 if (sig_a and sig_b and sig_a != sig_b) else 0.0

    return (
        0.35 * geom_dist
        + 0.20 * topo_dist
        + 0.20 * carrier_dist
        + 0.10 * dens_dist
        + 0.15 * text_dist
    )


def _variant_quality_key(item: tuple[dict[str, Any], dict[str, Any]]) -> tuple[int, int, int, int]:
    page, _ = item
    counts = page.get("shape_counts", {})
    risks = set(page.get("risk_flags", []))
    richness = (
        counts.get("chart", 0) * 5
        + counts.get("table", 0) * 4
        + counts.get("image", 0) * 3
        + counts.get("connector", 0) * 2
        + counts.get("text", 0)
    )
    risk_penalty = sum(1 for r in risks if r in ("cropped_image", "embedded_workbook"))
    return (-richness, risk_penalty, -len(page.get("objects", [])), int(page.get("page_number", 0)))


def _select_mode_variants(
    expression_id: str,
    members: list[tuple[dict[str, Any], dict[str, Any]]],
) -> tuple[list[dict[str, Any]], list[str]]:
    """Select 3-5 distinct high-quality variants without ever duplicating a page."""
    ranked = sorted(members, key=_variant_quality_key)
    selected_items: list[tuple[dict[str, Any], dict[str, Any]]] = []
    seen_fingerprints: set[str] = set()
    seen_page_ids: set[str] = set()

    # Pass 1: prefer distinct content fingerprints
    for item in ranked:
        page, _ = item
        pid = page["page_id"]
        fp = page["content_fingerprint"]
        if fp not in seen_fingerprints and pid not in seen_page_ids:
            selected_items.append(item)
            seen_fingerprints.add(fp)
            seen_page_ids.add(pid)
            if len(selected_items) >= MAX_VARIANTS_PER_MODE:
                break

    # Pass 2: fill up to MAX_VARIANTS_PER_MODE with remaining distinct pages
    if len(selected_items) < MAX_VARIANTS_PER_MODE:
        for item in ranked:
            page, _ = item
            pid = page["page_id"]
            if pid not in seen_page_ids:
                selected_items.append(item)
                seen_page_ids.add(pid)
                if len(selected_items) >= MAX_VARIANTS_PER_MODE:
                    break

    selected_variants: list[dict[str, Any]] = []
    for idx, (page, feat) in enumerate(selected_items):
        selected_variants.append(
            {
                "variant_id": f"var_{expression_id}_{page['page_id']}",
                "expression_id": expression_id,
                "variant_rank": idx + 1,
                "page_id": page["page_id"],
                "page_number": page["page_number"],
                "slide_part": page["slide_part"],
                "layout_instance_id": page.get("layout_id") or "unassigned",
                "geometry_family_id": f"gf_{page['geometry_signature'][:8]}",
                "mapped_pattern": feat["mapped_pattern"],
            }
        )

    alternate_page_ids = [
        page["page_id"] for page, _ in ranked if page["page_id"] not in seen_page_ids
    ]
    return selected_variants, alternate_page_ids


def verify_coverage(catalog: dict[str, Any]) -> dict[str, Any]:
    """Verify full slide conservation, disjoint mode membership, and >=1 representative per mode."""
    src_count = int(catalog["source_slide_count"])
    hidden_count = int(catalog["hidden_count"])
    excluded_visible_count = int(catalog["excluded_visible_count"])
    assigned_visible_count = int(catalog["assigned_visible_count"])

    if src_count != hidden_count + excluded_visible_count + assigned_visible_count:
        raise EngineError(
            "EXPRESSION_COVERAGE_INCOMPLETE",
            (
                f"Slide conservation violated: source={src_count} != "
                f"hidden({hidden_count}) + excluded_visible({excluded_visible_count}) + assigned_visible({assigned_visible_count})."
            ),
            {
                "source_slide_count": src_count,
                "hidden_count": hidden_count,
                "excluded_visible_count": excluded_visible_count,
                "assigned_visible_count": assigned_visible_count,
            },
        )

    seen_members: set[str] = set()
    seen_eids: set[str] = set()
    seen_vids: set[str] = set()
    selected_by_mode: dict[str, set[str]] = {}
    for v in catalog.get("selected_variants", []):
        vid = str(v.get("variant_id") or "")
        eid = str(v.get("expression_id") or "")
        if not vid or vid in seen_vids:
            raise EngineError(
                "EXPRESSION_COVERAGE_INCOMPLETE",
                f"Duplicate or empty variant_id in selected_variants: {vid!r}.",
                {"variant_id": vid, "expression_id": eid},
            )
        seen_vids.add(vid)
        selected_by_mode.setdefault(eid, set()).add(vid)

    mode_ids: set[str] = set()
    for mode in catalog.get("expression_modes", []):
        eid = str(mode.get("expression_id") or "")
        if not eid or eid in seen_eids:
            raise EngineError(
                "EXPRESSION_COVERAGE_INCOMPLETE",
                f"Duplicate or empty expression_id in expression_modes: {eid!r}.",
                {"expression_id": eid},
            )
        seen_eids.add(eid)
        mode_ids.add(eid)
        members = mode.get("member_page_ids", [])
        if not members:
            raise EngineError(
                "EXPRESSION_COVERAGE_INCOMPLETE",
                f"Expression mode '{eid}' has zero member pages.",
            )
        for pid in members:
            if pid in seen_members:
                raise EngineError(
                    "EXPRESSION_COVERAGE_INCOMPLETE",
                    f"Page '{pid}' is assigned to multiple expression modes.",
                    {"page_id": pid, "expression_id": eid},
                )
            seen_members.add(pid)
        actual_vids = selected_by_mode.get(eid, set())
        if len(actual_vids) < 1:
            raise EngineError(
                "EXPRESSION_COVERAGE_INCOMPLETE",
                f"Expression mode '{eid}' has no selected representative variant.",
                {"expression_id": eid},
            )
        declared_vids = {str(v) for v in mode.get("selected_variant_ids", [])}
        if declared_vids and declared_vids != actual_vids:
            raise EngineError(
                "EXPRESSION_COVERAGE_INCOMPLETE",
                f"Expression mode '{eid}' selected_variant_ids mismatch against selected_variants.",
                {
                    "expression_id": eid,
                    "declared": sorted(declared_vids),
                    "actual": sorted(actual_vids),
                },
            )

    orphan_eids = sorted(set(selected_by_mode.keys()) - mode_ids)
    if orphan_eids:
        raise EngineError(
            "EXPRESSION_COVERAGE_INCOMPLETE",
            f"selected_variants reference unknown expression_id(s): {orphan_eids}.",
            {"orphan_expression_ids": orphan_eids},
        )

    if len(seen_members) != assigned_visible_count:
        raise EngineError(
            "EXPRESSION_COVERAGE_INCOMPLETE",
            f"Assigned visible count mismatch: {len(seen_members)} != {assigned_visible_count}.",
        )

    return catalog


def build_catalog(
    page_index: dict[str, Any],
    s1_triage: dict[str, Any],
    *,
    alias: str | None = None,
    job_dir: Path | str | None = None,
    assist_config: AssistConfig | None = None,
    assist_tracker: AssistTracker | None = None,
    thumbnails_by_page: Mapping[str, bytes | Path | str] | None = None,
    forbidden_tokens: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Build full S2 expression-mode catalog without global 6-8 page truncation."""
    pages = page_index.get("pages", [])
    pages_by_id = {p["page_id"]: p for p in pages if isinstance(p, dict) and "page_id" in p}
    hidden_pages: list[dict[str, Any]] = []
    excluded_pages: list[dict[str, Any]] = []
    assignable_items: list[tuple[dict[str, Any], dict[str, Any]]] = []

    for page in pages:
        if page.get("hidden", False):
            hidden_pages.append(page)
            excluded_pages.append(
                {
                    "page_id": page["page_id"],
                    "page_number": page["page_number"],
                    "excluded_reason": "hidden_slide",
                }
            )
            continue
        if _is_blank_page(page):
            excluded_pages.append(
                {
                    "page_id": page["page_id"],
                    "page_number": page["page_number"],
                    "excluded_reason": "blank_slide",
                }
            )
            continue
        feat = _extract_expression_features(page)
        assignable_items.append((page, feat))

    clusters: list[list[tuple[dict[str, Any], dict[str, Any]]]] = []
    for page, feat in assignable_items:
        best_cluster_idx: int | None = None
        best_dist = DISTANCE_THRESHOLD + 1.0
        for c_idx, cluster in enumerate(clusters):
            anchor_page, anchor_feat = cluster[0]
            if _is_text_duplicate(anchor_page, anchor_feat, page, feat):
                best_cluster_idx = c_idx
                best_dist = 0.0
                break
            dist = _expression_distance(anchor_page, anchor_feat, page, feat)
            if dist is not None and dist <= DISTANCE_THRESHOLD and dist < best_dist:
                best_dist = dist
                best_cluster_idx = c_idx
        if best_cluster_idx is not None:
            clusters[best_cluster_idx].append((page, feat))
        else:
            clusters.append([(page, feat)])

    expression_modes: list[dict[str, Any]] = []
    selected_variants: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    mode_anchors: list[tuple[str, dict[str, Any], dict[str, Any]]] = []
    seen_expression_ids: set[str] = set()
    node_tracker = assist_tracker if assist_tracker is not None else AssistTracker()
    calls_before = node_tracker.llm_call_count

    for cluster in clusters:
        anchor_page, anchor_feat = cluster[0]
        exp_key = (
            anchor_feat["primary_visual_carrier"],
            anchor_feat["chart_or_table_subtype"],
            anchor_feat["content_region_topology"],
            anchor_feat["role_position_key"],
            anchor_page["geometry_signature"],
        )
        exp_digest = hashlib.sha256(repr(exp_key).encode("utf-8")).hexdigest()[:8]
        expression_id = f"exp_{exp_digest}"
        if expression_id in seen_expression_ids:
            disambig_key = (
                exp_key,
                anchor_page.get("text_signature") or anchor_page.get("page_id") or "",
                sorted(p["page_id"] for p, _ in cluster),
            )
            sub = hashlib.sha256(repr(disambig_key).encode("utf-8")).hexdigest()[:4]
            cand = f"exp_{exp_digest}_{sub}"
            salt = 1
            while cand in seen_expression_ids:
                salt += 1
                sub = hashlib.sha256(f"{repr(disambig_key)}:{salt}".encode("utf-8")).hexdigest()[:4]
                cand = f"exp_{exp_digest}_{sub}"
            expression_id = cand
        seen_expression_ids.add(expression_id)

        variants, alternates = _select_mode_variants(expression_id, cluster)
        if assist_config is not None and "s2" in assist_config.enabled_nodes and len(variants) > 1:
            cand_ids = [v["page_id"] for v in variants]
            bboxes_by_id = {pid: extract_page_text_bboxes(pages_by_id.get(pid)) for pid in cand_ids}
            j_res = judge_candidates(
                alias or "default",
                job_dir,
                expression_id,
                cand_ids,
                thumbnails_by_page,
                assist_config,
                tracker=node_tracker,
                forbidden_tokens=forbidden_tokens,
                text_bboxes_by_id=bboxes_by_id,
            )
            by_pid = {v["page_id"]: v for v in variants}
            reordered: list[dict[str, Any]] = []
            for rank_idx, pid in enumerate(j_res["ordered_ids"], start=1):
                item = dict(by_pid[pid])
                item["variant_rank"] = rank_idx
                reordered.append(item)
            variants = reordered
        selected_variants.extend(variants)

        if len(variants) < MIN_VARIANTS_PER_MODE:
            warnings.append(
                {
                    "code": "VARIANT_SCARCITY",
                    "severity": "info",
                    "expression_id": expression_id,
                    "message": (
                        f"Expression mode '{expression_id}' has only {len(variants)} distinct variant(s) "
                        f"(< {MIN_VARIANTS_PER_MODE}); retained without duplication. Single-variant modes "
                        "are normal in enterprise decks (info only, not an ack item)."
                    ),
                }
            )

        clean_features = {
            k: v for k, v in anchor_feat.items() if not k.startswith("_") and k != "role_position_key"
        }
        expression_modes.append(
            {
                "expression_id": expression_id,
                "layout_instance_id": anchor_page.get("layout_id") or "unassigned",
                "geometry_family_id": f"gf_{anchor_page['geometry_signature'][:8]}",
                "mapped_pattern": anchor_feat["mapped_pattern"],
                "tier": anchor_feat["tier"],
                "member_count": len(cluster),
                "member_page_ids": [p["page_id"] for p, _ in cluster],
                "selected_variant_ids": [v["variant_id"] for v in variants],
                "alternate_page_ids": alternates,
                "expression_features": clean_features,
            }
        )
        mode_anchors.append((expression_id, anchor_page, anchor_feat))

    for i in range(len(mode_anchors)):
        id_a, page_a, feat_a = mode_anchors[i]
        for j in range(i + 1, len(mode_anchors)):
            id_b, page_b, feat_b = mode_anchors[j]
            probe = _expression_distance(page_a, feat_a, page_b, feat_b)
            if probe is not None and DISTANCE_THRESHOLD < probe <= NEAR_DUPLICATE_PROBE_THRESHOLD:
                warnings.append(
                    {
                        "code": "NEAR_DUPLICATE_MODE_SPLIT",
                        "severity": "warning",
                        "expression_ids": [id_a, id_b],
                        "message": (
                            f"Modes '{id_a}' and '{id_b}' share identical hard-split keys with near-identical "
                            f"anchor geometry (distance {probe:.3f} <= {NEAR_DUPLICATE_PROBE_THRESHOLD}); "
                            "review whether they are a missed merge."
                        ),
                    }
                )

    hidden_count = len(hidden_pages)
    excluded_visible_count = len(excluded_pages) - hidden_count
    assigned_visible_count = len(assignable_items)
    source_slide_count = len(pages)
    coverage_ratio = 1.0 if assigned_visible_count == 0 else round(
        sum(len(m["member_page_ids"]) for m in expression_modes) / assigned_visible_count, 6
    )

    catalog: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "triage_path": s1_triage["path"],
        "source_slide_count": source_slide_count,
        "hidden_count": hidden_count,
        "excluded_visible_count": excluded_visible_count,
        "assigned_visible_count": assigned_visible_count,
        "expression_mode_count": len(expression_modes),
        "expression_modes": expression_modes,
        "selected_variant_count": len(selected_variants),
        "selected_variants": selected_variants,
        "excluded_pages": excluded_pages,
        "coverage_ratio": coverage_ratio,
        "warnings": warnings,
        "assist_status": node_tracker.assist_status if (assist_config and "s2" in assist_config.enabled_nodes) else "disabled",
        "llm_call_count": node_tracker.llm_call_count - calls_before,
    }
    validate_document("s2_catalog", catalog, error_code="DISTILL_FAILED")
    return verify_coverage(catalog)
