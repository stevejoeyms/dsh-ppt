"""No-op patch detection and render-diff rework evidence verification."""

from __future__ import annotations

import json
import re
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .errors import EngineError
from .security import atomic_write_json, resolve_contained_path

_ROUNDTRIP_SLIDE_RE = re.compile(r"^slide_(\d+)(?:\.svg)?$", re.IGNORECASE)


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def normalize_patched_slide_ids(raw_slides: Any, ordered_slide_ids: list[str]) -> set[str]:
    """Normalize patched_slides entries (including roundtrip slide_02.svg / slide_02) to plan page_ids."""
    if not isinstance(raw_slides, list):
        return set()
    normalized: set[str] = set()
    for entry in raw_slides:
        val = str(entry or "").strip()
        if not val:
            continue
        m = _ROUNDTRIP_SLIDE_RE.match(val)
        if m:
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(ordered_slide_ids):
                normalized.add(ordered_slide_ids[idx])
            elif idx >= 0:
                normalized.add(f"p{idx + 1:02d}")
        else:
            normalized.add(val)
    return normalized


def _xml_c14n_bytes(svg_bytes: bytes) -> bytes | None:
    """Return canonicalized XML bytes (C14N, comments stripped) or None if unparseable."""
    try:
        text = svg_bytes.decode("utf-8")
        return ET.canonicalize(text, with_comments=False).encode("utf-8")
    except Exception:
        return None


def check_no_op_svg_patches(
    target_items: list[tuple[str, Path, bytes]],
) -> None:
    """Reject duplicate slide targets or byte/C14N-identical SVG patches before snapshot/rework_round.

    Args:
        target_items: list of (slide_label, current_svg_path, incoming_svg_bytes)
    """
    seen: set[str] = set()
    duplicates: list[str] = []
    unchanged_slides: list[str] = []

    for label, current_path, incoming_bytes in target_items:
        if label in seen:
            duplicates.append(label)
            continue
        seen.add(label)
        if current_path.is_file():
            current_bytes = current_path.read_bytes()
            if current_bytes == incoming_bytes:
                unchanged_slides.append(label)
                continue
            curr_c14n = _xml_c14n_bytes(current_bytes)
            inc_c14n = _xml_c14n_bytes(incoming_bytes)
            if curr_c14n is not None and inc_c14n is not None and curr_c14n == inc_c14n:
                unchanged_slides.append(label)

    if duplicates:
        raise EngineError(
            "NO_OP_PATCH",
            f"Duplicate target slide(s) in patch request: {sorted(set(duplicates))}.",
            {"duplicate_slides": sorted(set(duplicates))},
        )
    if unchanged_slides:
        raise EngineError(
            "NO_OP_PATCH",
            f"Target slide(s) are byte-identical or XML-C14N-identical to current SVG: {unchanged_slides}.",
            {"unchanged_slides": unchanged_slides},
        )


def _load_json_dict(path: Path, code: str, label: str) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise EngineError(code, f"Corrupt or unreadable {label}: {exc}") from exc
    if not isinstance(data, dict):
        raise EngineError(code, f"{label} must be a JSON object.")
    return data


def find_prior_render_report(
    rdir: Path,
    *,
    current_render_id: str,
) -> dict[str, Any] | None:
    """Return the most recent prior RENDERED report in .review/renders/, if any."""
    renders_dir = rdir / ".review" / "renders"
    if not renders_dir.is_dir():
        return None
    candidates: list[tuple[str, dict[str, Any]]] = []
    for rfile in sorted(renders_dir.glob("*/render_report.json")):
        try:
            rep = _load_json_dict(rfile, "INVALID_RENDER_REPORT", rfile.name)
        except EngineError:
            continue
        if rep.get("render_id") == current_render_id:
            continue
        if rep.get("status") != "RENDERED":
            continue
        candidates.append((str(rep.get("rendered_at") or ""), rep))
    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0])
    return candidates[-1][1]


def load_active_patch_receipts_since(
    rdir: Path,
    *,
    since_revision: int,
) -> list[dict[str, Any]]:
    """Return non-rolled-back patch receipts with new_revision > since_revision."""
    patches_dir = rdir / ".review" / "patches"
    if not patches_dir.is_dir():
        return []
    receipts: list[dict[str, Any]] = []
    for rfile in sorted(patches_dir.glob("*/receipt.json")):
        rec = _load_json_dict(rfile, "INVALID_PATCH_SNAPSHOT", rfile.name)
        if rec.get("rolled_back") is True:
            continue
        if int(rec.get("new_revision", 0)) > since_revision:
            receipts.append(rec)
    return receipts


def build_and_write_rework_receipt(
    rdir: Path,
    out_dir: Path,
    curr_report: dict[str, Any],
    ordered_slide_ids: list[str],
    diff_fn: Any,
) -> tuple[Path, dict[str, Any]] | None:
    """Generate rework_receipt.json when a prior render and active patch receipt exist."""
    prev_report = find_prior_render_report(rdir, current_render_id=str(curr_report.get("render_id") or ""))
    if prev_report is None:
        return None

    prev_rev = int(prev_report.get("revision", 0))
    active_receipts = load_active_patch_receipts_since(rdir, since_revision=prev_rev)
    if not active_receipts:
        return None

    target_pages_set: set[str] = set()
    patch_ids: list[str] = []
    for rec in active_receipts:
        if rec.get("patch_id"):
            patch_ids.append(str(rec["patch_id"]))
        target_pages_set.update(normalize_patched_slide_ids(rec.get("patched_slides"), ordered_slide_ids))

    diff = diff_fn(prev_report, curr_report)
    changed_pages: list[str] = list(diff.get("changed_pages", []))
    unchanged_pages: list[str] = list(diff.get("unchanged_pages", []))
    added_pages: list[str] = list(diff.get("added_pages", []))
    removed_pages: list[str] = list(diff.get("removed_pages", []))

    unexpected_non_target_changes = sorted(
        {p for p in changed_pages if p not in target_pages_set}
        | {p for p in removed_pages if p not in target_pages_set}
    )
    target_pages = sorted(target_pages_set)
    missing_target_changes = [p for p in target_pages if p not in changed_pages]

    if unexpected_non_target_changes:
        status = "DIFF_MISMATCH"
    elif not changed_pages or missing_target_changes:
        status = "NO_VISUAL_CHANGE"
    else:
        status = "PASS"

    receipt = {
        "schema_version": "1.0",
        "run_id": curr_report.get("run_id"),
        "render_id": curr_report.get("render_id"),
        "prev_render_id": prev_report.get("render_id"),
        "prev_revision": prev_rev,
        "curr_revision": curr_report.get("revision"),
        "patch_ids": patch_ids,
        "target_pages": target_pages,
        "changed_pages": changed_pages,
        "unchanged_pages": unchanged_pages,
        "added_pages": added_pages,
        "removed_pages": removed_pages,
        "missing_target_changes": missing_target_changes,
        "unexpected_non_target_changes": unexpected_non_target_changes,
        "status": status,
        "created_at": _utc_now(),
    }
    receipt_path = out_dir / "rework_receipt.json"
    atomic_write_json(receipt_path, receipt)
    return receipt_path, receipt


def find_render_page_by_png_sha256(
    rdir: Path,
    page_id: str,
    png_sha256: str,
) -> tuple[dict[str, Any], dict[str, Any]] | None:
    """Locate a historical RENDERED report and page entry matching (page_id, png_sha256)."""
    renders_dir = rdir / ".review" / "renders"
    if not renders_dir.is_dir():
        return None
    target_sha = png_sha256.strip().lower()
    for rfile in sorted(renders_dir.glob("*/render_report.json")):
        try:
            rep = _load_json_dict(rfile, "INVALID_RENDER_REPORT", rfile.name)
        except EngineError:
            continue
        if rep.get("status") != "RENDERED":
            continue
        for page in rep.get("pages", []):
            if not isinstance(page, dict):
                continue
            if str(page.get("page_id") or "") == page_id and str(page.get("png_sha256") or "").lower() == target_sha:
                return rep, page
    return None


def verify_review_rework_evidence(
    rdir: Path,
    render_rep: dict[str, Any],
    norm_findings: list[dict[str, Any]],
    *,
    overall_verdict: str | None = None,
    diff_fn: Any = None,
) -> None:
    """In strict review, verify resolved visual findings against evidence_png_sha256 and rework_receipt."""
    resolved_visual = [
        nf
        for nf in norm_findings
        if not nf.get("carried_forward") and nf.get("status") == "resolved" and nf.get("page_id") != "deck"
    ]

    curr_pages = {
        str(p["page_id"]): p
        for p in render_rep.get("pages", [])
        if isinstance(p, dict) and p.get("page_id")
    }

    # AC-41 / AC-37: Anchor resolved verification directly on each finding's evidence_png_sha256.
    for nf in resolved_visual:
        ev_sha_raw = nf.get("evidence_png_sha256")
        if not ev_sha_raw:
            continue
        pid = str(nf.get("page_id") or "")
        ev_sha = str(ev_sha_raw).strip().lower()
        curr_page = curr_pages.get(pid)
        if curr_page is None:
            raise EngineError(
                "REVIEW_EVIDENCE_INVALID",
                f"Resolved finding '{nf.get('finding_id')}' targets page '{pid}' missing from current render_report.",
                {"finding_id": nf.get("finding_id"), "page_id": pid},
            )
        curr_sha = str(curr_page.get("png_sha256") or "").strip().lower()
        if not curr_sha or curr_sha == ev_sha:
            raise EngineError(
                "REVIEW_EVIDENCE_INVALID",
                f"Resolved finding '{nf.get('finding_id')}' on page '{pid}' has unchanged png_sha256 == evidence_png_sha256.",
                {"finding_id": nf.get("finding_id"), "page_id": pid, "evidence_png_sha256": ev_sha, "current_png_sha256": curr_sha},
            )

        prior = find_render_page_by_png_sha256(rdir, pid, ev_sha)
        if prior is not None:
            prev_rep, prev_page = prior
            prev_backend = prev_rep.get("backend_id")
            curr_backend = render_rep.get("backend_id")
            prev_dpi = prev_rep.get("dpi")
            curr_dpi = render_rep.get("dpi")
            if (prev_backend and curr_backend and prev_backend != curr_backend) or (
                prev_dpi is not None and curr_dpi is not None and prev_dpi != curr_dpi
            ):
                raise EngineError(
                    "REVIEW_EVIDENCE_INVALID",
                    f"INCOMPARABLE renderers/dpi for finding '{nf.get('finding_id')}': "
                    f"({prev_backend}, dpi={prev_dpi}) vs ({curr_backend}, dpi={curr_dpi}).",
                    {
                        "status": "INCOMPARABLE",
                        "finding_id": nf.get("finding_id"),
                        "page_id": pid,
                        "prev_backend_id": prev_backend,
                        "curr_backend_id": curr_backend,
                        "prev_dpi": prev_dpi,
                        "curr_dpi": curr_dpi,
                    },
                )
            if diff_fn is not None:
                diff = diff_fn({"pages": [prev_page]}, {"pages": [curr_page]})
                if pid not in (diff.get("changed_pages") or []):
                    raise EngineError(
                        "REVIEW_EVIDENCE_INVALID",
                        f"Resolved finding '{nf.get('finding_id')}' on page '{pid}' has NO_VISUAL_CHANGE vs evidence_png_sha256.",
                        {"status": "NO_VISUAL_CHANGE", "finding_id": nf.get("finding_id"), "page_id": pid},
                    )

    receipt_raw = render_rep.get("rework_receipt_path")
    receipt_doc: dict[str, Any] | None = None
    if receipt_raw:
        receipt_path = resolve_contained_path(str(receipt_raw), [rdir])
        if not receipt_path.is_file():
            raise EngineError(
                "REVIEW_EVIDENCE_INVALID",
                f"Referenced rework_receipt.json does not exist: {receipt_raw}",
            )
        receipt_doc = _load_json_dict(receipt_path, "REVIEW_EVIDENCE_INVALID", "rework_receipt.json")
    elif isinstance(render_rep.get("rework_receipt"), dict):
        receipt_doc = render_rep["rework_receipt"]

    if receipt_doc is None:
        return

    if not resolved_visual and overall_verdict != "PASS":
        return

    unexpected = receipt_doc.get("unexpected_non_target_changes") or []
    if unexpected:
        raise EngineError(
            "REVIEW_EVIDENCE_INVALID",
            f"rework_receipt.json recorded unexpected non-target page changes: {unexpected}.",
            {"unexpected_non_target_changes": unexpected, "status": receipt_doc.get("status")},
        )

    status = receipt_doc.get("status")
    if status != "PASS":
        raise EngineError(
            "REVIEW_EVIDENCE_INVALID",
            f"rework_receipt.json status is {status!r}; cannot mark visual findings resolved.",
            {"status": status, "changed_pages": receipt_doc.get("changed_pages", [])},
        )

    changed_pages = set(str(p) for p in (receipt_doc.get("changed_pages") or []))
    for nf in resolved_visual:
        pid = str(nf.get("page_id") or "")
        if pid not in changed_pages:
            raise EngineError(
                "REVIEW_EVIDENCE_INVALID",
                f"Resolved finding '{nf.get('finding_id')}' targets page '{pid}' which is not in rework_receipt changed_pages.",
                {"finding_id": nf.get("finding_id"), "page_id": pid, "changed_pages": sorted(changed_pages)},
            )
