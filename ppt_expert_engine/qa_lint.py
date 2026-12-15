"""Deterministic Pre-Compile SVG & Post-Compile OOXML QA Gates."""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation

from .errors import EngineError
from .security import atomic_write_json, parse_xml_safe
from .theme_validator import _parse_hex, bt709_luma_255, contrast_ratio
from .vendor import run_ppt_master_script
from .workflow import (
    load_run_state,
    require_confirmed_plan,
    run_dir_for,
    save_run_state,
    verify_contract_integrity,
)

_PLACEHOLDER_RE = re.compile(r"\bTBD\b|\bLorem(?:\s+ipsum)?\b|\{\{[^}]+\}\}", re.IGNORECASE)
_HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]")

_NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
}


def _estimate_text_width_px(text: str, font_size: float) -> float:
    w = 0.0
    for ch in text:
        if _CJK_RE.match(ch):
            w += font_size * 1.0
        elif ch.isspace():
            w += font_size * 0.30
        else:
            w += font_size * 0.56
    return w


def _parse_bounds(raw: str | None) -> tuple[float, float, float, float] | None:
    if not raw:
        return None
    parts = [p.strip() for p in raw.split(",")]
    if len(parts) != 4:
        return None
    try:
        return float(parts[0]), float(parts[1]), float(parts[2]), float(parts[3])
    except ValueError:
        return None


def lint_pre_svgs(
    svg_paths: list[Path],
    contract: dict[str, Any],
    run_vendor_checker: bool = True,
) -> dict[str, Any]:
    """Run deterministic pre-compile checks on SVG files."""
    findings: list[dict[str, Any]] = []
    zones_6 = contract.get("zones_6", {})
    zone_id_map = {
        "zone_nav_bar": "nav_bar",
        "zone_status_badge": "status_badge",
        "zone_title_band": "title_band",
        "zone_subtitle_scope": "subtitle_scope",
        "zone_canvas_body": "canvas_body",
        "zone_footer_source": "footer_source",
    }
    margin_ratio = float(contract.get("typography", {}).get("text_margin_buffer_ratio", 0.12))

    for svg_path in svg_paths:
        page_id = svg_path.parent.name if svg_path.name == "slide.svg" else svg_path.stem
        raw_text = svg_path.read_text(encoding="utf-8")
        try:
            root = parse_xml_safe(raw_text)
        except EngineError as exc:
            findings.append({"page_id": page_id, "rule_id": exc.code, "message": exc.message})
            continue

        # 1. Forbidden <filter> / <mask>
        for elem in root.iter():
            tag = elem.tag.split("}")[-1].lower()
            if tag in {"filter", "mask"}:
                findings.append(
                    {"page_id": page_id, "rule_id": "SVG_FORBIDDEN_EFFECT", "message": f"Forbidden <{tag}> element."}
                )

            # 2. G6 placeholder hygiene
            if tag in {"text", "tspan"}:
                txt = "".join(elem.itertext()).strip()
                if txt and _PLACEHOLDER_RE.search(txt):
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "G6_HYGIENE_PLACEHOLDER",
                            "message": f"Unreplaced placeholder text found: {txt[:60]!r}",
                        }
                    )

            # 3. 6-zone 0-jitter check
            eid = elem.attrib.get("id", "")
            if eid in zone_id_map:
                zkey = zone_id_map[eid]
                expected = zones_6.get(zkey)
                actual = _parse_bounds(elem.attrib.get("data-pptx-bounds"))
                if expected and actual:
                    for idx, dim in enumerate(("x", "y", "w", "h")):
                        if abs(actual[idx] - float(expected[dim])) > 0.5:
                            findings.append(
                                {
                                    "page_id": page_id,
                                    "rule_id": "ZONE_6_JITTER",
                                    "message": f"{eid}.{dim}={actual[idx]} drifts > 0.5px from {expected[dim]}",
                                }
                            )

            # 4. G2 0-baseline check on native chart metadata or annotated SVG chart groups
            if tag == "metadata" and elem.attrib.get("type") == "application/json":
                try:
                    meta = json.loads((elem.text or "").strip())
                    ctype = str(meta.get("chart_type") or meta.get("type") or "").lower()
                    if any(k in ctype for k in ("bar", "column", "area")):
                        axes_val_min = ((meta.get("axes") or {}).get("value") or {}).get("minimum")
                        y_axis_min = (meta.get("y_axis") or {}).get("min")
                        y_min = meta.get("y_min")
                        for cand_min in (y_min, y_axis_min, axes_val_min):
                            if isinstance(cand_min, (int, float)) and not isinstance(cand_min, bool) and cand_min > 0:
                                findings.append(
                                    {
                                        "page_id": page_id,
                                        "rule_id": "G2_ZERO_BASELINE",
                                        "message": f"Chart '{ctype}' truncates zero baseline (min={cand_min}).",
                                    }
                                )
                                break
                except Exception:
                    pass
            if "data-y-min" in elem.attrib:
                try:
                    ymin = float(elem.attrib["data-y-min"])
                    if ymin > 0:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "G2_ZERO_BASELINE",
                                "message": f"SVG chart truncates zero baseline (data-y-min={ymin}).",
                            }
                        )
                except ValueError:
                    pass

            # 5. BT.709 grayscale delta on inline series colors
            if "data-chart-series-colors" in elem.attrib and elem.attrib.get("data-dual-encoded") != "true":
                cols = [c.strip() for c in elem.attrib["data-chart-series-colors"].split(",") if _HEX_RE.match(c.strip())]
                for i in range(len(cols) - 1):
                    d = abs(bt709_luma_255(_parse_hex(cols[i], "s")) - bt709_luma_255(_parse_hex(cols[i + 1], "s")))
                    if d < 12.0:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "GRAYSCALE_FAIL",
                                "message": f"Inline series[{i}] vs [{i+1}] luma delta={d:.1f} < 12 without dual encoding.",
                            }
                        )

        # 6. WCAG contrast & 12% text width headroom inside <g data-pptx-bounds>
        for g in root.iter():
            if g.tag.split("}")[-1].lower() != "g":
                continue
            bounds = _parse_bounds(g.attrib.get("data-pptx-bounds"))
            # Determine background fill for contrast checks (first rect in group or #FFFFFF)
            bg_hex = "#FFFFFF"
            for child in g:
                if child.tag.split("}")[-1].lower() == "rect":
                    f = child.attrib.get("fill", "").strip()
                    if _HEX_RE.match(f):
                        bg_hex = f
                        break
            bg_rgb = _parse_hex(bg_hex, "bg")

            for t in g.iter():
                if t.tag.split("}")[-1].lower() != "text":
                    continue
                txt = "".join(t.itertext()).strip()
                if not txt:
                    continue
                fsize = float(t.attrib.get("font-size", "16") or 16)
                is_bold = str(t.attrib.get("font-weight", "")).lower() in {"bold", "700", "800", "900"}
                fill = t.attrib.get("fill", "").strip()
                if _HEX_RE.match(fill):
                    cr = contrast_ratio(_parse_hex(fill, "text"), bg_rgb)
                    is_large = fsize >= 24.0 or (is_bold and fsize >= 18.66)
                    req = 3.0 if is_large else 4.5
                    if cr < req:
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "WCAG_CONTRAST_FAIL",
                                "message": f"Text {txt[:25]!r} contrast {cr:.2f}:1 < {req}:1 against {bg_hex}.",
                            }
                        )
                if bounds is not None and "x" in t.attrib:
                    try:
                        tx = float(t.attrib["x"])
                        est_w = _estimate_text_width_px(txt, fsize) * (1.0 + margin_ratio)
                        bound_right = bounds[0] + bounds[2]
                        if tx + est_w > bound_right:
                            findings.append(
                                {
                                    "page_id": page_id,
                                    "rule_id": "TEXT_HEADROOM_OVERFLOW",
                                    "message": f"Text {txt[:25]!r} with {int(margin_ratio*100)}% buffer ({tx+est_w:.1f}px) exceeds bound {bound_right:.1f}px.",
                                }
                            )
                    except ValueError:
                        pass

    if run_vendor_checker and svg_paths:
        for sp in svg_paths:
            proc = run_ppt_master_script(
                "svg_quality_checker.py",
                [str(sp), "--canonical-authoring", "--stage", "final", "--json"],
                cwd=sp.parent,
                check_attribution=False,
            )
            if proc.returncode != 0:
                findings.append(
                    {
                        "page_id": sp.parent.name if sp.name == "slide.svg" else sp.stem,
                        "rule_id": "PPT_MASTER_SVG_CHECK",
                        "message": proc.stdout.strip()[-300:] or proc.stderr.strip()[-300:],
                    }
                )

    return {"ok": len(findings) == 0, "stage": "pre", "findings": findings}


def lint_post_pptx(pptx_path: Path, expected_slide_count: int | None = None) -> dict[str, Any]:
    """Run deterministic post-compile OOXML + pptx_delivery_check.py checks."""
    if not pptx_path.exists():
        raise EngineError("POST_GATE_FAILED", f"PPTX not found: {pptx_path}")
    findings: list[dict[str, Any]] = []

    # 1. Wrap ppt-master pptx_delivery_check.py
    dc_proc = run_ppt_master_script(
        "pptx_delivery_check.py",
        [str(pptx_path)],
        cwd=pptx_path.parent,
        check_attribution=False,
    )
    if dc_proc.returncode != 0:
        findings.append(
            {
                "page_id": "deck",
                "rule_id": "POST_DELIVERY_CHECK_FAIL",
                "message": dc_proc.stdout.strip()[-300:] or dc_proc.stderr.strip()[-300:],
            }
        )
    else:
        try:
            dc_json = json.loads(dc_proc.stdout)
        except Exception as exc:
            findings.append(
                {
                    "page_id": "deck",
                    "rule_id": "POST_DELIVERY_CHECK_FAIL",
                    "message": f"pptx_delivery_check.py returned non-JSON output: {exc}",
                }
            )
        else:
            for adv in dc_json.get("advisories", []):
                if adv.get("category") == "external_media" or "external_media" in str(adv):
                    findings.append(
                        {
                            "page_id": "deck",
                            "rule_id": "POST_EXTERNAL_MEDIA_FORBIDDEN",
                            "message": str(adv),
                        }
                    )

    prs = Presentation(str(pptx_path))
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    if expected_slide_count is not None and len(prs.slides) != expected_slide_count:
        findings.append(
            {
                "page_id": "deck",
                "rule_id": "SLIDE_COUNT_MISMATCH",
                "message": f"Expected {expected_slide_count} slides, got {len(prs.slides)}.",
            }
        )

    with zipfile.ZipFile(pptx_path, "r") as zf:
        rels_names = sorted(n for n in zf.namelist() if n.endswith(".rels"))
        for rname in rels_names:
            rroot = parse_xml_safe(zf.read(rname))
            for rel in rroot:
                if rel.attrib.get("TargetMode", "").lower() == "external":
                    rtype = rel.attrib.get("Type", "").lower()
                    if any(k in rtype for k in ("image", "media", "video", "audio")):
                        findings.append(
                            {
                                "page_id": Path(rname).stem,
                                "rule_id": "POST_EXTERNAL_MEDIA_FORBIDDEN",
                                "message": f"External media relationship forbidden in {rname}: {rel.attrib.get('Target', '')}",
                            }
                        )

        slide_names = sorted(n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n))
        chart_names = sorted(n for n in zf.namelist() if re.match(r"^ppt/charts/chart\d+\.xml$", n))

        for sname in slide_names:
            root = parse_xml_safe(zf.read(sname))
            page_id = Path(sname).stem

            # Check <a:rPr> in runs (covers shapes and <a:tbl> cells)
            for r in root.findall(".//a:r", _NS):
                rpr = r.find("a:rPr", _NS)
                if rpr is None or rpr.find("a:latin", _NS) is None or rpr.find("a:ea", _NS) is None:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "OOXML_MISSING_FONT_TAG",
                            "message": f"Text run in {sname} missing explicit <a:latin> or <a:ea>.",
                        }
                    )

            # Check normAutofit outside <a14:m> formula containers
            for nf in root.findall(".//a:normAutofit", _NS):
                # Walk ancestors via parent map
                parent_map = {c: p for p in root.iter() for c in p}
                cur = nf
                in_formula = False
                while cur in parent_map:
                    cur = parent_map[cur]
                    if cur.tag.endswith("}m") or "drawing/2010/main" in cur.tag:
                        in_formula = True
                        break
                if not in_formula:
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "OOXML_NORMAUTOFIT_FORBIDDEN",
                            "message": f"Forbidden <a:normAutofit> outside <a14:m> in {sname}.",
                        }
                    )

            # Check table <a:gridCol> widths
            for tbl in root.findall(".//a:tbl", _NS):
                cols = tbl.findall("./a:tblGrid/a:gridCol", _NS)
                if not cols or any(int(c.attrib.get("w", "0")) <= 0 for c in cols):
                    findings.append(
                        {
                            "page_id": page_id,
                            "rule_id": "OOXML_TABLE_COL_WIDTH_MISSING",
                            "message": f"Table missing explicit positive <a:gridCol w='...'> in {sname}.",
                        }
                    )

            # Check top-level <p:spTree>/<p:sp> bounds (exclude <p:grpSp> child coordinates)
            sp_tree = root.find("./p:cSld/p:spTree", _NS)
            if sp_tree is not None:
                for sp in sp_tree.findall("./p:sp", _NS):
                    xfrm = sp.find("./p:spPr/a:xfrm", _NS)
                    if xfrm is None:
                        continue
                    off = xfrm.find("a:off", _NS)
                    ext = xfrm.find("a:ext", _NS)
                    if off is None or ext is None:
                        continue
                    x, y = int(off.attrib.get("x", "0")), int(off.attrib.get("y", "0"))
                    cx, cy = int(ext.attrib.get("cx", "0")), int(ext.attrib.get("cy", "0"))
                    tol = 12700  # 1pt tolerance
                    if x < -tol or y < -tol or (x + cx) > (slide_w + tol) or (y + cy) > (slide_h + tol):
                        findings.append(
                            {
                                "page_id": page_id,
                                "rule_id": "OOXML_SHAPE_OUT_OF_BOUNDS",
                                "message": f"Shape out of slide bounds in {sname}: ({x},{y},{cx},{cy}).",
                            }
                        )

        for cname in chart_names:
            croot = parse_xml_safe(zf.read(cname))
            for rpr in croot.findall(".//a:defRPr", _NS) + croot.findall(".//a:rPr", _NS):
                if rpr.find("a:latin", _NS) is None or rpr.find("a:ea", _NS) is None:
                    findings.append(
                        {
                            "page_id": Path(cname).stem,
                            "rule_id": "OOXML_MISSING_FONT_TAG",
                            "message": f"Chart text properties in {cname} missing <a:latin> or <a:ea>.",
                        }
                    )

    return {"ok": len(findings) == 0, "stage": "post", "findings": findings}


def run_qa_gate(workspace_root: str | Path, run_id: str) -> dict[str, Any]:
    """Run full deterministic pre + post QA gate on a run and persist qa_report.json."""
    rdir = run_dir_for(workspace_root, run_id)
    state = load_run_state(rdir)
    contract = verify_contract_integrity(rdir)
    plan_doc = require_confirmed_plan(rdir)

    slides = sorted(plan_doc.get("slides", []), key=lambda s: int(s.get("seq", 0)))
    svg_paths = [rdir / "pages" / s["slide_id"] / "slide.svg" for s in slides]
    pre_res = lint_pre_svgs(svg_paths, contract, run_vendor_checker=True)

    pptx_path = Path(state.get("export_pptx", rdir / "exports" / f"{run_id}.pptx"))
    post_res = lint_post_pptx(pptx_path, expected_slide_count=len(slides))

    all_findings = pre_res["findings"] + post_res["findings"]
    status = "PASS" if len(all_findings) == 0 else "BLOCK"
    report = {
        "schema_version": "1.0",
        "run_id": run_id,
        "contract_sha256": contract["contract_sha256"],
        "round": state.get("rework_round", 0),
        "status": status,
        "pre_gate": pre_res,
        "post_gate": post_res,
        "findings": all_findings,
    }
    atomic_write_json(rdir / "qa_report.json", report)
    state["stage"] = "ready" if status == "PASS" else "qa_blocked"
    save_run_state(rdir, state)
    if status != "PASS":
        raise EngineError("QA_GATE_BLOCKED", f"QA gate blocked with {len(all_findings)} finding(s).", report)
    return {"ok": True, **report}
