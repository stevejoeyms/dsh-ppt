"""Template health report (distill_report.json) and single-image collage (template_health.png)."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont

from .attestation import generate_review_token, token_sha256
from .security import atomic_write_json


def _safe_hex_tuple(hex_color: str, fallback: tuple[int, int, int] = (203, 213, 225)) -> tuple[int, int, int]:
    try:
        h = str(hex_color).strip().lstrip("#")
        if len(h) == 6:
            return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except Exception:
        pass
    return fallback


def _try_render_representative_pngs(
    src_path: Path | None,
    representative_pages: list[dict[str, Any]],
) -> dict[int, Image.Image]:
    """Best-effort LibreOffice rendering of representative pages; returns {page_number: Image}."""
    if src_path is None or not representative_pages:
        return {}
    if os.environ.get("PPT_EXPERT_SKIP_HEALTH_RENDER", "").strip() == "1":
        return {}
    try:
        from .render_preview import LibreOfficeRenderer

        renderer = LibreOfficeRenderer()
        if renderer.probe() is None:
            return {}
        with tempfile.TemporaryDirectory(prefix="health_ren_") as tmp_dir:
            pngs = renderer.render(src_path, Path(tmp_dir), dpi=96, timeout_sec=45)
            out: dict[int, Image.Image] = {}
            for rep in representative_pages:
                idx = int(rep.get("slide_index", -1))
                pnum = int(rep.get("page_number", idx + 1))
                if 0 <= idx < len(pngs) and pngs[idx].is_file():
                    with Image.open(pngs[idx]) as im:
                        out[pnum] = im.convert("RGB")
            return out
    except Exception:
        return {}


def _render_collage_png(
    out_path: Path,
    *,
    alias: str,
    v5_revision: str,
    source_slide_count: int,
    clean_template_slide_count: int,
    layout_instance_count: int,
    geometry_family_count: int,
    representative_pages: list[dict[str, Any]],
    geometry_families: list[dict[str, Any]],
    observed_colors: list[dict[str, Any]],
    font_downgrades: list[dict[str, Any]],
    warnings: list[dict[str, str]],
    rendered_thumbs: dict[int, Image.Image],
    review_token: str,
) -> None:
    """Render a deterministic 1600x900 template_health.png collage via Pillow."""
    W, H = 1600, 900
    img = Image.new("RGB", (W, H), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()

    # Header bar
    draw.rectangle([0, 0, W, 64], fill=(15, 23, 42))
    header_line1 = (
        f"TEMPLATE HEALTH | alias={alias} | rev={v5_revision} | "
        f"src_pages={source_slide_count} | shell_slides={clean_template_slide_count} | "
        f"families={geometry_family_count} | rep={len(representative_pages)}"
    )
    header_line2 = (
        f"layout_instances={layout_instance_count} | thumbs={len(rendered_thumbs)}/{len(representative_pages)} | "
        f"warnings={len(warnings)} | review_token={review_token}"
    )
    draw.text((24, 14), header_line1, fill=(248, 250, 252), font=font)
    draw.text((24, 36), header_line2, fill=(148, 163, 184), font=font)

    fam_by_id = {f["family_id"]: f for f in geometry_families if "family_id" in f}

    # Left area: 3x2 grid of up to 6 representative pages
    grid_x, grid_y = 24, 84
    tile_w, tile_h = 340, 210
    gap_x, gap_y = 18, 20

    tiles_to_draw = representative_pages[:6]
    if not tiles_to_draw:
        draw.rectangle([grid_x, grid_y, grid_x + tile_w * 2, grid_y + tile_h], fill=(255, 255, 255), outline=(203, 213, 225))
        draw.text((grid_x + 20, grid_y + 90), "No sample slides in source PPTX (master-only template).", fill=(71, 85, 105), font=font)
    else:
        for i, rep in enumerate(tiles_to_draw):
            col = i % 3
            row = i // 3
            tx = grid_x + col * (tile_w + gap_x)
            ty = grid_y + row * (tile_h + gap_y)
            draw.rectangle([tx, ty, tx + tile_w, ty + tile_h], fill=(255, 255, 255), outline=(148, 163, 184), width=2)

            pnum = int(rep.get("page_number", i + 1))
            thumb = rendered_thumbs.get(pnum)
            if thumb is not None:
                resized = thumb.resize((tile_w - 4, tile_h - 44))
                img.paste(resized, (tx + 2, ty + 2))
            else:
                # Vector summary tile showing placeholder boxes from geometry family
                fam = fam_by_id.get(rep.get("geometry_family_id", ""), {})
                qboxes = fam.get("placeholder_boxes") or []
                inner_x, inner_y = tx + 10, ty + 10
                inner_w, inner_h = tile_w - 20, tile_h - 54
                draw.rectangle([inner_x, inner_y, inner_x + inner_w, inner_y + inner_h], fill=(241, 245, 249), outline=(203, 213, 225))
                for qb in qboxes[:8]:
                    if len(qb) == 4:
                        bx = inner_x + int((qb[0] / 122.0) * inner_w)
                        by = inner_y + int((qb[1] / 69.0) * inner_h)
                        bw = max(8, int((qb[2] / 122.0) * inner_w))
                        bh = max(8, int((qb[3] / 69.0) * inner_h))
                        bx2 = min(inner_x + inner_w - 2, bx + bw)
                        by2 = min(inner_y + inner_h - 2, by + bh)
                        draw.rectangle([bx, by, bx2, by2], outline=(59, 130, 246), fill=(219, 234, 254))

            caption = f"P{pnum} | {str(rep.get('layout_name', ''))[:24]} | {rep.get('selection_reason', '')[:22]}"
            draw.rectangle([tx, ty + tile_h - 38, tx + tile_w, ty + tile_h], fill=(241, 245, 249))
            draw.text((tx + 8, ty + tile_h - 26), caption, fill=(30, 41, 59), font=font)

    # Right sidebar: Palette swatches + Font downgrades + Warnings
    sb_x = 1110
    sb_w = W - sb_x - 24
    draw.rectangle([sb_x, 84, sb_x + sb_w, H - 24], fill=(255, 255, 255), outline=(203, 213, 225), width=2)

    cy = 100
    draw.text((sb_x + 16, cy), "OBSERVED PALETTE (Top 8)", fill=(15, 23, 42), font=font)
    cy += 24
    for col_item in observed_colors[:8]:
        hx = str(col_item.get("hex", "#CCCCCC"))
        rgb = _safe_hex_tuple(hx)
        draw.rectangle([sb_x + 16, cy, sb_x + 48, cy + 20], fill=rgb, outline=(100, 116, 139))
        label = f"{hx}  cnt={col_item.get('count', 0)}  wt={col_item.get('area_weight', 0)}"
        draw.text((sb_x + 58, cy + 4), label[:46], fill=(51, 65, 85), font=font)
        cy += 28

    cy += 16
    draw.line([sb_x + 16, cy, sb_x + sb_w - 16, cy], fill=(226, 232, 240))
    cy += 14
    draw.text((sb_x + 16, cy), f"FONT DOWNGRADES ({len(font_downgrades)})", fill=(15, 23, 42), font=font)
    cy += 22
    if not font_downgrades:
        draw.text((sb_x + 16, cy), "None (all fonts in safe stack)", fill=(22, 163, 74), font=font)
        cy += 20
    else:
        for fd in font_downgrades[:6]:
            txt = f"- {fd.get('source_font')} -> {fd.get('fallback_latin')} / {fd.get('fallback_ea_win')}"
            draw.text((sb_x + 16, cy), txt[:48], fill=(180, 83, 9), font=font)
            cy += 20

    cy += 16
    draw.line([sb_x + 16, cy, sb_x + sb_w - 16, cy], fill=(226, 232, 240))
    cy += 14
    draw.text((sb_x + 16, cy), f"WARNINGS ({len(warnings)})", fill=(15, 23, 42), font=font)
    cy += 22
    if not warnings:
        draw.text((sb_x + 16, cy), "None", fill=(22, 163, 74), font=font)
    else:
        for w in warnings[:8]:
            msg = f"[{w.get('code', 'WARN')}] {w.get('message', '')}"
            draw.text((sb_x + 16, cy), msg[:50], fill=(185, 28, 28), font=font)
            cy += 20

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.parent / f".{out_path.name}.tmp.{os.getpid()}.png"
    try:
        img.save(str(tmp_path), format="PNG")
        os.replace(tmp_path, out_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def generate_template_health(
    *,
    staging_dir: Path,
    alias: str,
    v5_revision: str,
    layout_instance_count: int,
    geometry_family_count: int,
    representative_pages: list[dict[str, Any]],
    geometry_families: list[dict[str, Any]],
    observed_colors: list[dict[str, Any]],
    font_downgrades: list[dict[str, Any]],
    wcag_report: dict[str, Any],
    budget_warnings: list[dict[str, str]],
    source_slide_count: int | None = None,
    clean_template_slide_count: int = 0,
    sample_page_count: int | None = None,
    src_path: Path | None = None,
) -> dict[str, Any]:
    """Generate distill_report.json and template_health.png inside staging_dir."""
    src_slides = source_slide_count if source_slide_count is not None else int(sample_page_count or 0)
    review_token = generate_review_token()
    review_token_hash = token_sha256(review_token)
    render_skipped = os.environ.get("PPT_EXPERT_SKIP_HEALTH_RENDER", "").strip() == "1"

    all_warnings = [*budget_warnings, *(wcag_report.get("warnings") or [])]
    for fd in font_downgrades:
        all_warnings.append(
            {
                "code": "FONT_DOWNGRADE",
                "message": f"{fd.get('source_font')} -> {fd.get('fallback_latin')} ({fd.get('reason')})",
            }
        )

    health_image_path = staging_dir / "template_health.png"
    rendered_thumbs = _try_render_representative_pngs(src_path, representative_pages)
    thumbnails_rendered = len(rendered_thumbs)
    _render_collage_png(
        health_image_path,
        alias=alias,
        v5_revision=v5_revision,
        source_slide_count=src_slides,
        clean_template_slide_count=clean_template_slide_count,
        layout_instance_count=layout_instance_count,
        geometry_family_count=geometry_family_count,
        representative_pages=representative_pages,
        geometry_families=geometry_families,
        observed_colors=observed_colors,
        font_downgrades=font_downgrades,
        warnings=all_warnings,
        rendered_thumbs=rendered_thumbs,
        review_token=review_token,
    )

    report = {
        "schema_version": "1.0",
        "alias": alias,
        "v5_revision": v5_revision,
        "source_slide_count": src_slides,
        "clean_template_slide_count": clean_template_slide_count,
        "layout_instance_count": layout_instance_count,
        "geometry_family_count": geometry_family_count,
        "representative_page_count": len(representative_pages),
        "thumbnails_rendered": thumbnails_rendered,
        "render_skipped_for_test": render_skipped,
        "representative_pages": representative_pages,
        "observed_colors": observed_colors,
        "wcag_report": wcag_report,
        "font_downgrades": font_downgrades,
        "warnings": all_warnings,
        "review_token_sha256": review_token_hash,
        "health_image": "template_health.png",
    }
    report_path = staging_dir / "distill_report.json"
    atomic_write_json(report_path, report)
    return {
        "report": report,
        "report_path": report_path,
        "health_image_path": health_image_path,
        "review_token_sha256": review_token_hash,
        "thumbnails_rendered": thumbnails_rendered,
    }


def render_v6_template_health(
    rendered_pngs: list[Path | str] | dict[str, Path | str],
    report_summary: dict[str, Any],
    out_png: Path | str,
    review_token: str | None = None,
) -> Path:
    """Render V6 single-image health summary PNG strictly from pre-rendered PNGs and structured summary."""
    out_path = Path(out_png)
    W, H = 1600, 900
    img = Image.new("RGB", (W, H), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()

    alias = str(report_summary.get("alias", "unknown"))
    entry = str(report_summary.get("entry", "case-deck"))
    triage_path = str(report_summary.get("triage_path", ""))
    analysis_only = bool(report_summary.get("analysis_only", True))
    mode_count = int(report_summary.get("expression_mode_count", 0))
    variant_count = int(report_summary.get("selected_variant_count", 0))
    src_slides = int(report_summary.get("source_slide_count", 0))
    coverage_ratio = report_summary.get("coverage_ratio", 0.0)
    gate = report_summary.get("gate") or {}
    gate_status = str(gate.get("status", "green")).upper()
    warnings = list(report_summary.get("warnings") or [])

    gate_colors = {
        "GREEN": (22, 163, 74),
        "YELLOW": (202, 138, 4),
        "RED": (220, 38, 38),
    }
    badge_color = gate_colors.get(gate_status, (100, 116, 139))

    # Header bar
    draw.rectangle([0, 0, W, 68], fill=(15, 23, 42))
    token_part = f" | review_token={review_token}" if review_token else ""
    mode_tag = "ANALYSIS ONLY" if analysis_only else "PROD"
    h1 = (
        f"V6 TEMPLATE HEALTH [{mode_tag}] | alias={alias} | entry={entry} | path={triage_path} | "
        f"src_slides={src_slides} | modes={mode_count} | variants={variant_count}"
    )
    h2 = f"coverage={coverage_ratio} | gate={gate_status} | warnings={len(warnings)}{token_part}"
    draw.text((24, 14), h1, fill=(248, 250, 252), font=font)
    draw.text((24, 38), h2, fill=(148, 163, 184), font=font)
    draw.rectangle([W - 150, 14, W - 24, 54], fill=badge_color)
    draw.text((W - 134, 28), f"GATE: {gate_status}", fill=(255, 255, 255), font=font)

    # Normalize pre-rendered PNG inputs (never open .pptx)
    if isinstance(rendered_pngs, dict):
        png_items: list[tuple[str, Path]] = [(str(k), Path(v)) for k, v in rendered_pngs.items()]
    else:
        png_items = [(Path(p).stem, Path(p)) for p in rendered_pngs]

    # Left area: 3x2 grid of up to 6 representative PNG thumbnails
    grid_x, grid_y = 24, 88
    tile_w, tile_h = 340, 210
    gap_x, gap_y = 18, 20

    tiles = png_items[:6]
    if not tiles:
        draw.rectangle(
            [grid_x, grid_y, grid_x + tile_w * 2, grid_y + tile_h],
            fill=(255, 255, 255),
            outline=(203, 213, 225),
        )
        draw.text((grid_x + 20, grid_y + 90), "No pre-rendered representative PNGs supplied.", fill=(71, 85, 105), font=font)
    else:
        for i, (label, png_path) in enumerate(tiles):
            col = i % 3
            row = i // 3
            tx = grid_x + col * (tile_w + gap_x)
            ty = grid_y + row * (tile_h + gap_y)
            draw.rectangle([tx, ty, tx + tile_w, ty + tile_h], fill=(255, 255, 255), outline=(148, 163, 184), width=2)
            if png_path.is_file() and png_path.suffix.lower() == ".png":
                with Image.open(png_path) as im:
                    thumb = im.convert("RGB").resize((tile_w - 4, tile_h - 40))
                img.paste(thumb, (tx + 2, ty + 2))
            else:
                draw.rectangle([tx + 8, ty + 8, tx + tile_w - 8, ty + tile_h - 42], fill=(241, 245, 249))
                draw.text((tx + 16, ty + 70), "PNG unavailable", fill=(100, 116, 139), font=font)
            draw.rectangle([tx, ty + tile_h - 36, tx + tile_w, ty + tile_h], fill=(241, 245, 249))
            draw.text((tx + 8, ty + tile_h - 24), label[:38], fill=(30, 41, 59), font=font)

    # Right sidebar: Gate status + Mode counts + Warnings
    sb_x = 1110
    sb_w = W - sb_x - 24
    draw.rectangle([sb_x, 88, sb_x + sb_w, H - 24], fill=(255, 255, 255), outline=(203, 213, 225), width=2)

    cy = 104
    draw.text((sb_x + 16, cy), f"M1 GATE STATUS: {gate_status}", fill=badge_color, font=font)
    cy += 24
    for reason in (gate.get("reasons") or [])[:5]:
        draw.text((sb_x + 16, cy), f"- {str(reason)[:48]}", fill=(51, 65, 85), font=font)
        cy += 20

    cy += 14
    draw.line([sb_x + 16, cy, sb_x + sb_w - 16, cy], fill=(226, 232, 240))
    cy += 14
    draw.text((sb_x + 16, cy), f"EXPRESSION MODES ({mode_count})", fill=(15, 23, 42), font=font)
    cy += 22
    mode_counts = report_summary.get("mode_counts_by_pattern") or {}
    if isinstance(mode_counts, dict) and mode_counts:
        for pat, cnt in list(mode_counts.items())[:10]:
            draw.text((sb_x + 16, cy), f"- {str(pat)[:34]}: {cnt}", fill=(51, 65, 85), font=font)
            cy += 20
    else:
        draw.text((sb_x + 16, cy), f"Total modes: {mode_count}, variants: {variant_count}", fill=(51, 65, 85), font=font)
        cy += 20

    cy += 14
    draw.line([sb_x + 16, cy, sb_x + sb_w - 16, cy], fill=(226, 232, 240))
    cy += 14
    draw.text((sb_x + 16, cy), f"WARNINGS ({len(warnings)})", fill=(15, 23, 42), font=font)
    cy += 22
    if not warnings:
        draw.text((sb_x + 16, cy), "None", fill=(22, 163, 74), font=font)
    else:
        for w in warnings[:10]:
            msg = f"[{w.get('code', 'WARN')}] {w.get('message', '')}"
            draw.text((sb_x + 16, cy), msg[:50], fill=(185, 28, 28), font=font)
            cy += 20

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.parent / f".{out_path.name}.tmp.{os.getpid()}.png"
    try:
        img.save(str(tmp_path), format="PNG")
        os.replace(tmp_path, out_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
    return out_path
