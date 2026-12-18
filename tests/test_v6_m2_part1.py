from __future__ import annotations

import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from ppt_expert_engine import errors
from ppt_expert_engine.distill_catalog import build_catalog
from ppt_expert_engine.distill_index import index_pages, preflight_source, triage
from ppt_expert_engine.distill_sanitize import sanitize_package, sweep_assets
from ppt_expert_engine.distill_schemas import SCHEMA_VERSION, validate_document
from ppt_expert_engine.distill_semantics import (
    extract_semantics,
    validate_semantic_spec,
    verify_s3_lock,
)
from ppt_expert_engine.distill_shell import build_shell
from ppt_expert_engine.distill_tracks import assert_editable_variant, materialize_variants
from ppt_expert_engine.errors import EngineError


def _make_png_bytes(width: int = 100, height: int = 100, color: tuple[int, int, int] = (20, 90, 160)) -> bytes:
    im = Image.new("RGB", (width, height), color)
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def _build_canary_pptx(out_path: Path, canary: str = "CANARY_SECRET_991") -> None:
    """Create a 16:9 PPTX containing text, hidden slide, notes, embedded xlsx, chart cache, cropped image, alt text, and orphan rels."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: visible title + body
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = f"Q4 Revenue {canary} 12345"
    s1.placeholders[1].text = f"Confidential EBITDA {canary}"
    s1.notes_slide.notes_text_frame.text = f"Speaker note {canary}"

    # Add alt text descr/title to title shape
    for elem in s1.shapes.title._element.iter():
        if elem.tag.endswith("}cNvPr"):
            elem.attrib["descr"] = f"AltDescr {canary}"
            elem.attrib["title"] = f"AltTitle {canary}"

    # Slide 2: visible picture with crop
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = f"Product Photo {canary}"
    img_path = out_path.parent / "tmp_crop.png"
    img_path.write_bytes(_make_png_bytes(100, 100))
    pic = s2.shapes.add_picture(str(img_path), Inches(1), Inches(2), Inches(4), Inches(3))
    pic.crop_left = 0.25
    pic.crop_top = 0.25
    pic.crop_right = 0.25
    pic.crop_bottom = 0.25

    # Slide 3: hidden slide
    s3 = prs.slides.add_slide(prs.slide_layouts[1])
    s3.shapes.title.text = f"Hidden Roadmap {canary}"
    s3._element.attrib["show"] = "0"

    prs.save(str(out_path))

    # Inject embedded workbook, chart with caches + externalData + formula, and orphan .rels into the ZIP
    with zipfile.ZipFile(out_path, "r") as zf:
        parts = {name: zf.read(name) for name in zf.namelist()}

    parts["ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx"] = f"FAKE_XLSX_{canary}".encode("utf-8")
    parts["ppt/charts/chart1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<c:chart><c:plotArea><c:barChart>"
        "<c:ser><c:val><c:numRef>"
        f"<c:f>Sheet1!$B$2:$B$3_{canary}</c:f>"
        '<c:numCache><c:ptCount val="2"/>'
        '<c:pt idx="0"><c:v>9999</c:v></c:pt>'
        f'<c:pt idx="1"><c:v>8888</c:v></c:pt>'
        "</c:numCache></c:numRef></c:val>"
        "<c:cat><c:strRef><c:strCache><c:ptCount val=\"1\"/>"
        f"<c:pt idx=\"0\"><c:v>{canary}</c:v></c:pt>"
        "</c:strCache></c:strRef></c:cat>"
        "</c:ser></c:barChart></c:plotArea></c:chart>"
        '<c:externalData r:id="rId1"/>'
        "</c:chartSpace>"
    ).encode("utf-8")
    parts["ppt/slides/_rels/orphan_slide99.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
    ).encode("utf-8")

    # Add Content_Types overrides for chart1 & xlsx
    ct_root = ET.fromstring(parts["[Content_Types].xml"])
    ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    ET.SubElement(
        ct_root,
        f"{{{ct_ns}}}Override",
        {
            "PartName": "/ppt/charts/chart1.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        },
    )
    parts["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)


class TestV6M2Part1(unittest.TestCase):
    def test_m2_error_codes_present(self) -> None:
        expected_codes = [
            "INVALID_SEMANTIC_SPEC",
            "SANITIZATION_FAILED",
            "SHELL_RECONSTRUCTION_FAILED",
            "TRACK_PROMOTION_FAILED",
            "TRIAL_RENDER_FAILED",
            "TRIAL_LAYOUT_FAILED",
            "TEMPLATE_RED_FLAGS",
            "HEALTH_RENDER_REQUIRED",
            "UNACKED_WARNINGS",
            "TEMPLATE_ASSET_DRIFT",
            "REVISION_CONFLICT",
            "THEME_UNCHANGED",
            "THEME_NOT_CONFIRMED",
            "THEME_GEOMETRY_DRIFT",
            "INVALID_EXPRESSION_BINDING",
            "SEMANTIC_BINDING_CONFLICT",
            "REFERENCE_ONLY_VARIANT",
            "SHELL_BINDING_FAILED",
        ]
        for code in expected_codes:
            self.assertEqual(getattr(errors, code), code)
            self.assertEqual(getattr(EngineError, code), code)

    def test_schemas_validate_all_m2_kinds(self) -> None:
        valid_docs = {
            "s3_semantic_spec": {
                "schema_version": SCHEMA_VERSION,
                "layout_usage_guide": {
                    "exp_1": {
                        "when_to_use": "summary",
                        "max_bullets": 4,
                        "max_chars_per_slot": {"title": 60},
                        "slot_roles": ["title", "body"],
                        "forbidden_uses": ["no_3d_charts"],
                    }
                },
                "design_language_card": {
                    "canvas_aspect": "16:9",
                    "typography_hierarchy": {},
                    "color_discipline": {},
                    "layout_rhythm": {},
                    "hard_taboos": ["no_3d_charts"],
                    "soft_recommendations": [],
                },
                "cleaning_checklist": {},
                "s3_sha256": "abc123",
            },
            "s4_cleaning": {
                "schema_version": SCHEMA_VERSION,
                "path": "A",
                "clean_template_path": "clean_template.pptx",
                "clean_template_slide_count": 0,
                "sanitized_variant_count": 2,
                "sweep_passed": True,
                "representative_svgs": [],
            },
            "s5_theme_check": {
                "schema_version": SCHEMA_VERSION,
                "passed": True,
                "color_slots": {},
                "wcag_checks": [],
                "trials": [],
                "red_flags": [],
                "warnings": [],
            },
            "s6_review": {
                "schema_version": SCHEMA_VERSION,
                "alias": "acme",
                "revision": "r_001",
                "status": "pending_review",
                "red_flags": [],
                "warnings": [],
                "preview_pptx_path": "preview_by_mode.pptx",
                "health_png_path": "template_health.png",
            },
            "track_manifest": {
                "schema_version": SCHEMA_VERSION,
                "variants": [
                    {
                        "variant_id": "v1",
                        "expression_id": "exp_1",
                        "track": "A",
                        "editability_verified": True,
                    }
                ],
                "track_a_count": 1,
                "track_b_count": 0,
            },
            "theme_derivation": {
                "schema_version": SCHEMA_VERSION,
                "alias": "acme",
                "theme_name": "ocean",
                "base_revision": "r_001",
                "status": "pending_confirmation",
                "tokens_hash": "t1",
                "geometry_hash": "g1",
                "effective_theme_hash": "e2",
                "confirmed": False,
            },
            "template_assets_manifest": {
                "schema_version": SCHEMA_VERSION,
                "alias": "acme",
                "revision": "r_001",
                "clean_template_sha256": "deadbeef",
                "assets": {},
            },
        }
        for kind, doc in valid_docs.items():
            res = validate_document(kind, doc)
            self.assertEqual(res["schema_version"], SCHEMA_VERSION)

        # Bool-as-int guard on s4_cleaning.clean_template_slide_count
        bad_cleaning = dict(valid_docs["s4_cleaning"], clean_template_slide_count=False)
        with self.assertRaises(EngineError) as ctx:
            validate_document("s4_cleaning", bad_cleaning)
        self.assertEqual(ctx.exception.code, "CHECKPOINT_CORRUPT")

    def test_s3_before_s4_sanitization_sweep_shell_and_tracks(self) -> None:
        canary = "CANARY_SECRET_991"
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            src_pptx = tmp / "source_canary.pptx"
            _build_canary_pptx(src_pptx, canary=canary)

            s0 = preflight_source(src_pptx, "acme_test", entry="standard", check_vendor=False, allowed_roots=[tmp])
            p_index = index_pages(src_pptx, "salt_123", source_sha256=s0["source_sha256"])
            s1 = triage(s0, p_index)
            s2 = build_catalog(p_index, s1)

            # S3 extraction + lock verification
            s3_spec = extract_semantics(s2, p_index, {}, s1, source_pptx=src_pptx)
            validate_semantic_spec(s3_spec)
            verify_s3_lock(s3_spec, s3_spec["s3_sha256"])

            # Fail-Closed if S3 lock is missing or tampered
            with self.assertRaises(EngineError) as ctx_lock:
                sanitize_package(src_pptx, s2["selected_variants"], s3_spec, tmp / "bad_out", expected_s3_sha256="wrong_hash")
            self.assertEqual(ctx_lock.exception.code, "INVALID_SEMANTIC_SPEC")

            tampered_s3 = dict(s3_spec, triage_path="Z")
            with self.assertRaises(EngineError) as ctx_tamper:
                verify_s3_lock(tampered_s3, s3_spec["s3_sha256"])
            self.assertEqual(ctx_tamper.exception.code, "INVALID_SEMANTIC_SPEC")

            # Valid S4 sanitization
            out_dir = tmp / "sanitized"
            sanitized = sanitize_package(
                src_pptx,
                s2["selected_variants"],
                s3_spec,
                out_dir,
                expected_s3_sha256=s3_spec["s3_sha256"],
                forbidden_tokens=[canary],
            )
            self.assertTrue(sanitized["sweep_result"]["passed"])
            self.assertEqual(len(sanitized["representative_svgs"]), len(s2["selected_variants"]))

            # Verify cropped image physically shrunk from 100x100 to 50x50
            with zipfile.ZipFile(sanitized["sanitized_pptx"], "r") as zf:
                media_files = [n for n in zf.namelist() if n.startswith("ppt/media/")]
                self.assertTrue(media_files)
                with Image.open(io.BytesIO(zf.read(media_files[0]))) as im:
                    self.assertEqual(im.size, (50, 50))

            # Verify sweep_assets catches canary in Track B SVG (Track B is NOT exempt!)
            bad_svg = tmp / "sanitized" / "representative_pages" / "leak_track_b.svg"
            bad_svg.write_text(f'<svg xmlns="http://www.w3.org/2000/svg"><text>{canary}</text></svg>', encoding="utf-8")
            with self.assertRaises(EngineError) as ctx_sweep:
                sweep_assets([bad_svg], forbidden_tokens=[canary])
            self.assertEqual(ctx_sweep.exception.code, "SANITIZATION_FAILED")
            self.assertIn("FORBIDDEN_TOKEN_RESIDUE", ctx_sweep.exception.detail["finding_codes"])
            bad_svg.unlink()

            # Verify sweep_assets catches uncleaned source pptx
            with self.assertRaises(EngineError) as ctx_src:
                sweep_assets([src_pptx], forbidden_tokens=[canary])
            self.assertEqual(ctx_src.exception.code, "SANITIZATION_FAILED")
            codes = set(ctx_src.exception.detail["finding_codes"])
            self.assertTrue(
                {"EMBEDDED_WORKBOOK_RESIDUE", "NOTES_RESIDUE", "HIDDEN_SLIDE_RESIDUE", "CHART_CACHE_RESIDUE", "FORBIDDEN_TOKEN_RESIDUE"}.issubset(codes)
            )

            # Verify 0-slide shell reconstruction for Path A, B, and C
            for path_type in ("A", "B", "C"):
                shell_path = tmp / f"clean_template_{path_type}.pptx"
                shell_meta = build_shell(path_type, src_pptx, p_index, shell_path, forbidden_tokens=[canary])
                self.assertEqual(shell_meta["slide_count"], 0)
                reopened = Presentation(str(shell_path))
                self.assertEqual(len(reopened.slides), 0)

            # Dual-Track A/B materialization & guard
            s2_with_track_b = json.loads(json.dumps(s2))
            if s2_with_track_b["expression_modes"]:
                s2_with_track_b["expression_modes"][0]["expression_features"]["primary_visual_carrier"] = "grouped_diagram"
            sanitized["clean_template_path"] = str(tmp / "clean_template_A.pptx")
            manifest = materialize_variants(s2_with_track_b, s3_spec, sanitized, tmp / "tracks")
            self.assertGreaterEqual(manifest["track_b_count"], 1)
            self.assertTrue((tmp / "tracks" / "track_manifest.json").is_file())

            for entry in manifest["variants"]:
                if entry["track"] == "B":
                    self.assertFalse(entry["editability_verified"])
                    with self.assertRaises(EngineError) as ctx_tb:
                        assert_editable_variant(manifest, entry["expression_id"], entry["variant_id"])
                    self.assertEqual(ctx_tb.exception.code, "REFERENCE_ONLY_VARIANT")
                else:
                    self.assertTrue(entry["editability_verified"])
                    res = assert_editable_variant(manifest, entry["expression_id"], entry["variant_id"])
                    self.assertEqual(res["track"], "A")


if __name__ == "__main__":
    unittest.main()
