"""Adversarial & boundary unit/integration tests for ppt_expert_engine.

Covers all 8 items in the adversarial & boundary test matrix:
1. L1 override & unknown/out-of-bounds override rejection + partial L2 hash split.
2. Theme validation fail-closed (missing slots, 75-20-5, WCAG 2.2, BT.709 grayscale).
3. Multi-client theme hot-swap & canonical hash isolation.
4. Unregistered alias, path traversal, symlink escape, and .pptm/macro rejection.
5. Corrupt PPTX, duplicate alias guard, and --force transactional rollback.
6. Multi-layout deduplication & 6-zone lock + svg_quality_checker.py --template-mode.
7. ppt-master attribution_guard tamper fail-closed.
8. defusedxml XXE & external URI guard.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import yaml
from pptx import Presentation
from pptx.util import Inches

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from ppt_expert_engine.contracts import freeze_contract, list_assets
from ppt_expert_engine.distill import distill_template, registry_path, resolve_template_dir
from ppt_expert_engine.template_registry import confirm_template
from ppt_expert_engine.errors import EngineError
from ppt_expert_engine.preset_loader import load_preset
from ppt_expert_engine.security import (
    parse_xml_safe,
    resolve_contained_path,
    validate_pptx_archive,
)
from ppt_expert_engine.theme_validator import load_and_validate_theme, validate_theme_dict
from ppt_expert_engine.vendor import run_ppt_master_script, verify_vendor_integrity


def _sha256_bytes(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _snapshot_dir_hashes(directory: Path) -> dict[str, str]:
    return {
        str(p.relative_to(directory)): _sha256_bytes(p)
        for p in sorted(directory.rglob("*"))
        if p.is_file()
    }


def _valid_theme_dict(theme_id: str = "test-theme") -> dict:
    return {
        "theme_id": theme_id,
        "display_name": "Test Theme",
        "color_slots": {
            "bg": "#FFFFFF",
            "surface": "#F4F6F9",
            "text_primary": "#1A202C",
            "text_muted": "#4A5568",
            "accent": "#1B4B8A",
            "ibcs_pos": "#1E6F50",
            "ibcs_neg": "#B83227",
            "ibcs_neutral": "#718096",
            "series": ["#1B4B8A", "#CBD5E1"],
        },
        "budget_ratio": {
            "bg_neutral": 75,
            "neutral": 20,
            "accent": 5,
        },
        "dual_encoding": {
            "ibcs_pos_symbol": "+",
            "ibcs_neg_symbol": "-",
            "use_pattern_for_forecast": True,
            "series_patterns_or_markers": True,
        },
    }


def _build_fixture_pptx(
    dest: Path,
    *,
    duplicate_layouts: bool = False,
    swapped_title_body: bool = False,
    font_name: str = "PingFang SC",
    width_inches: float = 13.333,
    height_inches: float = 7.5,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_inches)
    prs.slide_height = Inches(height_inches)
    if duplicate_layouts and len(prs.slide_layouts) >= 3:
        # Clear all placeholders on two different layouts so their quantized signatures collide.
        for layout_idx in (1, 2):
            layout = prs.slide_layouts[layout_idx]
            for ph in list(layout.placeholders):
                sp = ph._element
                sp.getparent().remove(sp)
    if swapped_title_body and len(prs.slide_layouts) >= 10:
        box_a = (Inches(0.5), Inches(0.5), Inches(12.0), Inches(1.2))
        box_b = (Inches(0.5), Inches(2.0), Inches(12.0), Inches(4.5))
        for layout_idx, (t_box, b_box) in ((2, (box_a, box_b)), (9, (box_b, box_a))):
            layout = prs.slide_layouts[layout_idx]
            for ph in list(layout.placeholders):
                ph_type = str(ph.placeholder_format.type).split(".")[-1].lower()
                if "title" in ph_type:
                    ph.left, ph.top, ph.width, ph.height = t_box
                elif "body" in ph_type:
                    ph.left, ph.top, ph.width, ph.height = b_box
                else:
                    sp = ph._element
                    sp.getparent().remove(sp)

    slide = prs.slides.add_slide(prs.slide_layouts[0])
    if slide.shapes.title is not None:
        slide.shapes.title.text = "Fixture Title"
        for p in slide.shapes.title.text_frame.paragraphs:
            p.font.name = font_name
    prs.save(str(dest))
    return dest


class TestPresetsThemesDistill(unittest.TestCase):
    """Comprehensive adversarial & boundary suite for presets, themes, security, and distillation."""

    def setUp(self) -> None:
        self._tmp_root_obj = tempfile.TemporaryDirectory()
        self.ws = Path(self._tmp_root_obj.name)
        self.addCleanup(self._tmp_root_obj.cleanup)
        self._isolated_counter = 0

    def _isolated_templates_dir(self, *, seed_corp_default: bool = True) -> Path:
        self._isolated_counter += 1
        data_root = self.ws / f"isolated_data_{self._isolated_counter}"
        tdir = data_root / "templates"
        tdir.mkdir(parents=True, exist_ok=True)
        if seed_corp_default:
            src_corp = PROJECT_ROOT / "templates" / "corp-default"
            if src_corp.is_dir():
                shutil.copytree(src_corp, tdir / "corp-default")
            src_reg = PROJECT_ROOT / "templates" / "template_registry.yaml"
            if src_reg.is_file():
                shutil.copy2(src_reg, tdir / "template_registry.yaml")
        patcher = mock.patch.dict(os.environ, {"PPT_EXPERT_DATA_ROOT": str(data_root)})
        patcher.start()
        self.addCleanup(patcher.stop)
        return tdir

    @staticmethod
    def _ack_codes_from_report(templates_dir: Path, alias: str) -> list[str]:
        report = json.loads((templates_dir / alias / "distill_report.json").read_text(encoding="utf-8"))
        return [
            str(w["code"]).strip()
            for w in (report.get("warnings") or [])
            if isinstance(w, dict) and str(w.get("code") or "").strip()
        ]

    # ------------------------------------------------------------------
    # 1. L1 override & unknown/out-of-bounds override rejection + partial L2 hash split
    # ------------------------------------------------------------------
    def test_01_l1_override_and_bounds_rejection_plus_l2_hash_split(self) -> None:
        presets_dir = PROJECT_ROOT / "presets"
        before_presets = _snapshot_dir_hashes(presets_dir)
        contract_out = self.ws / "design_contract.json"

        invalid_cases: list[tuple[str, object, str]] = [
            ("nested_l1", {"l1": {"allow_3d_charts": True}}, "L1_OVERRIDE_FORBIDDEN"),
            ("top_level_l1", {"allow_3d_charts": True}, "L1_OVERRIDE_FORBIDDEN"),
            ("unknown_key", {"nonexistent_param": 123}, "INVALID_PRESET_OVERRIDE"),
            ("oob_whitespace", {"whitespace_min": 0.02}, "INVALID_PRESET_OVERRIDE"),
            ("nan_whitespace", "whitespace_min: .nan\n", "INVALID_PRESET_OVERRIDE"),
            ("float_rework_rounds", {"max_rework_rounds": 1.5}, "INVALID_PRESET_OVERRIDE"),
        ]

        for label, payload, expected_code in invalid_cases:
            with self.subTest(case=label):
                override_file = self.ws / f"override_{label}.yaml"
                override_text = payload if isinstance(payload, str) else yaml.safe_dump(payload)
                override_file.write_text(override_text, encoding="utf-8")
                with self.assertRaises(EngineError) as ctx:
                    freeze_contract(
                        "corp-default",
                        theme_id="corp-navy",
                        preset_id="consulting-async",
                        override_path=override_file,
                        output_path=contract_out,
                        workspace_root=self.ws,
                    )
                self.assertEqual(ctx.exception.code, expected_code)
                self.assertFalse(contract_out.exists(), f"{label} must not write design_contract.json")

        # Valid 1-field L2 override: base_preset_hash unchanged, effective_preset_hash changes
        baseline = load_preset("consulting-async")
        valid_override = self.ws / "override_valid.yaml"
        valid_override.write_text(yaml.safe_dump({"whitespace_min": 0.18}), encoding="utf-8")

        overridden = load_preset(
            "consulting-async",
            override_path=valid_override,
            allowed_roots=[PROJECT_ROOT, self.ws],
        )
        self.assertEqual(overridden["base_preset_hash"], baseline["base_preset_hash"])
        self.assertNotEqual(overridden["effective_preset_hash"], baseline["effective_preset_hash"])
        self.assertEqual(overridden["applied_overrides"], {"whitespace_min": 0.18})
        self.assertEqual(overridden["profile"]["whitespace_min"], 0.18)

        after_presets = _snapshot_dir_hashes(presets_dir)
        self.assertEqual(before_presets, after_presets)

    # ------------------------------------------------------------------
    # 2. Theme validation fail-closed
    # ------------------------------------------------------------------
    def test_02_theme_validation_fail_closed(self) -> None:
        # 2a. Missing required color_slots entry
        missing_slot = _valid_theme_dict("missing-slot")
        del missing_slot["color_slots"]["accent"]
        with self.assertRaises(EngineError) as ctx1:
            validate_theme_dict(missing_slot)
        self.assertEqual(ctx1.exception.code, "THEME_VALIDATION_FAILED")

        # 2b. 75-20-5 violation (accent: 15)
        bad_budget = _valid_theme_dict("bad-budget")
        bad_budget["budget_ratio"] = {"bg_neutral": 65, "neutral": 20, "accent": 15}
        with self.assertRaises(EngineError) as ctx2:
            validate_theme_dict(bad_budget)
        self.assertEqual(ctx2.exception.code, "THEME_VALIDATION_FAILED")

        # 2c. WCAG normal text contrast < 4.5:1 (#999999 on #FFFFFF is ~2.85:1)
        bad_wcag = _valid_theme_dict("bad-wcag")
        bad_wcag["color_slots"]["text_primary"] = "#999999"
        with self.assertRaises(EngineError) as ctx3:
            validate_theme_dict(bad_wcag)
        self.assertEqual(ctx3.exception.code, "THEME_VALIDATION_FAILED")

        # 2d. ibcs_pos / ibcs_neg BT.709 luma delta < 12 without dual encoding
        # #008000 -> 0.7152*128 = 91.55; #685B60 -> 0.2126*104 + 0.7152*91 + 0.0722*96 = 94.12 (delta ~2.6)
        bad_ibcs = _valid_theme_dict("bad-ibcs")
        bad_ibcs["color_slots"]["ibcs_pos"] = "#008000"
        bad_ibcs["color_slots"]["ibcs_neg"] = "#685B60"
        bad_ibcs["dual_encoding"] = {}
        with self.assertRaises(EngineError) as ctx4:
            validate_theme_dict(bad_ibcs)
        self.assertEqual(ctx4.exception.code, "THEME_VALIDATION_FAILED")

        # 2e. Out-of-range theme budget (negative / >100 even when sum==100)
        oob_budget = _valid_theme_dict("oob-budget")
        oob_budget["budget_ratio"] = {"bg_neutral": 110, "neutral": -15, "accent": 5}
        with self.assertRaises(EngineError) as ctx5:
            validate_theme_dict(oob_budget)
        self.assertEqual(ctx5.exception.code, "THEME_VALIDATION_FAILED")

        # 2f. String "false" for series_patterns_or_markers must be rejected (strict bool required)
        str_bool_theme = _valid_theme_dict("str-bool-theme")
        str_bool_theme["dual_encoding"]["series_patterns_or_markers"] = "false"
        with self.assertRaises(EngineError) as ctx6:
            validate_theme_dict(str_bool_theme)
        self.assertEqual(ctx6.exception.code, "THEME_VALIDATION_FAILED")

    # ------------------------------------------------------------------
    # 3. Multi-client theme hot-swap & canonical hash isolation
    # ------------------------------------------------------------------
    def test_03_theme_hotswap_and_canonical_hash_isolation(self) -> None:
        tpl_dir = PROJECT_ROOT / "templates" / "corp-default"
        clean_pptx = tpl_dir / "clean_template.pptx"
        anchors_dir = tpl_dir / "anchors"
        clean_hash_before = _sha256_bytes(clean_pptx)
        anchors_before = _snapshot_dir_hashes(anchors_dir)

        out_navy = self.ws / "contract_navy.json"
        out_emerald = self.ws / "contract_emerald.json"

        res_navy = freeze_contract(
            "corp-default",
            theme_id="corp-navy",
            output_path=out_navy,
            workspace_root=self.ws,
        )
        res_emerald = freeze_contract(
            "corp-default",
            theme_id="emerald-brief",
            output_path=out_emerald,
            workspace_root=self.ws,
        )

        self.assertEqual(res_navy["tokens_hash"], res_emerald["tokens_hash"])
        self.assertNotEqual(res_navy["effective_theme_hash"], res_emerald["effective_theme_hash"])

        self.assertEqual(_sha256_bytes(clean_pptx), clean_hash_before)
        self.assertEqual(_snapshot_dir_hashes(anchors_dir), anchors_before)

        # Ensure no local absolute path leaked into tokens.json or frozen contracts
        tokens_text = (tpl_dir / "tokens.json").read_text(encoding="utf-8")
        self.assertNotIn(str(PROJECT_ROOT), tokens_text)
        self.assertNotIn(str(PROJECT_ROOT), out_navy.read_text(encoding="utf-8"))

        # Canonical theme_sha256 invariant to key order and whitespace changes
        orig_theme = json.loads((PROJECT_ROOT / "themes" / "corp-navy.json").read_text(encoding="utf-8"))
        shuffled_theme = {
            "dual_encoding": dict(reversed(list(orig_theme["dual_encoding"].items()))),
            "budget_ratio": dict(reversed(list(orig_theme["budget_ratio"].items()))),
            "color_slots": dict(reversed(list(orig_theme["color_slots"].items()))),
            "display_name": orig_theme["display_name"],
            "theme_id": orig_theme["theme_id"],
        }
        shuffled_file = self.ws / "corp_navy_reformatted.json"
        shuffled_file.write_text(json.dumps(shuffled_theme, indent=6, ensure_ascii=False) + "\n\n", encoding="utf-8")

        canonical_res = load_and_validate_theme("corp-navy")
        reformatted_res = load_and_validate_theme(shuffled_file, allowed_roots=[PROJECT_ROOT, self.ws])
        self.assertEqual(canonical_res["theme_sha256"], reformatted_res["theme_sha256"])

    # ------------------------------------------------------------------
    # 4. Unregistered alias, path traversal, symlink escape, and .pptm/macro rejection
    # ------------------------------------------------------------------
    def test_04_alias_path_traversal_symlink_and_macro_rejection(self) -> None:
        templates_dir = self._isolated_templates_dir()
        reg_before = registry_path().read_bytes()
        entries_before = sorted(p.name for p in templates_dir.iterdir())

        # Unregistered alias
        with self.assertRaises(EngineError) as ctx_alias:
            resolve_template_dir("unknown-tpl")
        self.assertEqual(ctx_alias.exception.code, "UNKNOWN_TEMPLATE_ALIAS")

        with self.assertRaises(EngineError) as ctx_fc:
            freeze_contract("unknown-tpl", workspace_root=self.ws, output_path=self.ws / "out.json")
        self.assertEqual(ctx_fc.exception.code, "UNKNOWN_TEMPLATE_ALIAS")

        # Path traversal
        with self.assertRaises(EngineError) as ctx_trav:
            resolve_contained_path("../escape", [self.ws])
        self.assertEqual(ctx_trav.exception.code, "INVALID_PATH")

        with self.assertRaises(EngineError) as ctx_distill_trav:
            distill_template("../escape", alias="test-trav", allowed_roots=[self.ws])
        self.assertEqual(ctx_distill_trav.exception.code, "INVALID_PATH")

        # Symlink pointing outside workspace root
        outside_dir = Path(tempfile.mkdtemp(prefix="ppt_outside_"))
        self.addCleanup(lambda: shutil.rmtree(outside_dir, ignore_errors=True))
        outside_file = outside_dir / "outside.pptx"
        _build_fixture_pptx(outside_file)
        escape_link = self.ws / "escape_link.pptx"
        escape_link.symlink_to(outside_file)

        with self.assertRaises(EngineError) as ctx_sym:
            resolve_contained_path(escape_link, [self.ws])
        self.assertEqual(ctx_sym.exception.code, "INVALID_PATH")

        with self.assertRaises(EngineError) as ctx_distill_sym:
            distill_template(escape_link, alias="test-sym", allowed_roots=[self.ws])
        self.assertEqual(ctx_distill_sym.exception.code, "INVALID_PATH")

        # .pptm rejection
        pptm_file = self.ws / "macro.pptm"
        _build_fixture_pptx(pptm_file)
        with self.assertRaises(EngineError) as ctx_pptm:
            validate_pptx_archive(pptm_file)
        self.assertEqual(ctx_pptm.exception.code, "UNSUPPORTED_MACRO_FORMAT")

        # .pptx containing vbaProject.bin rejection
        vba_pptx = self.ws / "sneaky_macro.pptx"
        with zipfile.ZipFile(vba_pptx, "w") as zf:
            zf.writestr("[Content_Types].xml", "<Types/>")
            zf.writestr("ppt/vbaProject.bin", b"\x00\x01\x02macro")
        with self.assertRaises(EngineError) as ctx_vba:
            distill_template(vba_pptx, alias="test-vba", allowed_roots=[self.ws])
        self.assertEqual(ctx_vba.exception.code, "UNSUPPORTED_MACRO_FORMAT")

        # Zero side effects
        self.assertEqual(registry_path().read_bytes(), reg_before)
        self.assertEqual(sorted(p.name for p in templates_dir.iterdir()), entries_before)

    # ------------------------------------------------------------------
    # 5. Corrupt PPTX, duplicate alias guard, and --force transactional rollback
    # ------------------------------------------------------------------
    def test_05_corrupt_pptx_duplicate_guard_and_force_rollback(self) -> None:
        templates_dir = self._isolated_templates_dir()
        staging_root = templates_dir / ".staging"
        backup_root = templates_dir / ".backup"
        reg_file = registry_path()

        # 5a. Corrupt zip bytes -> DISTILL_FAILED & staging cleaned
        corrupt_pptx = self.ws / "corrupt.pptx"
        corrupt_pptx.write_bytes(b"not-a-valid-zip-archive")
        with self.assertRaises(EngineError) as ctx_corrupt:
            distill_template(corrupt_pptx, alias="test-corrupt", allowed_roots=[self.ws])
        self.assertEqual(ctx_corrupt.exception.code, "DISTILL_FAILED")
        self.assertFalse((templates_dir / "test-corrupt").exists())
        leftover = [p for p in staging_root.iterdir() if p.name.startswith("test-corrupt")] if staging_root.exists() else []
        self.assertEqual(leftover, [])

        # 5b. Existing alias without force=True -> TEMPLATE_EXISTS
        valid_pptx = _build_fixture_pptx(self.ws / "valid.pptx")
        with self.assertRaises(EngineError) as ctx_dup:
            distill_template(valid_pptx, alias="corp-default", force=False, allowed_roots=[self.ws])
        self.assertEqual(ctx_dup.exception.code, "TEMPLATE_EXISTS")

        # 5c. Existing alias with force=True + corrupt source -> fail closed, bytes untouched
        corp_before = _snapshot_dir_hashes(templates_dir / "corp-default")
        reg_before = reg_file.read_bytes()
        with self.assertRaises(EngineError) as ctx_force_corrupt:
            distill_template(corrupt_pptx, alias="corp-default", force=True, allowed_roots=[self.ws])
        self.assertEqual(ctx_force_corrupt.exception.code, "DISTILL_FAILED")
        self.assertEqual(_snapshot_dir_hashes(templates_dir / "corp-default"), corp_before)
        self.assertEqual(reg_file.read_bytes(), reg_before)

        # 5d. Mid-commit failure with force=True on a disposable alias -> full backup rollback
        distill_template(valid_pptx, alias="test-rollback", allowed_roots=[self.ws])
        rb_dir = templates_dir / "test-rollback"
        rb_before = _snapshot_dir_hashes(rb_dir)
        rb_reg_before = reg_file.read_bytes()

        from ppt_expert_engine.security import atomic_write_yaml as real_atomic_write_yaml

        def _fail_on_registry_write(target: Path, obj: object) -> None:
            if target == reg_file:
                raise RuntimeError("disk full")
            real_atomic_write_yaml(target, obj)

        with mock.patch(
            "ppt_expert_engine.distill.atomic_write_yaml",
            side_effect=_fail_on_registry_write,
        ):
            with self.assertRaises(EngineError) as ctx_rb:
                distill_template(valid_pptx, alias="test-rollback", force=True, allowed_roots=[self.ws])
            self.assertEqual(ctx_rb.exception.code, "DISTILL_FAILED")

        self.assertEqual(_snapshot_dir_hashes(rb_dir), rb_before)
        self.assertEqual(reg_file.read_bytes(), rb_reg_before)
        if staging_root.exists():
            self.assertFalse(any(p.name.startswith("test-rollback") for p in staging_root.iterdir()))
        if backup_root.exists():
            self.assertFalse(any(p.name.startswith("test-rollback") for p in backup_root.iterdir()))

    # ------------------------------------------------------------------
    # 6. Multi-layout deduplication & 6-zone lock + svg_quality_checker.py --template-mode
    # ------------------------------------------------------------------
    def test_06_layout_dedup_6zone_lock_and_svg_quality_checker(self) -> None:
        templates_dir = self._isolated_templates_dir()
        fixture = _build_fixture_pptx(self.ws / "dedup_fixture.pptx", duplicate_layouts=True, font_name="PingFang SC")

        res = distill_template(fixture, alias="test-dedup", allowed_roots=[self.ws])
        self.assertTrue(res["ok"])
        self.assertLess(res["unique_layout_count"], res["raw_layout_count"])

        tdir = templates_dir / "test-dedup"
        tokens = json.loads((tdir / "tokens.json").read_text(encoding="utf-8"))
        self.assertEqual(tokens["typography"]["svg_font_family"], "Arial, Microsoft YaHei, sans-serif")
        self.assertEqual(
            set(tokens["zones_6"].keys()),
            {"nav_bar", "status_badge", "title_band", "subtitle_scope", "canvas_body", "footer_source"},
        )

        catalog = yaml.safe_load((tdir / "layout_catalog.yaml").read_text(encoding="utf-8"))
        self.assertLess(catalog["unique_layout_count"], catalog["raw_layout_count"])
        self.assertTrue((tdir / "clean_template.pptx").is_file())

        qc = run_ppt_master_script(
            "svg_quality_checker.py",
            [str(tdir / "anchors"), "--template-mode", "--json"],
            cwd=tdir,
        )
        self.assertEqual(qc.returncode, 0, msg=f"svg_quality_checker failed: {qc.stdout}\n{qc.stderr}")

    # ------------------------------------------------------------------
    # 7. ppt-master attribution_guard tamper fail-closed
    # ------------------------------------------------------------------
    def test_07_vendor_attribution_guard_tamper_fail_closed(self) -> None:
        src_vendor = PROJECT_ROOT / "third_party" / "ppt-master" / "skills" / "ppt-master"
        templates_dir = self._isolated_templates_dir()
        staging_root = templates_dir / ".staging"
        fixture = _build_fixture_pptx(self.ws / "vendor_test.pptx")

        for target_file in ("LICENSE", "SKILL.md"):
            with self.subTest(tampered=target_file):
                vendor_copy = self.ws / f"vendor_{target_file}"
                shutil.copytree(src_vendor, vendor_copy)
                tamper_path = vendor_copy / target_file
                orig_text = tamper_path.read_text(encoding="utf-8")
                if target_file == "SKILL.md":
                    tampered_text = orig_text.replace(
                        "https://github.com/hugohe3/ppt-master",
                        "https://evil.example/tampered",
                    )
                else:
                    tampered_text = orig_text + "\nTAMPERED\n"
                tamper_path.write_text(tampered_text, encoding="utf-8")

                old_env = os.environ.get("PPT_MASTER_SKILL_DIR")
                os.environ["PPT_MASTER_SKILL_DIR"] = str(vendor_copy)
                try:
                    with self.assertRaises(EngineError) as ctx_v:
                        verify_vendor_integrity()
                    self.assertEqual(ctx_v.exception.code, "VENDOR_INTEGRITY_FAILED")

                    with self.assertRaises(EngineError) as ctx_d:
                        distill_template(fixture, alias="test-tamper", allowed_roots=[self.ws])
                    self.assertEqual(ctx_d.exception.code, "VENDOR_INTEGRITY_FAILED")
                    self.assertFalse((templates_dir / "test-tamper").exists())
                    if staging_root.exists():
                        self.assertFalse(any(p.name.startswith("test-tamper") for p in staging_root.iterdir()))
                finally:
                    if old_env is None:
                        os.environ.pop("PPT_MASTER_SKILL_DIR", None)
                    else:
                        os.environ["PPT_MASTER_SKILL_DIR"] = old_env

    # ------------------------------------------------------------------
    # 8. defusedxml XXE & external URI guard
    # ------------------------------------------------------------------
    def test_08_defusedxml_xxe_and_external_uri_guard(self) -> None:
        xxe_payload = '<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><svg>&xxe;</svg>'
        with self.assertRaises(EngineError) as ctx_xxe:
            parse_xml_safe(xxe_payload)
        self.assertEqual(ctx_xxe.exception.code, "UNSAFE_XML")

        ext_uri_payload = '<svg xmlns="http://www.w3.org/2000/svg"><image href="https://evil.example/a.png"/></svg>'
        with self.assertRaises(EngineError) as ctx_ext:
            parse_xml_safe(ext_uri_payload)
        self.assertEqual(ctx_ext.exception.code, "UNSAFE_XML_EXTERNAL_REF")

        clean_svg = '<svg xmlns="http://www.w3.org/2000/svg"><rect x="0" y="0" width="10" height="10"/></svg>'
        root = parse_xml_safe(clean_svg)
        self.assertTrue(root.tag.endswith("svg"))

        # Blind-review regression: XXE inside .pptx archive blocked before ppt-master
        self._isolated_templates_dir()
        with tempfile.TemporaryDirectory() as tmp:
            xxe_pptx = Path(tmp) / "xxe.pptx"
            with zipfile.ZipFile(xxe_pptx, "w") as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("ppt/slides/slide1.xml", xxe_payload)
            with self.assertRaises(EngineError) as ctx_zip_xxe:
                distill_template(xxe_pptx, alias="test-xxe", allowed_roots=[Path(tmp)])
            self.assertEqual(ctx_zip_xxe.exception.code, "UNSAFE_XML")

        # Blind-review regression: profile_id traversal blocked
        from ppt_expert_engine.preset_loader import load_preset
        with self.assertRaises(EngineError) as ctx_prof:
            load_preset("../l1_locks")
        self.assertEqual(ctx_prof.exception.code, "INVALID_PATH")

        # Blind-review regression: PP_PLACEHOLDER role substring match ('chart (8)' / 'table (12)')
        from ppt_expert_engine.distill import _map_pattern_for_layout
        self.assertEqual(_map_pattern_for_layout("Custom", ["chart (8)"]), ("P03_chart_insight", "core"))
        self.assertEqual(_map_pattern_for_layout("Custom", ["table (12)"]), ("P04_option_matrix", "core"))

    # ------------------------------------------------------------------
    # 9. Hardened distillation, OPC ZIP/.rels screening, and asset hash integrity
    # ------------------------------------------------------------------
    def test_09_hardened_distill_opc_and_asset_hash_tamper(self) -> None:
        templates_dir = self._isolated_templates_dir()

        # 9a. 4:3 PPTX rejected with UNSUPPORTED_ASPECT_RATIO
        pptx_43 = _build_fixture_pptx(self.ws / "aspect_4_3.pptx", width_inches=10.0, height_inches=7.5)
        with self.assertRaises(EngineError) as ctx_ar:
            distill_template(pptx_43, alias="test-43", allowed_roots=[self.ws])
        self.assertEqual(ctx_ar.exception.code, "UNSUPPORTED_ASPECT_RATIO")
        self.assertFalse((templates_dir / "test-43").exists())

        # 9b. Swapped title/body placeholder layouts remain distinct in layout_catalog.yaml
        pptx_swapped = _build_fixture_pptx(self.ws / "swapped_ph.pptx", swapped_title_body=True)
        with mock.patch.dict(
            os.environ,
            {"PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1", "PPT_EXPERT_SKIP_HEALTH_RENDER": "1"},
        ):
            res_sw = distill_template(pptx_swapped, alias="test-swapped", allowed_roots=[self.ws])
            self.assertTrue(res_sw["ok"])
            catalog = yaml.safe_load((templates_dir / "test-swapped" / "layout_catalog.yaml").read_text(encoding="utf-8"))
            layout_ids = {item["layout_id"] for item in catalog["layouts"]}
            self.assertIn("m0_l2", layout_ids)
            self.assertIn("m0_l9", layout_ids)
            confirm_template(
                "test-swapped",
                "testtok1",
                ack_codes=self._ack_codes_from_report(templates_dir, "test-swapped"),
            )

        # 9c. External .rels (TargetMode="External") rejected by validate_pptx_archive()
        ext_rels_pptx = self.ws / "ext_rels.pptx"
        with zipfile.ZipFile(ext_rels_pptx, "w") as zf:
            zf.writestr("[Content_Types].xml", "<Types/>")
            zf.writestr(
                "ppt/slides/_rels/slide1.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                'Target="https://evil.example/payload" TargetMode="External"/>'
                "</Relationships>",
            )
        with self.assertRaises(EngineError) as ctx_ext_rels:
            validate_pptx_archive(ext_rels_pptx)
        self.assertEqual(ctx_ext_rels.exception.code, "UNSAFE_XML_EXTERNAL_REF")

        # 9d. Duplicate ZIP members rejected by validate_pptx_archive()
        dup_zip_pptx = self.ws / "dup_zip.pptx"
        with zipfile.ZipFile(dup_zip_pptx, "w") as zf:
            zf.writestr("[Content_Types].xml", "<Types/>")
            zf.writestr("[Content_Types].xml", "<Types/>")
        with self.assertRaises(EngineError) as ctx_dup_zip:
            validate_pptx_archive(dup_zip_pptx)
        self.assertEqual(ctx_dup_zip.exception.code, "DISTILL_FAILED")

        # 9e. Tampered template asset hash rejected on freeze_contract
        anchor_a = templates_dir / "test-swapped" / "anchors" / "anchor_a.svg"
        anchor_a.write_text(anchor_a.read_text(encoding="utf-8") + "\n<!-- tampered -->\n", encoding="utf-8")
        with self.assertRaises(EngineError) as ctx_tamper:
            freeze_contract(
                "test-swapped",
                theme_id="corp-navy",
                preset_id="consulting-async",
                output_path=self.ws / "tampered_contract.json",
                workspace_root=self.ws,
            )
        self.assertEqual(ctx_tamper.exception.code, "TEMPLATE_CORRUPT")

    # ------------------------------------------------------------------
    # 10. Brand compliance metadata defaults, validation, and hash isolation
    # ------------------------------------------------------------------
    def test_10_brand_compliance_metadata_and_hash_isolation(self) -> None:
        # 10a. Legacy theme without brand_compliance defaults to generic + none
        legacy_res = validate_theme_dict(_valid_theme_dict("legacy-no-bc"))
        self.assertEqual(
            legacy_res["theme"]["brand_compliance"],
            {
                "color_status": "generic",
                "source_reference": None,
                "logo_policy": "none",
                "rights_note": "",
            },
        )

        # 10b. Identical color_slots with differing brand_compliance (approx vs verified)
        # -> identical template tokens_hash in freeze_contract(), different effective_theme_hash,
        # and brand_compliance preserved in design_contract.json & list_assets().
        theme_approx = {
            **_valid_theme_dict("client-approx"),
            "brand_compliance": {
                "color_status": "approx",
                "source_reference": None,
                "logo_policy": "user_provided",
                "rights_note": "Approximate client palette without official brand book.",
            },
        }
        theme_verified = {
            **_valid_theme_dict("client-verified"),
            "brand_compliance": {
                "color_status": "verified",
                "source_reference": "Acme Brand Guidelines v4.2 (2026)",
                "logo_policy": "official_only",
                "rights_note": "Verified against official guidelines.",
            },
        }
        # Also verify identical theme_id + identical color_slots + different brand_compliance splits effective_theme_hash
        theme_verified_same_id = {**theme_verified, "theme_id": "client-approx"}

        approx_path = self.ws / "theme_approx.json"
        verified_path = self.ws / "theme_verified.json"
        verified_same_id_path = self.ws / "theme_verified_same_id.json"
        approx_path.write_text(json.dumps(theme_approx), encoding="utf-8")
        verified_path.write_text(json.dumps(theme_verified), encoding="utf-8")
        verified_same_id_path.write_text(json.dumps(theme_verified_same_id), encoding="utf-8")

        out_approx = self.ws / "contract_approx.json"
        out_verified = self.ws / "contract_verified.json"
        out_verified_same = self.ws / "contract_verified_same.json"

        fc_approx = freeze_contract(
            "corp-default",
            theme_id=approx_path,
            output_path=out_approx,
            workspace_root=self.ws,
        )
        fc_verified = freeze_contract(
            "corp-default",
            theme_id=verified_path,
            output_path=out_verified,
            workspace_root=self.ws,
        )
        fc_verified_same = freeze_contract(
            "corp-default",
            theme_id=verified_same_id_path,
            output_path=out_verified_same,
            workspace_root=self.ws,
        )

        self.assertEqual(fc_approx["tokens_hash"], fc_verified["tokens_hash"])
        self.assertEqual(fc_approx["tokens_hash"], fc_verified_same["tokens_hash"])
        self.assertNotEqual(fc_approx["effective_theme_hash"], fc_verified["effective_theme_hash"])
        self.assertNotEqual(fc_approx["effective_theme_hash"], fc_verified_same["effective_theme_hash"])

        contract_approx = json.loads(out_approx.read_text(encoding="utf-8"))
        contract_verified = json.loads(out_verified.read_text(encoding="utf-8"))
        self.assertEqual(contract_approx["brand_compliance"], theme_approx["brand_compliance"])
        self.assertEqual(contract_verified["brand_compliance"], theme_verified["brand_compliance"])

        # Built-in list_assets() preserves brand_compliance on themes
        builtin_assets = list_assets()
        self.assertTrue(builtin_assets["ok"])
        for t in builtin_assets["themes"]:
            self.assertIn("brand_compliance", t)
            self.assertIn(t["brand_compliance"]["color_status"], {"generic", "approx", "verified"})

        # Isolated themes dir verifies list_assets() preserves our approx & verified brand_compliance
        iso_themes = self.ws / "iso_themes"
        iso_themes.mkdir()
        (iso_themes / "client-approx.json").write_text(json.dumps(theme_approx), encoding="utf-8")
        (iso_themes / "client-verified.json").write_text(json.dumps(theme_verified), encoding="utf-8")
        with mock.patch("ppt_expert_engine.theme_validator._themes_dir", return_value=iso_themes):
            assets = list_assets()
        by_id = {t["theme_id"]: t for t in assets["themes"]}
        self.assertEqual(by_id["client-approx"]["brand_compliance"], theme_approx["brand_compliance"])
        self.assertEqual(by_id["client-verified"]["brand_compliance"], theme_verified["brand_compliance"])

        # 10c. Fail-closed brand_compliance validation
        invalid_bc_cases = [
            (
                "verified_empty_source",
                {"color_status": "verified", "source_reference": "", "logo_policy": "official_only"},
            ),
            (
                "verified_none_source",
                {"color_status": "verified", "source_reference": None, "logo_policy": "none"},
            ),
            (
                "verified_empty_list_source",
                {"color_status": "verified", "source_reference": [], "logo_policy": "none"},
            ),
            (
                "verified_empty_dict_source",
                {"color_status": "verified", "source_reference": {}, "logo_policy": "none"},
            ),
            (
                "invalid_color_status",
                {"color_status": "official_fake", "source_reference": "x", "logo_policy": "none"},
            ),
            (
                "invalid_logo_policy",
                {"color_status": "approx", "source_reference": None, "logo_policy": "bad"},
            ),
        ]
        for label, bc in invalid_bc_cases:
            with self.subTest(case=label):
                bad_theme = {**_valid_theme_dict(f"bad-{label}"), "brand_compliance": bc}
                with self.assertRaises(EngineError) as ctx:
                    validate_theme_dict(bad_theme)
                self.assertEqual(ctx.exception.code, "THEME_VALIDATION_FAILED")

    # ------------------------------------------------------------------
    # 11. AC-28: consulting-async rule_pack & fail-closed override validation
    # ------------------------------------------------------------------
    def test_11_v4_rule_pack_and_override_validation(self) -> None:
        contract_out = self.ws / "design_contract_ac28.json"
        freeze_contract(
            "corp-default",
            theme_id="corp-navy",
            preset_id="consulting-async",
            output_path=contract_out,
            workspace_root=self.ws,
        )
        contract = json.loads(contract_out.read_text(encoding="utf-8"))
        rule_pack = contract.get("rule_pack") or contract.get("profile", {}).get("rule_pack") or {}
        self.assertEqual(rule_pack.get("style_ref"), "mbb-consulting")
        self.assertEqual(rule_pack.get("visual_style_ref"), "swiss-minimal")

        invalid_rp_cases: list[tuple[str, object, str]] = [
            ("rule_pack_not_dict", {"rule_pack": "mbb-consulting"}, "INVALID_PRESET_OVERRIDE"),
            ("rule_pack_unknown_key", {"rule_pack": {"unknown_key": "foo"}}, "INVALID_PRESET_OVERRIDE"),
            ("rule_pack_invalid_style_ref", {"rule_pack": {"style_ref": "nonexistent-style"}}, "INVALID_PRESET_OVERRIDE"),
            ("rule_pack_l1_key", {"rule_pack": {"allow_3d_charts": True}}, "L1_OVERRIDE_FORBIDDEN"),
            ("rule_pack_nested_l1", {"rule_pack": {"l1": {"allow_3d_charts": True}}}, "L1_OVERRIDE_FORBIDDEN"),
        ]
        for label, payload, expected_code in invalid_rp_cases:
            with self.subTest(case=label):
                override_file = self.ws / f"rp_override_{label}.yaml"
                override_file.write_text(yaml.safe_dump(payload), encoding="utf-8")
                with self.assertRaises(EngineError) as ctx:
                    freeze_contract(
                        "corp-default",
                        theme_id="corp-navy",
                        preset_id="consulting-async",
                        override_path=override_file,
                        output_path=self.ws / f"contract_{label}.json",
                        workspace_root=self.ws,
                    )
                self.assertEqual(ctx.exception.code, expected_code)

    # ------------------------------------------------------------------
    # 12. AC-29/AC-30: v2 distillation artifacts, native_theme, and Theme->Brand projection
    # ------------------------------------------------------------------
    def test_12_v2_distill_native_theme_and_brand_projection(self) -> None:
        templates_dir = self._isolated_templates_dir()
        src_pptx = _build_fixture_pptx(self.ws / "v2_native.pptx")
        with mock.patch.dict(
            os.environ,
            {"PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1", "PPT_EXPERT_SKIP_HEALTH_RENDER": "1"},
        ):
            res = distill_template(src_pptx, alias="v2-native", allowed_roots=[self.ws])
            self.assertTrue(res["ok"])
            confirm_template(
                "v2-native",
                "testtok1",
                ack_codes=self._ack_codes_from_report(templates_dir, "v2-native"),
            )

        tdir = templates_dir / "v2-native"
        self.assertTrue((tdir / "design_spec.md").is_file())
        self.assertTrue((tdir / "spec_lock.md").is_file())
        self.assertTrue((tdir / "native_theme.json").is_file())
        self.assertTrue((tdir / "analysis" / "native_structure.json").is_file())
        self.assertTrue((tdir / "templates").is_dir())

        tokens = json.loads((tdir / "tokens.json").read_text(encoding="utf-8"))
        self.assertEqual(tokens.get("tokens_schema_version"), "2.0")
        self.assertEqual(tokens.get("default_theme"), "template-native")
        reg = yaml.safe_load((templates_dir / "template_registry.yaml").read_text(encoding="utf-8"))
        self.assertEqual(reg["templates"]["v2-native"]["default_theme"], "template-native")
        hashes = reg["templates"]["v2-native"]["asset_hashes"]
        for k in ("design_spec_sha256", "spec_lock_sha256", "native_theme_sha256"):
            self.assertIn(k, hashes)
            self.assertEqual(tokens["asset_hashes"][k], hashes[k])

        # De-cardified anchors & policy.yaml
        self.assertNotIn('rx="8"', (tdir / "anchors" / "anchor_a.svg").read_text(encoding="utf-8"))
        self.assertNotIn('rx="8"', (tdir / "anchors" / "anchor_b.svg").read_text(encoding="utf-8"))
        policy_doc = yaml.safe_load((tdir / "anchors" / "policy.yaml").read_text(encoding="utf-8"))
        self.assertNotIn("card_border_and_padding_rhythm", policy_doc["inherit_whitelist"])

        # Freeze WITHOUT explicit theme_id defaults to template-native
        default_out = self.ws / "contract_default.json"
        freeze_contract(
            "v2-native",
            preset_id="consulting-async",
            output_path=default_out,
            workspace_root=self.ws,
        )
        c_default = json.loads(default_out.read_text(encoding="utf-8"))
        self.assertEqual(c_default["theme_id"], "template-native")

        # Freeze with explicit template-native
        native_out = self.ws / "contract_native.json"
        freeze_contract(
            "v2-native",
            theme_id="template-native",
            preset_id="consulting-async",
            output_path=native_out,
            workspace_root=self.ws,
        )
        c_native = json.loads(native_out.read_text(encoding="utf-8"))
        self.assertEqual(c_native["theme_id"], "template-native")
        self.assertEqual(c_native["design_spec_sha256"], hashes["design_spec_sha256"])
        self.assertEqual(c_native["spec_lock_sha256"], hashes["spec_lock_sha256"])
        self.assertEqual(c_native["brand_projection"]["template_shell"]["color_source"], "template-native")
        self.assertFalse(c_native["brand_projection"]["template_shell"]["theme_override_applied"])
        self.assertEqual(c_native["brand_projection"]["rule_pack"]["style_ref"], "mbb-consulting")

        # Explicit --theme corp-navy overrides color_slots while preserving template shell
        override_out = self.ws / "contract_override.json"
        freeze_contract(
            "v2-native",
            theme_id="corp-navy",
            preset_id="consulting-async",
            output_path=override_out,
            workspace_root=self.ws,
        )
        c_override = json.loads(override_out.read_text(encoding="utf-8"))
        self.assertEqual(c_override["theme_id"], "corp-navy")
        self.assertTrue(c_override["brand_projection"]["template_shell"]["theme_override_applied"])
        self.assertNotEqual(c_native["contract_sha256"], c_override["contract_sha256"])

        # Tampering spec_lock.md fails closed with TEMPLATE_CORRUPT
        (tdir / "spec_lock.md").write_text("# tampered\n", encoding="utf-8")
        with self.assertRaises(EngineError) as ctx_tamper:
            freeze_contract(
                "v2-native",
                theme_id="corp-navy",
                preset_id="consulting-async",
                output_path=self.ws / "contract_tampered.json",
                workspace_root=self.ws,
            )
        self.assertEqual(ctx_tamper.exception.code, "TEMPLATE_CORRUPT")

    # ------------------------------------------------------------------
    # 13. M1: Low-contrast native PPTX palette fails template-native, succeeds with explicit --theme
    # ------------------------------------------------------------------
    def test_13_m1_low_contrast_native_theme_fails_but_explicit_theme_succeeds(self) -> None:
        templates_dir = self._isolated_templates_dir()
        base_pptx = _build_fixture_pptx(self.ws / "base_low_contrast.pptx")
        low_contrast_pptx = self.ws / "low_contrast.pptx"
        with zipfile.ZipFile(base_pptx, "r") as zin, zipfile.ZipFile(low_contrast_pptx, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "ppt/theme/theme1.xml":
                    text = data.decode("utf-8")
                    # Force dk1 (text_primary) to light gray #E5E7EB against lt1 #FFFFFF -> low WCAG contrast
                    import re as _re
                    text = _re.sub(
                        r"<a:dk1>.*?</a:dk1>",
                        '<a:dk1><a:srgbClr val="E5E7EB"/></a:dk1>',
                        text,
                        flags=_re.DOTALL,
                    )
                    text = _re.sub(
                        r"<a:lt1>.*?</a:lt1>",
                        '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>',
                        text,
                        flags=_re.DOTALL,
                    )
                    data = text.encode("utf-8")
                zout.writestr(item, data)

        with mock.patch.dict(
            os.environ,
            {"PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1", "PPT_EXPERT_SKIP_HEALTH_RENDER": "1"},
        ):
            distill_res = distill_template(low_contrast_pptx, alias="low-contrast-tpl", allowed_roots=[self.ws])
            self.assertTrue(distill_res["ok"])
            confirm_template(
                "low-contrast-tpl",
                "testtok1",
                ack_codes=self._ack_codes_from_report(templates_dir, "low-contrast-tpl"),
            )

        with self.assertRaises(EngineError) as ctx:
            freeze_contract(
                "low-contrast-tpl",
                preset_id="consulting-async",
                output_path=self.ws / "contract_low_native.json",
                workspace_root=self.ws,
            )
        self.assertEqual(ctx.exception.code, "THEME_VALIDATION_FAILED")

        # Budget-violating native PPTX (large non-neutral accent fill) also fails default template-native
        from pptx import Presentation as _PptxPres
        from pptx.dml.color import RGBColor as _RGBColor
        from pptx.enum.shapes import MSO_SHAPE as _MSO_SHAPE
        from pptx.util import Inches as _Inches

        budget_prs = _PptxPres()
        budget_prs.slide_width = _Inches(13.333)
        budget_prs.slide_height = _Inches(7.5)
        b_slide = budget_prs.slides.add_slide(budget_prs.slide_layouts[6])
        big_rect = b_slide.shapes.add_shape(_MSO_SHAPE.RECTANGLE, _Inches(0.5), _Inches(0.5), _Inches(10.0), _Inches(5.0))
        big_rect.fill.solid()
        big_rect.fill.fore_color.rgb = _RGBColor(0x1B, 0x4B, 0x8A)
        budget_pptx = self.ws / "budget_violating.pptx"
        budget_prs.save(str(budget_pptx))

        with mock.patch.dict(
            os.environ,
            {"PPT_EXPERT_TEST_REVIEW_TOKEN": "testtok1", "PPT_EXPERT_SKIP_HEALTH_RENDER": "1"},
        ):
            distill_budget = distill_template(budget_pptx, alias="budget-violate-tpl", allowed_roots=[self.ws])
            self.assertTrue(distill_budget["ok"])
            confirm_template(
                "budget-violate-tpl",
                "testtok1",
                ack_codes=self._ack_codes_from_report(templates_dir, "budget-violate-tpl"),
            )
        native_theme_doc = json.loads((templates_dir / "budget-violate-tpl" / "native_theme.json").read_text(encoding="utf-8"))
        self.assertGreater(native_theme_doc["budget_ratio"]["accent"], 10)
        self.assertLess(native_theme_doc["budget_ratio"]["bg_neutral"], 75)
        with self.assertRaises(EngineError) as ctx_budget:
            freeze_contract(
                "budget-violate-tpl",
                preset_id="consulting-async",
                output_path=self.ws / "contract_budget_native.json",
                workspace_root=self.ws,
            )
        self.assertEqual(ctx_budget.exception.code, "THEME_VALIDATION_FAILED")

        explicit_out = self.ws / "contract_low_explicit.json"
        res_explicit = freeze_contract(
            "low-contrast-tpl",
            theme_id="corp-navy",
            preset_id="consulting-async",
            output_path=explicit_out,
            workspace_root=self.ws,
        )
        self.assertTrue(res_explicit["ok"])
        contract = json.loads(explicit_out.read_text(encoding="utf-8"))
        self.assertEqual(contract["theme_id"], "corp-navy")
        self.assertTrue(contract["brand_projection"]["template_shell"]["theme_override_applied"])
        self.assertEqual(contract["brand_projection"]["template_shell"]["color_source"], "explicit_theme")
        self.assertNotEqual(contract["brand_projection"]["brand"]["text_primary"], "#E5E7EB")


if __name__ == "__main__":
    unittest.main(verbosity=2)
