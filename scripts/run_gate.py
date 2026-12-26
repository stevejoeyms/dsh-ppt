"""Unified OpenSpec gate runner producing .gate/<runId>/report.json."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import tarfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

REQUIRED_SCENARIOS = [f"AC-{i:02d}" for i in range(1, 71)]
REQUIRED_GATE_STEPS = (
    "vendor_attribution_guard",
    "offline_deps_audit",
    "python_unittest",
    "python_pytest_v7",
    "node_plugin_contract",
    "openspec_validate",
)

SCENARIO_EVIDENCE_MAP = {
    "AC-01": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_01_l1_override_and_bounds_rejection_plus_l2_hash_split",
    "AC-02": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_01_l1_override_and_bounds_rejection_plus_l2_hash_split",
    "AC-03": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_03_theme_hotswap_and_canonical_hash_isolation",
    "AC-04": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_02_theme_validation_fail_closed",
    "AC-05": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_04_alias_path_traversal_symlink_and_macro_rejection",
    "AC-06": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_06_layout_dedup_6zone_lock_and_svg_quality_checker",
    "AC-07": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_06_layout_dedup_6zone_lock_and_svg_quality_checker",
    "AC-08": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_05_corrupt_pptx_duplicate_guard_and_force_rollback",
    "AC-09": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_01_plan_gate_and_contract_drift",
    "AC-10": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_02_caller_op_id_idempotency_conflict_and_no_poison",
    "AC-11": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_03_qa_lint_pre_full_blocking",
    "AC-12": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_04_qa_lint_post_ooxml_checks",
    "AC-13": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_05_dual_lane_rework_and_cap_exceeded",
    "AC-14": "tests/test_plugin_contract.mjs::3. Unrelated CWD with rogue ppt_expert_engine.py still resolves engineRoot via PYTHONSAFEPATH=1",
    "AC-15": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_06_archive_check_and_dual_track_e2e_pptx",
    "AC-16": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_11_blind_review_adoption_table_and_evidence_chain",
    "AC-17": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_10_brand_compliance_metadata_and_hash_isolation",
    "AC-18": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_11_blind_review_adoption_table_and_evidence_chain",
    "AC-19": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_12_roundtrip_receipt_atomic_qa_sorting_and_render_preview",
    "AC-20": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_13_archive_check_payload_ascii_skill_parity_and_step_rejections",
    "AC-21": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_14_render_preview_required_timeout_cjk_and_diff",
    "AC-22": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_16_readonly_delivery_gate_matrix_and_zero_write",
    "AC-23": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_17_finding_bound_patch_rejections_and_dual_lane_rollforward_rollback",
    "AC-24": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_15_strict_review_evidence_carry_forward_and_oscillation",
    "AC-25": "tests/test_plugin_contract.mjs::9. V3 plugin contract: ALLOWED_COMMANDS, <=250 LOC, 3-way SKILL.md parity, and get-run-state fail-closed on corrupt .review JSON",
    "AC-26": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_20_v4_phase1_brief_and_carrier_fidelity",
    "AC-27": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_20_v4_phase1_brief_and_carrier_fidelity",
    "AC-28": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_11_v4_rule_pack_and_override_validation",
    "AC-29": "tests/test_presets_themes_distill.py::TestPresetsThemesDistill::test_12_v2_distill_native_theme_and_brand_projection",
    "AC-30": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_21_v4_phase2_structured_build_and_flat_fallback",
    "AC-31": "tests/test_plugin_contract.mjs::10. AC-31: V4 asset containment (get-asset) & passthrough wrappers (recall-viz, preset-shape, measure-text)",
    "AC-32": "tests/test_qa_patch_e2e.py::TestQaPatchE2E::test_13_archive_check_payload_ascii_skill_parity_and_step_rejections",
    "AC-33": "tests/test_v5_runtime_and_distill.py::TestV5RuntimeAndDistill::test_ac33_runtime_paths_and_preflight",
    "AC-34": "tests/test_v5_runtime_and_distill.py::TestV5RuntimeAndDistill::test_ac34_source_budget_geometry_families_and_style",
    "AC-35": "tests/test_v5_runtime_and_distill.py::TestV5RuntimeAndDistill::test_ac35_template_confirmation_force_rollback_and_legacy_v4",
    "AC-36": "tests/test_v5_facts_and_rework_evidence.py::TestV5GateScenarios::test_ac36_fact_base_gate_and_v4_compat",
    "AC-37": "tests/test_v5_facts_and_rework_evidence.py::TestV5GateScenarios::test_ac37_noop_patch_and_render_diff_evidence",
    "AC-38": "tests/test_v5_facts_and_rework_evidence.py::TestV5GateScenarios::test_ac38_no_retokenize_and_single_ssot",
    "AC-39": "tests/test_v5_runtime_and_distill.py::TestV5RuntimeAndDistill::test_ac39_clean_template_slide_count_and_split_metrics",
    "AC-40": "tests/test_v5_runtime_and_distill.py::TestV5RuntimeAndDistill::test_ac40_layered_template_roots_and_get_asset",
    "AC-41": "tests/test_v5_facts_and_rework_evidence.py::TestV5GateScenarios::test_v5_qualitative_threshold_c14n_and_ac41",
    "AC-42": "tests/test_v5_facts_and_rework_evidence.py::TestV5GateScenarios::test_ac36_fact_base_gate_and_v4_compat",
    "AC-43": "tests/test_v5_runtime_and_distill.py::TestV5RuntimeAndDistill::test_ac43_no_plaintext_review_token_in_distill_json",
    "AC-44": "tests/test_v6_m1_distill.py::TestMatrix1DualEntryAndZeroSideEffects::test_entry_budget_exact_boundaries",
    "AC-45": "tests/test_v6_m1_distill.py::TestMatrix4FullCoveragePrivacyAnd40PlusPreview::test_116_page_case_deck_e2e_privacy_and_coverage",
    "AC-46": "tests/test_v6_m2_governance.py::TestV6M2Governance::test_ac46_s3_before_s4_zero_slide_shells_and_canary_sweep",
    "AC-47": "tests/test_v6_m2_governance.py::TestV6M2Governance::test_ac47_s6_gates_isolation_concurrency_rollback_reruns_and_cli_no_token",
    "AC-48": "tests/test_v6_m2_governance.py::TestV6M2Governance::test_ac48_wcag_bt709_trials_and_theme_t1_t3_derivation",
    "AC-49": "tests/test_v6_m2_e2e_binding.py::TestV6M2E2EBinding::test_ac49_4_layer_negatives_and_full_positive_e2e",
    "AC-50": "tests/test_v6_m3_assist.py::TestV6M3Assist::test_ac50_assist_boundaries_fallback_sanitization_and_cache_isolation",
    "AC-51": "tests/test_v6_m3_assist.py::TestV6M3Assist::test_ac51_full_regression_legacy_allowlist_and_vendor_untouched",
    "AC-52": "tests/test_v7_facts_mvp.py::TestLowConfidenceGate::test_confirm_rejects_low_confidence_zero_writes",
    "AC-53": "tests/test_v7_semantic_mvp.py::TestSemanticBindings::test_conflicting_values_across_pages_block",
    "AC-54": "tests/test_v7_semantic_mvp.py::TestLayoutFamily::test_vertical_void_yellow_with_default_threshold",
    "AC-55": "tests/test_v7_semantic_mvp.py::TestTitleStyleGate::test_abstract_noun_titles_flagged",
    "AC-56": "tests/test_v7_semantic_mvp.py::TestRecheck::test_invalid_extension_zero_writes",
    "AC-57": "tests/test_v7_semantic_mvp.py::TestComBackend::test_ps_script_safety_shape",
    "AC-58": "tests/test_v7_semantic_mvp.py::TestTextHardSplit::test_different_text_same_geometry_not_merged_but_in_probe_band",
    "AC-59": "tests/test_v7_semantic_mvp.py::TestTrackForceAndShapeProbe::test_force_a_cannot_override_uneditable_conditions",
    "AC-60": "tests/test_v7_distill_mvp.py::TestPreviewSeparation::test_preview_deck_marked_human_preview_only",
    "AC-61": "tests/test_v7_distill_mvp.py::TestEntryRoutingGuidance::test_standard_over_budget_suggests_case_deck",
    "AC-62": "tests/test_plugin_contract.mjs::9. V3 plugin contract: ALLOWED_COMMANDS, <=250 LOC, 3-way SKILL.md parity, and get-run-state fail-closed on corrupt .review JSON",
    "AC-63": "tests/test_v71_brief_and_hardening.py::TestAC63VisibleBindingAndMixedFieldSort::test_ac63_boundary_negation_empty_and_mixed_field_sort",
    "AC-64": "tests/test_v71_brief_and_hardening.py::TestAC64FullPipelineBannedWording::test_ac64_plan_svg_pptx_banned_wording_and_out_of_scope_exemption",
    "AC-65": "tests/test_v71_brief_and_hardening.py::TestAC65LayoutBackgroundLineAndRecheckSafe::test_ac65_background_rect_line_path_and_recheck_single_interval",
    "AC-66": "tests/test_v71_brief_and_hardening.py::TestAC66DistillUniquenessSlidePartAndRouting::test_ac66_unique_expression_id_3d_chart_slide_part_and_routing",
    "AC-67": "tests/test_v71_brief_and_hardening.py::TestAC67ComIsolationOfflineAndLocaleAudit::test_ac67_com_isolation_preflight_exit_deps_and_locale_audit",
    "AC-68": "tests/test_v71_brief_and_hardening.py::TestAC68UniversalBriefAndAlignmentCard::test_ac68_universal_brief_hash_compat_and_card_tamper_guard",
    "AC-69": "tests/test_v71_brief_and_hardening.py::TestAC69SemanticPlanAndRequiredBindings::test_ac69_shift_left_refs_must_claims_and_required_bindings",
    "AC-70": "tests/test_v71_brief_and_hardening.py::TestAC70DeckContextAndStaleSlideGuard::test_ac70_tiered_context_p0_pinning_and_stale_slide_blocking",
}


def compute_tree_digest(root: Path | None = None) -> str:
    base_root = root or ROOT
    h = hashlib.sha256()
    targets = [
        base_root / "ppt_expert_engine",
        base_root / "presets",
        base_root / "themes",
        base_root / "plugins",
        base_root / "tests",
        base_root / "scripts",
        base_root / "openspec" / "specs",
        base_root / ".dsh" / "skills" / "ppt-expert",
        base_root / "templates",
        base_root / "third_party" / "ppt-master",
    ]
    files: list[Path] = []
    for base in targets:
        if base.is_dir():
            files.extend(
                p
                for p in base.rglob("*")
                if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".pyc"
            )
    for single in (
        base_root / "pyproject.toml",
        base_root / "requirements.txt",
    ):
        if single.is_file():
            files.append(single)
    for p in sorted(set(files), key=lambda x: str(x.relative_to(base_root))):
        rel = str(p.relative_to(base_root)).replace("\\", "/")
        h.update(rel.encode("utf-8"))
        h.update(b"\0")
        h.update(p.read_bytes())
        h.update(b"\0")
    return h.hexdigest()


def check_release_payload_ascii(root: Path | None = None) -> list[str]:
    """Return any non-ASCII relative paths under own release payload directories."""
    base_root = root or ROOT
    non_ascii: list[str] = []
    for rel_dir in ("templates", "themes", "presets", "plugins", ".dsh"):
        d = base_root / rel_dir
        if not d.is_dir():
            continue
        for p in sorted(d.rglob("*")):
            if "__pycache__" in p.parts or p.suffix == ".pyc":
                continue
            rel = str(p.relative_to(base_root)).replace("\\", "/")
            if not rel.isascii():
                non_ascii.append(rel)
    return non_ascii


def check_skill_parity(root: Path | None = None) -> bool:
    base_root = root or ROOT
    s1 = base_root / ".dsh" / "skills" / "ppt-expert" / "SKILL.md"
    s2 = base_root / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md"
    if not s1.is_file() or not s2.is_file():
        return False
    return s1.read_bytes() == s2.read_bytes()


def _git_head() -> str:
    try:
        st = subprocess.run(["git", "status", "--porcelain"], cwd=ROOT, capture_output=True, text=True, check=False)
        if st.stdout.strip():
            return "UNCOMMITTED"
        hd = subprocess.run(["git", "rev-parse", "HEAD"], cwd=ROOT, capture_output=True, text=True, check=False)
        return hd.stdout.strip() or "UNKNOWN"
    except Exception:
        return "UNKNOWN"


def _run_offline_deps_audit(root: Path | None = None) -> tuple[dict, str]:
    base_root = root or ROOT
    errors: list[str] = []

    diff_proc = subprocess.run(
        ["git", "diff", "--name-only", "third_party/ppt-master"],
        cwd=base_root,
        capture_output=True,
        text=True,
        check=False,
    )
    if diff_proc.returncode != 0:
        errors.append(f"git diff failed for third_party/ppt-master: {diff_proc.stderr.strip()}")
    elif diff_proc.stdout.strip():
        errors.append(f"third_party/ppt-master has uncommitted git diff: {diff_proc.stdout.strip()}")

    wheels_dir = base_root / "dist" / "wheels_win64"
    if wheels_dir.is_dir():
        forbidden = ("pymupdf", "fitz", "playwright", "skia_pathops", "skia-pathops")
        bad_wheels = sorted(
            p.name
            for p in wheels_dir.iterdir()
            if p.is_file() and any(tok in p.name.lower() for tok in forbidden)
        )
        if bad_wheels:
            errors.append(f"Forbidden packages in dist/wheels_win64/: {bad_wheels}")

    expected_payload: list[tuple[Path, str]] = []
    for p in sorted((base_root / "ppt_expert_engine").glob("*.py")):
        if p.is_file():
            expected_payload.append((p, f"package/ppt_expert_engine/{p.name}"))
    for subdir in ("presets", "themes", "templates"):
        sdir = base_root / subdir
        if sdir.is_dir():
            for p in sorted(sdir.rglob("*")):
                if p.is_file() and p.name != ".DS_Store" and "__pycache__" not in p.parts:
                    expected_payload.append((p, f"package/{p.relative_to(base_root).as_posix()}"))
    for rel in ("index.js", "runtime.js", "package.json", "cordis.patch.yml", "skills/ppt-expert/SKILL.md"):
        p = base_root / "plugins" / "ppt-expert" / rel
        if p.is_file():
            expected_payload.append((p, f"package/{rel}"))
    locale_dir = base_root / "plugins" / "ppt-expert" / "locale"
    if locale_dir.is_dir():
        for p in sorted(locale_dir.glob("*.json")):
            if p.is_file():
                expected_payload.append((p, f"package/locale/{p.name}"))
    for p in sorted((base_root / "scripts").glob("*.py")):
        if p.is_file():
            expected_payload.append((p, f"package/scripts/{p.name}"))

    for tgz_name in (
        "local-ppt-expert-win-offline-0.1.0.tgz",
        "local-ppt-expert-full-0.1.0.tgz",
    ):
        tgz_path = base_root / "dist" / tgz_name
        if not tgz_path.is_file():
            continue
        try:
            with tarfile.open(tgz_path, "r:gz") as tf:
                members = {
                    m.name.lstrip("./"): m
                    for m in tf.getmembers()
                    if m.isfile()
                }
                missing: list[str] = []
                mismatched: list[str] = []
                for ws_file, member_name in expected_payload:
                    member = members.get(member_name)
                    if member is None:
                        missing.append(member_name)
                        continue
                    fh = tf.extractfile(member)
                    actual_bytes = fh.read() if fh is not None else b""
                    if hashlib.sha256(actual_bytes).hexdigest() != hashlib.sha256(ws_file.read_bytes()).hexdigest():
                        mismatched.append(member_name)
                if missing or mismatched:
                    parts: list[str] = []
                    if missing:
                        parts.append(f"missing={missing[:10]} (total {len(missing)})")
                    if mismatched:
                        parts.append(f"mismatched={mismatched[:10]} (total {len(mismatched)})")
                    errors.append(f"Stale or incomplete bundle {tgz_name}: {'; '.join(parts)}")
        except Exception as exc:
            errors.append(f"Failed to inspect bundle {tgz_name}: {exc}")

    ok = len(errors) == 0
    stdout_msg = "offline_deps_audit: PASS" if ok else "offline_deps_audit: FAIL"
    stderr_msg = "\n".join(errors)
    step = {
        "name": "offline_deps_audit",
        "command": "internal:offline_deps_audit",
        "returncode": 0 if ok else 1,
        "status": "PASS" if ok else "FAIL",
        "stdout_tail": stdout_msg[-1000:],
        "stderr_tail": stderr_msg[-600:],
    }
    return step, stdout_msg + ("\n" + stderr_msg if stderr_msg else "")


def _run_step(name: str, cmd: list[str]) -> tuple[dict, str]:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, check=False)
    combined = (proc.stdout or "") + "\n" + (proc.stderr or "")
    return (
        {
            "name": name,
            "command": " ".join(cmd),
            "returncode": proc.returncode,
            "status": "PASS" if proc.returncode == 0 else "FAIL",
            "stdout_tail": proc.stdout.strip()[-1000:],
            "stderr_tail": proc.stderr.strip()[-600:],
        },
        combined,
    )


def _check_scenario_passed(test_ref: str, py_output: str, node_output: str) -> bool:
    if test_ref.startswith("tests/test_plugin_contract.mjs::"):
        test_name = test_ref.split("::", 1)[1]
        pat_node = re.compile(rf"^\s*✔\s+{re.escape(test_name)}\s+\([0-9.]+(?:ms|s)\)\s*$", re.MULTILINE)
        return bool(pat_node.search(node_output))
    parts = test_ref.split("::")
    if len(parts) != 3:
        return False
    file_rel, cls_name, meth_name = parts
    if file_rel.startswith(("tests/test_v7_", "tests/test_v71_")):
        pat_pytest = re.compile(rf"^{re.escape(test_ref)}\s+PASSED\b", re.MULTILINE)
        return bool(pat_pytest.search(py_output))
    mod_name = Path(file_rel).stem
    pat = re.compile(
        rf"^{re.escape(meth_name)}\s+\({re.escape(mod_name)}\.{re.escape(cls_name)}\.{re.escape(meth_name)}\)(?:\r?\n[^\n]+)?\s+\.\.\.\s+ok\s*$",
        re.MULTILINE,
    )
    return bool(pat.search(py_output))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Run full OpenSpec gate for dsh-ppt-expert")
    parser.add_argument("--run-id", default="latest")
    args = parser.parse_args(argv)
    if not args.run_id or any(c in args.run_id for c in ("/", "\\", "..")):
        raise SystemExit("Invalid --run-id")

    py = sys.executable
    raw_steps = [
        _run_step("vendor_attribution_guard", [py, "third_party/ppt-master/skills/ppt-master/scripts/attribution_guard.py"]),
        _run_offline_deps_audit(ROOT),
        _run_step("python_unittest", [py, "-m", "unittest", "discover", "-s", "tests", "-v"]),
        _run_step(
            "python_pytest_v7",
            [
                py,
                "-m",
                "pytest",
                "tests/test_v7_facts_mvp.py",
                "tests/test_v7_semantic_mvp.py",
                "tests/test_v7_distill_mvp.py",
                "tests/test_v71_brief_and_hardening.py",
                "-v",
            ],
        ),
        _run_step("node_plugin_contract", ["node", "--test", "tests/test_plugin_contract.mjs"]),
        _run_step("openspec_validate", ["openspec", "validate", "--all", "--strict"]),
    ]
    steps = [s for s, _ in raw_steps]
    outputs = {s["name"]: out for s, out in raw_steps}

    py_out = outputs.get("python_unittest", "")
    py_out = py_out + "\n" + outputs.get("python_pytest_v7", "")
    node_out = outputs.get("node_plugin_contract", "")
    step_map = {s["name"]: s["status"] for s in steps}

    scenarios: dict[str, str] = {}
    scenario_evidence: dict[str, dict[str, str]] = {}
    for sc in REQUIRED_SCENARIOS:
        tref = SCENARIO_EVIDENCE_MAP[sc]
        sc_ok = _check_scenario_passed(tref, py_out, node_out)
        scenarios[sc] = "PASS" if sc_ok else "FAIL"
        scenario_evidence[sc] = {
            "status": scenarios[sc],
            "test": tref,
            "step_status": step_map.get(
                "node_plugin_contract"
                if tref.startswith("tests/test_plugin_contract.mjs::")
                else ("python_pytest_v7" if tref.startswith(("tests/test_v7_", "tests/test_v71_")) else "python_unittest"),
                "UNKNOWN",
            ),
        }

    all_ok = all(s["returncode"] == 0 for s in steps) and all(v == "PASS" for v in scenarios.values())
    report = {
        "schema": "openspec-gate-report-v1",
        "run_id": args.run_id,
        "head": _git_head(),
        "tree_digest": compute_tree_digest(),
        "status": "PASS" if all_ok else "FAIL",
        "steps": steps,
        "scenarios": scenarios,
        "scenario_evidence": scenario_evidence,
    }

    gate_root = (ROOT / ".gate").resolve()
    out_dir = (gate_root / args.run_id).resolve()
    out_dir.relative_to(gate_root)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_file = out_dir / "report.json"
    out_file.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps({"ok": all_ok, "report": str(out_file), "status": report["status"]}, indent=2))
    return 0 if all_ok else 2


if __name__ == "__main__":
    raise SystemExit(main())
