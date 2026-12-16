"""Unified OpenSpec gate runner producing .gate/<runId>/report.json."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

REQUIRED_SCENARIOS = [f"AC-{i:02d}" for i in range(1, 26)]
REQUIRED_GATE_STEPS = (
    "vendor_attribution_guard",
    "python_unittest",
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
    mod_name = Path(file_rel).stem
    pat = re.compile(rf"^{re.escape(meth_name)}\s+\({re.escape(mod_name)}\.{re.escape(cls_name)}\.{re.escape(meth_name)}\)\s+\.\.\.\s+ok\s*$", re.MULTILINE)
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
        _run_step("python_unittest", [py, "-m", "unittest", "discover", "-s", "tests", "-v"]),
        _run_step("node_plugin_contract", ["node", "--test", "tests/test_plugin_contract.mjs"]),
        _run_step("openspec_validate", ["openspec", "validate", "--all", "--strict"]),
    ]
    steps = [s for s, _ in raw_steps]
    outputs = {s["name"]: out for s, out in raw_steps}

    py_out = outputs.get("python_unittest", "")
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
                "node_plugin_contract" if tref.startswith("tests/test_plugin_contract.mjs::") else "python_unittest",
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
