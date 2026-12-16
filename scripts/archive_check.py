"""OpenSpec archive-check verifier for openspec-gate-report-v1."""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))

from run_gate import (
    REQUIRED_GATE_STEPS,
    REQUIRED_SCENARIOS,
    SCENARIO_EVIDENCE_MAP,
    check_release_payload_ascii,
    check_skill_parity,
    compute_tree_digest,
)


def _current_git_head(root: Path = ROOT) -> str | None:
    try:
        proc = subprocess.run(["git", "rev-parse", "HEAD"], cwd=root, capture_output=True, text=True, check=False)
        return proc.stdout.strip() or None if proc.returncode == 0 else None
    except Exception:
        return None


def _evidence_exists(test_ref: str) -> bool:
    if not test_ref:
        return False
    if test_ref.startswith("tests/test_plugin_contract.mjs::"):
        fpath = ROOT / "tests/test_plugin_contract.mjs"
        tname = test_ref.split("::", 1)[1]
        return fpath.is_file() and tname in fpath.read_text(encoding="utf-8")
    parts = test_ref.split("::")
    if len(parts) != 3:
        return False
    fpath = ROOT / parts[0]
    if not fpath.is_file():
        return False
    txt = fpath.read_text(encoding="utf-8")
    return f"class {parts[1]}" in txt and f"def {parts[2]}(" in txt


def verify_gate_report(
    report_path: Path,
    expected_digest: str | None = None,
    require_committed: bool = False,
    expected_head: str | None = None,
    repo_root: Path | None = None,
) -> tuple[bool, list[str]]:
    errors: list[str] = []
    root = repo_root or ROOT
    if not report_path.exists():
        return False, [f"Gate report missing: {report_path}"]
    data = json.loads(report_path.read_text(encoding="utf-8"))
    if data.get("schema") != "openspec-gate-report-v1":
        errors.append(f"Unexpected schema: {data.get('schema')}")
    if data.get("status") != "PASS":
        errors.append(f"Gate status is not PASS: {data.get('status')}")
    if require_committed:
        head_val = data.get("head")
        if head_val in {None, "", "UNCOMMITTED", "UNKNOWN"}:
            errors.append(f"Release gate report has non-committed head: {head_val}")
        else:
            target_head = expected_head if expected_head is not None else _current_git_head(root)
            if target_head and head_val != target_head:
                errors.append(f"Release gate report head mismatch: report={head_val} current={target_head}")
    steps = data.get("steps")
    if not isinstance(steps, list) or not steps:
        errors.append("Gate report missing executed steps.")
    else:
        if any(s.get("status") != "PASS" or s.get("returncode") != 0 for s in steps):
            errors.append("One or more gate steps failed.")
        step_names = {s.get("name") for s in steps if s.get("status") == "PASS" and s.get("returncode") == 0}
        missing_steps = [s for s in REQUIRED_GATE_STEPS if s not in step_names]
        if missing_steps:
            errors.append(f"Gate report missing required passing steps: {missing_steps}")
    digest = expected_digest or compute_tree_digest(root)
    if data.get("tree_digest") != digest:
        errors.append(f"tree_digest mismatch: report={data.get('tree_digest')} current={digest}")
    non_ascii = check_release_payload_ascii(root)
    if non_ascii:
        errors.append(f"Release payload contains non-ASCII paths: {non_ascii[:10]}")
    if not check_skill_parity(root):
        errors.append("SKILL.md mismatch between .dsh/skills/ppt-expert/SKILL.md and plugins/ppt-expert/skills/ppt-expert/SKILL.md.")
    scenarios = data.get("scenarios", {})
    evidence = data.get("scenario_evidence", {})
    for sc in REQUIRED_SCENARIOS:
        if scenarios.get(sc) != "PASS":
            errors.append(f"Missing or failed scenario: {sc} -> {scenarios.get(sc)}")
        ev = evidence.get(sc, {})
        if ev.get("status") != "PASS" or ev.get("test") != SCENARIO_EVIDENCE_MAP.get(sc) or not _evidence_exists(
            str(ev.get("test", ""))
        ):
            errors.append(f"Missing, mismatched, or unresolvable passing scenario evidence for {sc}: {ev.get('test')!r}")
    return len(errors) == 0, errors


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Verify openspec-gate-report-v1 before archive")
    parser.add_argument("report_path", nargs="?", default=".gate/latest/report.json")
    parser.add_argument("--require-committed", action="store_true")
    args = parser.parse_args(argv)
    ok, errs = verify_gate_report(Path(args.report_path), require_committed=args.require_committed)
    print(json.dumps({"ok": ok, "errors": errs}, indent=2))
    return 0 if ok else 2


if __name__ == "__main__":
    raise SystemExit(main())
