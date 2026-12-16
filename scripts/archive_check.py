"""OpenSpec archive-check verifier for openspec-gate-report-v1."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))

from run_gate import REQUIRED_SCENARIOS, SCENARIO_EVIDENCE_MAP, compute_tree_digest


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
) -> tuple[bool, list[str]]:
    errors: list[str] = []
    if not report_path.exists():
        return False, [f"Gate report missing: {report_path}"]
    data = json.loads(report_path.read_text(encoding="utf-8"))
    if data.get("schema") != "openspec-gate-report-v1":
        errors.append(f"Unexpected schema: {data.get('schema')}")
    if data.get("status") != "PASS":
        errors.append(f"Gate status is not PASS: {data.get('status')}")
    if require_committed and data.get("head") in {None, "", "UNCOMMITTED", "UNKNOWN"}:
        errors.append(f"Release gate report has non-committed head: {data.get('head')}")
    steps = data.get("steps")
    if not isinstance(steps, list) or not steps:
        errors.append("Gate report missing executed steps.")
    elif any(s.get("status") != "PASS" or s.get("returncode") != 0 for s in steps):
        errors.append("One or more gate steps failed.")
    digest = expected_digest or compute_tree_digest()
    if data.get("tree_digest") != digest:
        errors.append(f"tree_digest mismatch: report={data.get('tree_digest')} current={digest}")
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
