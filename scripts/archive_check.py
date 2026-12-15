"""OpenSpec archive-check verifier for openspec-gate-report-v1."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from run_gate import REQUIRED_SCENARIOS, compute_tree_digest


def verify_gate_report(report_path: Path, expected_digest: str | None = None) -> tuple[bool, list[str]]:
    errors: list[str] = []
    if not report_path.exists():
        return False, [f"Gate report not found: {report_path}"]
    try:
        data = json.loads(report_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        return False, [f"Invalid JSON in gate report: {exc}"]

    if data.get("schema") != "openspec-gate-report-v1":
        errors.append(f"Invalid schema: {data.get('schema')!r}")
    if data.get("complete") is not True:
        errors.append("Gate report is not complete (complete != true).")
    if data.get("status") != "PASS":
        errors.append(f"Gate report status is not PASS: {data.get('status')!r}")

    digest = expected_digest if expected_digest is not None else compute_tree_digest()
    if data.get("treeDigest") != digest:
        errors.append(f"treeDigest drift: report={data.get('treeDigest')} != current={digest}")

    scenarios = data.get("scenarios") or {}
    for ac in REQUIRED_SCENARIOS:
        if scenarios.get(ac) != "PASS":
            errors.append(f"Required scenario {ac} is not PASS: {scenarios.get(ac)!r}")

    return len(errors) == 0, errors


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("report_path", help="Path to .gate/<runId>/report.json")
    args = parser.parse_args()
    ok, errs = verify_gate_report(Path(args.report_path))
    print(json.dumps({"ok": ok, "errors": errs}, indent=2, ensure_ascii=False))
    return 0 if ok else 2


if __name__ == "__main__":
    sys.exit(main())
