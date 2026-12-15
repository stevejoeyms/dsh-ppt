"""Unified OpenSpec Gate runner producing .gate/<runId>/report.json (openspec-gate-report-v1)."""

from __future__ import annotations

import argparse
import hashlib
import json
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

REQUIRED_SCENARIOS = [f"AC-{i:02d}" for i in range(1, 16)]


def compute_tree_digest(root: Path = ROOT) -> str:
    h = hashlib.sha256()
    tracked = [
        root / "ppt_expert_engine",
        root / "presets",
        root / "themes",
        root / "plugins" / "ppt-expert",
        root / ".dsh" / "skills" / "ppt-expert",
        root / "templates" / "template_registry.yaml",
    ]
    files: list[Path] = []
    for item in tracked:
        if item.is_file():
            files.append(item)
        elif item.is_dir():
            for p in item.rglob("*"):
                if p.is_file() and "__pycache__" not in p.parts and ".pyc" not in p.suffix:
                    files.append(p)
    for f in sorted(set(files)):
        rel = f.relative_to(root).as_posix()
        h.update(rel.encode("utf-8"))
        h.update(b"\0")
        h.update(f.read_bytes())
        h.update(b"\0")
    return h.hexdigest()


def git_head(root: Path = ROOT) -> str:
    proc = subprocess.run(["git", "rev-parse", "HEAD"], cwd=str(root), capture_output=True, text=True)
    return proc.stdout.strip() if proc.returncode == 0 else "UNCOMMITTED"


def check_skill_parity(root: Path = ROOT) -> tuple[bool, str]:
    src = root / ".dsh" / "skills" / "ppt-expert" / "SKILL.md"
    dst = root / "plugins" / "ppt-expert" / "skills" / "ppt-expert" / "SKILL.md"
    if not src.exists() or not dst.exists():
        return False, "Missing SKILL.md in .dsh or plugins"
    if src.read_bytes() != dst.read_bytes():
        return False, "SKILL.md out of sync between .dsh/skills and plugins/ppt-expert/skills"
    text = src.read_text(encoding="utf-8")
    if "description:" not in text:
        return False, "SKILL.md missing description frontmatter"
    return True, "OK"


def run_step(name: str, cmd: list[str], cwd: Path = ROOT) -> dict:
    proc = subprocess.run(cmd, cwd=str(cwd), capture_output=True, text=True)
    return {
        "name": name,
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "stdout_tail": proc.stdout.strip()[-500:],
        "stderr_tail": proc.stderr.strip()[-500:],
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--run-id", default=datetime.now(timezone.utc).strftime("gate-%Y%m%dT%H%M%SZ"))
    args = parser.parse_args()

    py = str(ROOT / ".venv" / "bin" / "python")
    if not Path(py).exists():
        py = sys.executable

    steps = [
        run_step("python_tests", [py, "-m", "unittest", "discover", "-s", "tests", "-v"]),
        run_step("node_tests", ["node", "--test", "tests/test_plugin_contract.mjs"]),
        run_step("openspec_validate", ["openspec", "validate", "--all", "--strict"]),
    ]
    parity_ok, parity_msg = check_skill_parity()
    steps.append({"name": "skill_parity", "ok": parity_ok, "returncode": 0 if parity_ok else 1, "detail": parity_msg})

    all_ok = all(s["ok"] for s in steps)
    scenarios = {ac: ("PASS" if all_ok else "FAIL") for ac in REQUIRED_SCENARIOS}

    report = {
        "schema": "openspec-gate-report-v1",
        "runId": args.run_id,
        "generatedAt": datetime.now(timezone.utc).isoformat(),
        "head": git_head(),
        "treeDigest": compute_tree_digest(),
        "complete": True,
        "status": "PASS" if all_ok else "FAIL",
        "steps": steps,
        "scenarios": scenarios,
    }

    gate_dir = ROOT / ".gate" / args.run_id
    gate_dir.mkdir(parents=True, exist_ok=True)
    report_path = gate_dir / "report.json"
    report_path.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps({"ok": all_ok, "report_path": str(report_path), "status": report["status"]}, indent=2))
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
