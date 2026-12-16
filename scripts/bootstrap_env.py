"""Bootstrap local .venv and install pinned Python dependencies for dsh-ppt-expert."""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
import venv
from pathlib import Path


def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def venv_python(venv_dir: Path) -> Path:
    if os.name == "nt":
        return venv_dir / "Scripts" / "python.exe"
    return venv_dir / "bin" / "python3"


def bootstrap(venv_dir: Path, upgrade_pip: bool = False) -> Path:
    root = project_root()
    req = root / "requirements.txt"
    if not req.is_file():
        raise FileNotFoundError(f"Missing requirements.txt at {req}")

    py = venv_python(venv_dir)
    if not py.exists():
        builder = venv.EnvBuilder(with_pip=True)
        builder.create(str(venv_dir))
    if not py.exists():
        raise RuntimeError(f"Failed to provision Python interpreter at {py}")

    if upgrade_pip:
        subprocess.run([str(py), "-m", "pip", "install", "--upgrade", "pip"], check=True)
    subprocess.run([str(py), "-m", "pip", "install", "-r", str(req)], check=True)
    subprocess.run([str(py), "-c", "import defusedxml, yaml, pptx, lxml, PIL, xlsxwriter"], check=True)
    return py


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Bootstrap dsh-ppt-expert Python environment")
    parser.add_argument("--venv", default=str(project_root() / ".venv"), help="Target virtualenv directory")
    parser.add_argument("--upgrade-pip", action="store_true", help="Upgrade pip before installing requirements")
    args = parser.parse_args(argv)
    py = bootstrap(Path(args.venv).resolve(), upgrade_pip=args.upgrade_pip)
    print(f"Bootstrapped Python runtime at {py}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
