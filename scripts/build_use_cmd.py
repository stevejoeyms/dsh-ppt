"""Build the self-contained external use_ppt_expert.cmd launcher from scripts/use_offline.ps1.

The delivered .cmd embeds the PowerShell script after a marker line so the external distribution
stays a single command file next to the plugin tar and the offline software package.
"""

from __future__ import annotations

import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MARKER = "#__PPT_EXPERT_PS1_BEGIN__#"

CMD_HEAD = """@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "PPT_EXPERT_HOME=%~dp0"
set "SELF=%~f0"
if not defined TEMP set "TEMP=%LOCALAPPDATA%\\Temp"
set "TMPPS=%TEMP%\\ppt_expert_use_%RANDOM%%RANDOM%.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$k='{marker}'; $c=[IO.File]::ReadAllText($env:SELF,[Text.Encoding]::UTF8); $i=$c.LastIndexOf($k); if($i -lt 0){{exit 90}}; [IO.File]::WriteAllText($env:TMPPS,$c.Substring($i+$k.Length),(New-Object System.Text.UTF8Encoding($true)))"
if errorlevel 1 (
  echo [ppt-expert] ERROR: failed to materialize embedded PowerShell script.
  exit /b 90
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%TMPPS%" %*
set "RC=%ERRORLEVEL%"
del /f /q "%TMPPS%" >nul 2>nul
exit /b %RC%
{marker}
"""


def build(out_path: Path | None = None) -> Path:
    src = ROOT / "scripts" / "use_offline.ps1"
    ps1 = src.read_text(encoding="utf-8")
    if MARKER in ps1:
        raise SystemExit("use_offline.ps1 must not contain the embedding marker")
    content = CMD_HEAD.format(marker=MARKER) + ps1
    target = out_path or (ROOT / "scripts" / "use_ppt_expert.cmd")
    target.write_text(content, encoding="utf-8", newline="\r\n")
    dist = ROOT / "dist"
    if dist.is_dir() and target.resolve() != (dist / "use_ppt_expert.cmd").resolve():
        shutil.copyfile(target, dist / "use_ppt_expert.cmd")
    return target


if __name__ == "__main__":
    p = build()
    print(f"Built self-contained launcher: {p}")
