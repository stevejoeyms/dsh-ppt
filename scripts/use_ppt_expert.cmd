@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "PPT_EXPERT_HOME=%~dp0"
set "SELF=%~f0"
if not defined TEMP set "TEMP=%LOCALAPPDATA%\Temp"
set "TMPPS=%TEMP%\ppt_expert_use_%RANDOM%%RANDOM%.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$k='#__PPT_EXPERT_PS1_BEGIN__#'; $c=[IO.File]::ReadAllText($env:SELF,[Text.Encoding]::UTF8); $i=$c.LastIndexOf($k); if($i -lt 0){exit 90}; [IO.File]::WriteAllText($env:TMPPS,$c.Substring($i+$k.Length),(New-Object System.Text.UTF8Encoding($true)))"
if errorlevel 1 (
  echo [ppt-expert] ERROR: failed to materialize embedded PowerShell script.
  exit /b 90
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%TMPPS%" %*
set "RC=%ERRORLEVEL%"
del /f /q "%TMPPS%" >nul 2>nul
exit /b %RC%
#__PPT_EXPERT_PS1_BEGIN__#
#requires -Version 5.1
<#
.SYNOPSIS
    No-install, session/user-scoped launcher for the offline PPT Expert software package (Windows).
.DESCRIPTION
    One-shot: extract the offline software package (win-offline tgz/tar), install Python deps into a
    package-local .deps folder (no system install), extract portable Poppler / LibreOffice into
    package-local folders when existing installs are absent (no MSI install), set PPT_EXPERT_* env vars
    and run a `preflight` smoke check. PATH is never modified. This script is embedded into
    use_ppt_expert.cmd; run the .cmd instead of calling this file directly.
#>
[CmdletBinding()]
param(
    [string]$PackageTar = "",
    [string]$TargetDir = "",
    [string]$PythonExe = "",
    [switch]$SessionOnly,
    [switch]$SkipSmoke,
    [switch]$ForceExtract
)

$ErrorActionPreference = "Continue"

function Write-Info([string]$message) { Write-Host ("[ppt-expert] " + $message) }
function Fail([string]$message) {
    Write-Host ("[ppt-expert] ERROR: " + $message) -ForegroundColor Red
    exit 1
}

$HomeDir = if ($env:PPT_EXPERT_HOME) { $env:PPT_EXPERT_HOME.TrimEnd('\', '/') } else { (Get-Location).Path }

# 1. Locate and extract the offline software package (500M+ bundle)
if (-not $PackageTar) {
    foreach ($pat in @("local-ppt-expert-win-offline-*.tgz", "local-ppt-expert-win-offline-*.tar.gz", "local-ppt-expert-win-offline-*.tar")) {
        $hit = Get-ChildItem -LiteralPath $HomeDir -Filter $pat -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($hit) { $PackageTar = $hit.FullName; break }
    }
}
if (-not $PackageTar) { Fail "Offline software package not found next to this command (*win-offline*.tgz / *.tar.gz). Put use_ppt_expert.cmd beside the package or pass -PackageTar <path>." }
if (-not (Test-Path -LiteralPath $PackageTar -PathType Leaf)) { Fail "PackageTar not found: $PackageTar" }
$PackageTar = (Resolve-Path -LiteralPath $PackageTar).Path

$baseName = [IO.Path]::GetFileName($PackageTar)
foreach ($suffix in @(".tgz", ".tar.gz", ".tar")) {
    if ($baseName.EndsWith($suffix)) { $baseName = $baseName.Substring(0, $baseName.Length - $suffix.Length); break }
}
if (-not $TargetDir) { $TargetDir = Join-Path $HomeDir $baseName }
if (-not (Test-Path -LiteralPath $TargetDir)) { New-Item -ItemType Directory -Force -Path $TargetDir | Out-Null }
$TargetDir = (Resolve-Path -LiteralPath $TargetDir).Path

function Find-PackageRoot([string]$dir) {
    foreach ($cand in @((Join-Path $dir "package"), $dir)) {
        if ((Test-Path -LiteralPath (Join-Path $cand "ppt_expert_engine\cli.py")) -and (Test-Path -LiteralPath (Join-Path $cand "requirements.txt"))) {
            return $cand
        }
    }
    return $null
}

$PackageRoot = Find-PackageRoot $TargetDir
if ($ForceExtract -or -not $PackageRoot) {
    Write-Info ("Extracting software package to: " + $TargetDir + " (may take a few minutes)")
    $tarCmd = Get-Command tar.exe -ErrorAction SilentlyContinue
    if (-not $tarCmd) { $tarCmd = Get-Command tar -ErrorAction SilentlyContinue }
    if (-not $tarCmd) { Fail "Built-in tar.exe not found; Windows 10 1803+ is required to extract the package." }
    & $tarCmd.Source -xf $PackageTar -C $TargetDir
    if ($LASTEXITCODE -ne 0) { Fail ("tar extraction failed with exit code " + $LASTEXITCODE) }
    $PackageRoot = Find-PackageRoot $TargetDir
    if (-not $PackageRoot) { Fail "Extracted package root not found (expected package\ppt_expert_engine\cli.py)." }
} else {
    Write-Info ("Using already extracted software package: " + $PackageRoot)
}
Write-Info ("PackageRoot: " + $PackageRoot)

# 2. Python interpreter and offline dependencies (installed into package-local .deps only)
$DepsDir = Join-Path $PackageRoot ".deps"
$wheelsDir = Join-Path $PackageRoot "wheels_win64"
$reqFile = Join-Path $PackageRoot "requirements.txt"

function Test-PyDeps([string]$exe, [string]$extraPath) {
    if (-not $exe -or -not (Test-Path -LiteralPath $exe)) { return $false }
    $old = $env:PYTHONPATH
    try {
        $paths = @($PackageRoot)
        if ($extraPath) { $paths += $extraPath }
        if ($old) { $paths += $old }
        $env:PYTHONPATH = ($paths -join ";")
        & $exe -c "import defusedxml, yaml, pptx, lxml, PIL, xlsxwriter, ppt_expert_engine" 2>$null | Out-Null
        return ($LASTEXITCODE -eq 0)
    } catch {
        return $false
    } finally {
        $env:PYTHONPATH = $old
    }
}

function Test-PyRuns([string]$exe) {
    if (-not $exe -or -not (Test-Path -LiteralPath $exe)) { return $false }
    try {
        & $exe -c "import sys" 2>$null | Out-Null
        return ($LASTEXITCODE -eq 0)
    } catch {
        return $false
    }
}

$candidates = @()
if ($PythonExe) { $candidates += $PythonExe }
if ($env:PPT_EXPERT_PYTHON) { $candidates += $env:PPT_EXPERT_PYTHON }
$candidates += (Join-Path $PackageRoot ".venv\Scripts\python.exe")
$dshCmd = Get-Command dsh -ErrorAction SilentlyContinue
if ($dshCmd -and $dshCmd.Source) {
    $dshDir = Split-Path -Parent $dshCmd.Source
    $candidates += (Join-Path $dshDir "resources\runtime\primary-runtime\dependencies\python\python.exe")
    $candidates += (Join-Path (Split-Path -Parent $dshDir) "resources\runtime\primary-runtime\dependencies\python\python.exe")
}
$pyLauncher = Get-Command py -ErrorAction SilentlyContinue
if ($pyLauncher) {
    foreach ($argSet in @(@("-3.11", "-c", "import sys; print(sys.executable)"), @("-c", "import sys; print(sys.executable)"))) {
        try {
            $resolved = & $pyLauncher.Source @argSet 2>$null
            if ($LASTEXITCODE -eq 0 -and $resolved) {
                $line = ($resolved | Select-Object -Last 1).ToString().Trim()
                if ($line) { $candidates += $line }
            }
        } catch { }
    }
}
foreach ($name in @("python.exe", "python3.exe", "python", "python3")) {
    $c = Get-Command $name -ErrorAction SilentlyContinue
    if ($c -and $c.Source) { $candidates += $c.Source }
}
$candidates = @($candidates | Where-Object { $_ } | Select-Object -Unique)

$PyExe = $null
$UsingDeps = $false
foreach ($cand in $candidates) {
    if (Test-PyDeps $cand $null) { $PyExe = $cand; $UsingDeps = $false; break }
    if (Test-Path -LiteralPath $DepsDir) {
        if (Test-PyDeps $cand $DepsDir) { $PyExe = $cand; $UsingDeps = $true; break }
    }
}
if (-not $PyExe) {
    $basePython = $null
    foreach ($cand in $candidates) {
        if (Test-PyRuns $cand) { $basePython = $cand; break }
    }
    if (-not $basePython) { Fail "No usable Python interpreter found. Install Python 3.11 (x64) or pass -PythonExe <path-to-python.exe>." }
    if (-not (Test-Path -LiteralPath $wheelsDir)) { Fail ("wheels_win64 not found under " + $PackageRoot + "; cannot install offline dependencies.") }
    Write-Info ("Installing offline Python dependencies into " + $DepsDir + " (package-local folder, no system install)...")
    & $basePython -m pip --version 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { Fail ("pip is unavailable for " + $basePython + "; provide a Python with pip via -PythonExe.") }
    New-Item -ItemType Directory -Force -Path $DepsDir | Out-Null
    & $basePython -m pip install --no-index --find-links $wheelsDir --target $DepsDir -r $reqFile --disable-pip-version-check --quiet
    if ($LASTEXITCODE -ne 0) { Fail "Offline pip install into .deps failed (Python must match wheels_win64, e.g. 3.11 x64)." }
    if (-not (Test-PyDeps $basePython $DepsDir)) { Fail "Dependency import check failed after installing into .deps." }
    $PyExe = $basePython
    $UsingDeps = $true
}
Write-Info ("Python: " + $PyExe + " | local .deps in use: " + $UsingDeps)

# 3. Renderers: reuse existing installs; otherwise extract portable copies into package-local folders (no MSI install)
$Pdftoppm = $null
$popZips = Get-ChildItem -LiteralPath (Join-Path $PackageRoot "win_renderers") -Filter "poppler-*.zip" -File -ErrorAction SilentlyContinue
$popTarget = Join-Path $PackageRoot "renderers\poppler"
$existingPpm = $null
if (Test-Path -LiteralPath $popTarget) {
    $existingPpm = Get-ChildItem -LiteralPath $popTarget -Recurse -Filter "pdftoppm.exe" -File -ErrorAction SilentlyContinue | Select-Object -First 1
}
if (-not $existingPpm -and $popZips) {
    Write-Info ("Extracting portable Poppler to: " + $popTarget)
    New-Item -ItemType Directory -Force -Path $popTarget | Out-Null
    Expand-Archive -LiteralPath $popZips[0].FullName -DestinationPath $popTarget -Force
    $existingPpm = Get-ChildItem -LiteralPath $popTarget -Recurse -Filter "pdftoppm.exe" -File -ErrorAction SilentlyContinue | Select-Object -First 1
}
if ($existingPpm) { $Pdftoppm = $existingPpm.FullName }
if (-not $Pdftoppm) {
    $whichPpm = Get-Command pdftoppm.exe -ErrorAction SilentlyContinue
    if (-not $whichPpm) { $whichPpm = Get-Command pdftoppm -ErrorAction SilentlyContinue }
    if ($whichPpm -and $whichPpm.Source) { $Pdftoppm = $whichPpm.Source }
}

function Find-ExistingSoffice {
    $cmd = Get-Command soffice.exe -ErrorAction SilentlyContinue
    if (-not $cmd) { $cmd = Get-Command soffice -ErrorAction SilentlyContinue }
    if ($cmd -and $cmd.Source) { return $cmd.Source }
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ($pf) {
            $cand = Join-Path $pf "LibreOffice\program\soffice.exe"
            if (Test-Path -LiteralPath $cand) { return $cand }
        }
    }
    return $null
}

$Soffice = Find-ExistingSoffice
if ($Soffice) {
    Write-Info ("Reusing existing LibreOffice: " + $Soffice)
} else {
    $loTarget = Join-Path $PackageRoot "renderers\libreoffice"
    $existingLo = $null
    if (Test-Path -LiteralPath $loTarget) {
        $existingLo = Get-ChildItem -LiteralPath $loTarget -Recurse -Filter "soffice.exe" -File -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if (-not $existingLo) {
        $loMsi = Get-ChildItem -LiteralPath (Join-Path $PackageRoot "win_renderers") -Filter "LibreOffice_*.msi" -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($loMsi) {
            Write-Info ("Extracting portable LibreOffice (msiexec /a, no system install) to: " + $loTarget)
            New-Item -ItemType Directory -Force -Path $loTarget | Out-Null
            $msiLog = Join-Path $env:TEMP ("ppt_expert_lo_extract_" + [Guid]::NewGuid().ToString("N") + ".log")
            try {
                $proc = Start-Process msiexec.exe -Wait -PassThru -ArgumentList @("/a", "`"$($loMsi.FullName)`"", "/qn", "TARGETDIR=`"$loTarget`"", "/L*v", "`"$msiLog`"")
                if ($proc.ExitCode -ne 0) {
                    Write-Host ("[ppt-expert] WARN: LibreOffice extraction exited with code " + $proc.ExitCode + "; continuing without portable renderer.") -ForegroundColor Yellow
                }
            } catch {
                Write-Host ("[ppt-expert] WARN: LibreOffice extraction failed: " + $_.Exception.Message) -ForegroundColor Yellow
            }
            $existingLo = Get-ChildItem -LiteralPath $loTarget -Recurse -Filter "soffice.exe" -File -ErrorAction SilentlyContinue | Select-Object -First 1
        }
    }
    if ($existingLo) { $Soffice = $existingLo.FullName }
}
if (-not $Soffice) {
    Write-Host "[ppt-expert] WARN: soffice.exe not found (no existing LibreOffice and portable extraction unavailable). Rendering will fail closed until a renderer is available." -ForegroundColor Yellow
}
if (-not $Pdftoppm) {
    Write-Host "[ppt-expert] WARN: pdftoppm.exe not found. Rendering will fail closed until a renderer is available." -ForegroundColor Yellow
}
Write-Info ("Renderer soffice: " + $(if ($Soffice) { $Soffice } else { "NOT FOUND" }))
Write-Info ("Renderer pdftoppm: " + $(if ($Pdftoppm) { $Pdftoppm } else { "NOT FOUND" }))

# 4. Session / user environment (PATH is never modified)
$envMap = [ordered]@{
    PPT_EXPERT_ENGINE_ROOT = $PackageRoot
    PPT_EXPERT_PYTHON      = $PyExe
}
if ($Soffice) { $envMap["PPT_EXPERT_SOFFICE"] = $Soffice }
if ($Pdftoppm) { $envMap["PPT_EXPERT_PDFTOPPM"] = $Pdftoppm }

foreach ($key in $envMap.Keys) {
    $val = $envMap[$key]
    Set-Item -Path ("Env:" + $key) -Value $val
    if (-not $SessionOnly) { [Environment]::SetEnvironmentVariable($key, $val, "User") }
}
if ($UsingDeps) {
    $existingUserPP = [Environment]::GetEnvironmentVariable("PYTHONPATH", "User")
    if (-not $existingUserPP) { $existingUserPP = "" }
    if ($existingUserPP -notlike "*$DepsDir*") {
        $newUserPP = if ($existingUserPP) { $existingUserPP.TrimEnd(";") + ";" + $DepsDir } else { $DepsDir }
        $env:PYTHONPATH = if ($env:PYTHONPATH) { $env:PYTHONPATH.TrimEnd(";") + ";" + $DepsDir } else { $DepsDir }
        if (-not $SessionOnly) { [Environment]::SetEnvironmentVariable("PYTHONPATH", $newUserPP, "User") }
    }
}
if ($SessionOnly) {
    Write-Info "Environment applied to this session only (-SessionOnly)."
} else {
    Write-Info "User-level environment updated: PPT_EXPERT_ENGINE_ROOT / PPT_EXPERT_PYTHON / PPT_EXPERT_SOFFICE / PPT_EXPERT_PDFTOPPM (+ PYTHONPATH when .deps used). PATH untouched. Restart DSH to pick up the new environment."
}

# 5. Preflight smoke check
if (-not $SkipSmoke) {
    $smokeWs = Join-Path $env:TEMP ("ppt_expert_smoke_" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Force -Path $smokeWs | Out-Null
    $oldPP = $env:PYTHONPATH
    $smokePaths = if ($UsingDeps) { @($PackageRoot, $DepsDir) } else { @($PackageRoot) }
    if ($oldPP) { $smokePaths += $oldPP }
    $env:PYTHONPATH = ($smokePaths -join ";")
    Write-Info "Running preflight smoke check..."
    $out = & $PyExe -m ppt_expert_engine.cli preflight --workspace $smokeWs 2>&1
    $rc = $LASTEXITCODE
    $env:PYTHONPATH = $oldPP
    if ($out) { Write-Host ($out -join [Environment]::NewLine) }
    Remove-Item -Recurse -Force $smokeWs -ErrorAction SilentlyContinue
    if ($rc -ne 0) { Fail ("Preflight smoke check failed (exit " + $rc + "). Fix the blocking checks above and rerun.") }
}
Write-Info "Done. No system installation was performed."
Write-Info ("Software package ready at: " + $PackageRoot)
Write-Info "Import the plugin tar into DSH and restart DSH; then use the plugin normally."
exit 0
