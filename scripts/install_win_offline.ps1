<#
.SYNOPSIS
    Windows offline one-shot installer for @local/ppt-expert (LibreOffice, Poppler, Python wheels, and DSH skill).
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\scripts\install_win_offline.ps1
#>
[CmdletBinding()]
param(
    [string]$PackageRoot = "",
    [string]$PopplerDir = "",
    [switch]$SkipLibreOffice,
    [switch]$SkipPoppler,
    [switch]$SkipPython,
    [switch]$SkipDshSkill
)

$ErrorActionPreference = "Stop"

if (-not $PackageRoot) {
    $scriptDir = $PSScriptRoot
    if (-not $scriptDir -and $MyInvocation.MyCommand.Path) {
        $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    }
    if (-not $scriptDir) {
        $scriptDir = (Get-Location).Path
    }
    if ((Split-Path -Leaf $scriptDir) -eq "scripts") {
        $PackageRoot = (Resolve-Path (Join-Path $scriptDir "..")).Path
    } else {
        $PackageRoot = (Resolve-Path $scriptDir).Path
    }
}

if (-not $PopplerDir) {
    $PopplerDir = Join-Path (Split-Path -Parent $PackageRoot) "poppler"
}

Write-Host "[1/5] PackageRoot: $PackageRoot"

# 1. LibreOffice offline MSI
if (-not $SkipLibreOffice) {
    $loMsi = Get-ChildItem (Join-Path $PackageRoot "win_renderers") -Filter "LibreOffice_*.msi" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($loMsi) {
        Write-Host "[2/5] Installing LibreOffice ($($loMsi.Name))..."
        $proc = Start-Process msiexec.exe -Wait -PassThru -ArgumentList "/i `"$($loMsi.FullName)`" /passive /norestart"
        if ($proc.ExitCode -ne 0 -and $proc.ExitCode -ne 3010) {
            throw "LibreOffice installer exited with code $($proc.ExitCode)"
        }
    } else {
        Write-Warning "No LibreOffice_*.msi found under win_renderers; skipping."
    }
} else {
    Write-Host "[2/5] Skipping LibreOffice installation."
}

# 2. Poppler offline ZIP + PATH
$popplerBin = $null
if (-not $SkipPoppler) {
    $popZip = Get-ChildItem (Join-Path $PackageRoot "win_renderers") -Filter "poppler-*.zip" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($popZip) {
        Write-Host "[3/5] Extracting Poppler ($($popZip.Name)) to $PopplerDir..."
        New-Item -ItemType Directory -Force -Path $PopplerDir | Out-Null
        Expand-Archive -Force -Path $popZip.FullName -DestinationPath $PopplerDir
        $pdftoppmExe = Get-ChildItem $PopplerDir -Recurse -Filter "pdftoppm.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $pdftoppmExe) {
            throw "pdftoppm.exe not found after extracting $($popZip.FullName)"
        }
        $popplerBin = $pdftoppmExe.DirectoryName
    } else {
        Write-Warning "No poppler-*.zip found under win_renderers; skipping."
    }
} else {
    Write-Host "[3/5] Skipping Poppler installation."
}

# Update User PATH for LibreOffice + Poppler (no hardcoded drive letters)
$loProg = $null
$existingSoffice = Get-Command soffice -ErrorAction SilentlyContinue
if ($existingSoffice) {
    $loProg = Split-Path -Parent $existingSoffice.Source
} else {
    $loCandidates = @()
    if ($env:ProgramFiles) {
        $loCandidates += (Join-Path $env:ProgramFiles "LibreOffice\program")
    }
    if (${env:ProgramFiles(x86)}) {
        $loCandidates += (Join-Path ${env:ProgramFiles(x86)} "LibreOffice\program")
    }
    $loProg = $loCandidates | Where-Object { $_ -and (Test-Path (Join-Path $_ "soffice.exe")) } | Select-Object -First 1
}
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
if (-not $userPath) { $userPath = "" }
$candidates = @()
if ($popplerBin) { $candidates += $popplerBin }
if ($loProg -and (Test-Path $loProg)) { $candidates += $loProg }
$toAdd = $candidates | Where-Object { $_ -and ($userPath -notlike "*$_*") }
if ($toAdd.Count -gt 0) {
    $newPath = ($userPath.TrimEnd(";") + ";" + ($toAdd -join ";")).TrimStart(";")
    [Environment]::SetEnvironmentVariable("Path", $newPath, "User")
    $env:Path = "$env:Path;" + ($toAdd -join ";")
    Write-Host "Updated User PATH with: $($toAdd -join ', ')"
}

# 3. Offline Python .venv + wheels_win64
$venvDir = Join-Path $PackageRoot ".venv"
$venvPy = Join-Path $venvDir "Scripts\python.exe"
if (-not $SkipPython) {
    Write-Host "[4/5] Provisioning offline Python .venv at $venvDir..."
    if (-not (Test-Path $venvPy)) {
        python -m venv $venvDir
        if ($LASTEXITCODE -ne 0) { throw "python -m venv failed with exit code $LASTEXITCODE" }
    }
    $wheelsDir = Join-Path $PackageRoot "wheels_win64"
    $reqFile = Join-Path $PackageRoot "requirements.txt"
    if (Test-Path $wheelsDir) {
        & $venvPy -m pip install --no-index --find-links $wheelsDir -r $reqFile
    } else {
        & $venvPy -m pip install -r $reqFile
    }
    if ($LASTEXITCODE -ne 0) { throw "pip install failed with exit code $LASTEXITCODE" }
    & $venvPy -c "import defusedxml, yaml, pptx, lxml, PIL, xlsxwriter; print('PY_DEPS_OK')"
    if ($LASTEXITCODE -ne 0) { throw "Python dependency import check failed with exit code $LASTEXITCODE" }
} else {
    Write-Host "[4/5] Skipping Python .venv setup."
}

# 4. PPT_EXPERT_ENGINE_ROOT & DSH Skill sync
Write-Host "[5/5] Configuring PPT_EXPERT_ENGINE_ROOT and syncing DSH Skill..."
[Environment]::SetEnvironmentVariable("PPT_EXPERT_ENGINE_ROOT", $PackageRoot, "User")
$env:PPT_EXPERT_ENGINE_ROOT = $PackageRoot

if (-not $SkipDshSkill) {
    $skillSrc = Join-Path $PackageRoot "skills\ppt-expert\SKILL.md"
    if (Test-Path $skillSrc) {
        $skillDstDir = Join-Path $env:USERPROFILE ".dsh\skills\ppt-expert"
        New-Item -ItemType Directory -Force -Path $skillDstDir | Out-Null
        Copy-Item -Force -Path $skillSrc -Destination (Join-Path $skillDstDir "SKILL.md")
    }
}

# 5. Final smoke verification
if (Test-Path $venvPy) {
    & $venvPy -m ppt_expert_engine.cli list-assets | Out-Null
}
Write-Host "DSH Presentation Expert Windows offline setup complete."
Write-Host "Next: install local-ppt-expert-full-0.1.0.tgz in DSH Desktop (or link $PackageRoot)."
