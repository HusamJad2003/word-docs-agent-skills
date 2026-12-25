[CmdletBinding()]
param(
    [string]$TargetDir = "$HOME\.gemini\config\skills",
    [switch]$Lean,
    [switch]$Force,
    [switch]$DryRun
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
$SkillsSrc = Join-Path $RepoRoot "skills"
$PdfSrc = Join-Path $RepoRoot "docs\word-docs-agent-skills_Guide.pdf"

$orchName = "word-docs-orchestrator"
$dirs = Get-ChildItem -Path $SkillsSrc -Directory | Sort-Object @{Expression={ $_.Name -ne $orchName }}, Name
$installed = 0; $skipped = 0; $invalid = 0

Write-Host "word-docs-agent-skills Installer"
Write-Host "  Source     : $SkillsSrc"
Write-Host "  Target     : $TargetDir"
Write-Host "  Discovered : $($dirs.Count) skill folders"
Write-Host "  Profile    : $(if ($Lean) { 'LEAN (1 orchestrator + nested specialists)' } else { 'FULL (all standalone)' })"
Write-Host "  Mode       : $(if ($DryRun) { 'DRY-RUN' } else { 'INSTALL' })"
Write-Host ""

if (-not $DryRun -and -not (Test-Path $TargetDir)) {
    New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
}

foreach ($d in $dirs) {
    $sm = Join-Path $d.FullName "SKILL.md"
    if (-not (Test-Path $sm)) { $invalid++; Write-Warning "Missing SKILL.md: $($d.Name)"; continue }

    if ($Lean -and $d.Name -ne $orchName) {
        $dest = Join-Path $TargetDir "$orchName\specialists\$($d.Name)"
    } else {
        $dest = Join-Path $TargetDir $d.Name
    }

    if ((Test-Path $dest) -and -not $Force) {
        $skipped++; Write-Host "  [SKIP] Exists: $dest"; continue
    }
    if ($DryRun) {
        Write-Host "  [DRY-RUN] Would install: $($d.Name) -> $dest"
        $installed++
    } else {
        if (Test-Path $dest) { Remove-Item -Path $dest -Recurse -Force }
        New-Item -ItemType Directory -Path (Split-Path -Parent $dest) -Force | Out-Null
        Copy-Item -Path $d.FullName -Destination $dest -Recurse -Force
        Write-Host "  [OK] Installed: $($d.Name) -> $dest"
        $installed++
    }
}

# Copy mandatory EN PDF guide
if (Test-Path $PdfSrc) {
    $pdfSize = (Get-Item $PdfSrc).Length
    if ($pdfSize -lt 10240) { throw "Guide PDF too small/corrupt: $PdfSrc" }
    $pdfDest = Join-Path $TargetDir "word-docs-agent-skills_Guide.pdf"
    if ($DryRun) {
        Write-Host "  [DRY-RUN] Would copy Guide PDF ($([math]::Round($pdfSize/1MB,2)) MB) -> $pdfDest"
    } else {
        Copy-Item -Path $PdfSrc -Destination $pdfDest -Force
        Write-Host "  [OK] Guide PDF verified -> $pdfDest ($([math]::Round($pdfSize/1MB,2)) MB)"
    }
} else {
    Write-Warning "Guide PDF not yet generated: $PdfSrc"
}

Write-Host ""
Write-Host "Summary: $installed $(if ($DryRun) { 'planned' } else { 'installed' }), $skipped skipped, $invalid invalid (total: $($dirs.Count))."
