<#
.SYNOPSIS
  Portable Windows installer for Global SPFx CLI.
.DESCRIPTION
  Installs bin/, templates/, and documentation into a chosen directory,
  validates Node.js and pnpm, configures the shared pnpm store, and adds
  the CLI bin directory to the Windows User PATH.
  Never overwrites an existing installation without -Force.
#>
[CmdletBinding()]
param(
  [string]$InstallDir = "",
  [switch]$Force
)

$ErrorActionPreference = "Stop"

Write-Host "=== Global SPFx Installer ===" -ForegroundColor Cyan

# 1. Validate Node.js (>= 22.14.0)
if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  Write-Error "Node.js is required (>= 22.14.0) and was not found on PATH."
  exit 1
}
$nodeVerRaw = (node -v).Trim().TrimStart("v")
$nodeVer = [Version]$nodeVerRaw
if ($nodeVer -lt [Version]"22.14.0") {
  Write-Warning "Detected Node.js v$nodeVerRaw. SPFx 1.22+/1.24+ recommends Node.js >= 22.14.0."
} else {
  Write-Host "[OK] Node.js v$nodeVerRaw" -ForegroundColor Green
}

# 2. Validate pnpm
if (-not (Get-Command pnpm -ErrorAction SilentlyContinue)) {
  Write-Error "pnpm is required and was not found on PATH. Install with: npm install -g pnpm"
  exit 1
}
$pnpmVer = (pnpm -v).Trim()
Write-Host "[OK] pnpm $pnpmVer" -ForegroundColor Green

# 3. Choose install directory (supports spaces)
if ([string]::IsNullOrWhiteSpace($InstallDir)) {
  $defaultDir = if (Test-Path "D:\") { "D:\GlobalSPFx" } else { Join-Path $env:LOCALAPPDATA "GlobalSPFx" }
  $inputDir = Read-Host "Install directory [$defaultDir]"
  $InstallDir = if ([string]::IsNullOrWhiteSpace($inputDir)) { $defaultDir } else { $inputDir.Trim('"') }
}

$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)
$SourceDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$BinDir = Join-Path $InstallDir "bin"
$StoreDir = Join-Path $InstallDir "pnpm-store"

Write-Host "Target directory: $InstallDir"

# 4. Refuse to overwrite existing installation without -Force
if ((Test-Path -LiteralPath $BinDir) -and -not $Force) {
  $confirm = Read-Host "Existing installation found at '$InstallDir'. Overwrite bin/ and templates/? [y/N]"
  if ($confirm -notin @("y", "Y", "yes", "YES")) {
    Write-Host "Aborted without modifying existing installation." -ForegroundColor Yellow
    exit 0
  }
}

# 5. Create directories and copy CLI + templates (leave pnpm-store untouched)
New-Item -ItemType Directory -Force -Path $InstallDir, $BinDir, $StoreDir | Out-Null

Copy-Item -LiteralPath (Join-Path $SourceDir "bin\global-spfx.mjs") -Destination (Join-Path $BinDir "global-spfx.mjs") -Force
Copy-Item -LiteralPath (Join-Path $SourceDir "bin\global-spfx.cmd") -Destination (Join-Path $BinDir "global-spfx.cmd") -Force

$srcTemplates = Join-Path $SourceDir "templates"
$dstTemplates = Join-Path $InstallDir "templates"
if (Test-Path -LiteralPath $dstTemplates) {
  Copy-Item -Path "$srcTemplates\*" -Destination $dstTemplates -Recurse -Force
} else {
  Copy-Item -LiteralPath $srcTemplates -Destination $dstTemplates -Recurse -Force
}

foreach ($doc in @("README.md", "LICENSE")) {
  $docSrc = Join-Path $SourceDir $doc
  if (Test-Path -LiteralPath $docSrc) {
    Copy-Item -LiteralPath $docSrc -Destination (Join-Path $InstallDir $doc) -Force
  }
}
Write-Host "[OK] Installed CLI and templates to $InstallDir" -ForegroundColor Green

# 6. Configure shared pnpm store
pnpm config set store-dir "$StoreDir"
Write-Host "[OK] Configured pnpm store-dir: $StoreDir" -ForegroundColor Green

# 7. Add bin directory to Windows User PATH (idempotent)
$currentUserPath = [Environment]::GetEnvironmentVariable("Path", "User")
$parts = @($currentUserPath -split ";" | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
$alreadyInPath = $parts | Where-Object { $_.TrimEnd("\").ToLowerInvariant() -eq $BinDir.TrimEnd("\").ToLowerInvariant() }
if (-not $alreadyInPath) {
  $newPath = ($parts + $BinDir) -join ";"
  [Environment]::SetEnvironmentVariable("Path", $newPath, "User")
  Write-Host "[OK] Added '$BinDir' to Windows User PATH." -ForegroundColor Green
} else {
  Write-Host "[OK] '$BinDir' is already on Windows User PATH." -ForegroundColor Green
}

Write-Host ""
Write-Host "Installation complete! Open a new terminal and run:" -ForegroundColor Cyan
Write-Host "  global-spfx doctor"
Write-Host "  global-spfx create MyProject"
