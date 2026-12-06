<#
.SYNOPSIS
Orchestrates automated WinCC screen generation from confirmed CAD layout.

.DESCRIPTION
1. Reads confirmed_layout.json (from wincc-cad-parser / editor.html).
2. Calls build_schema.py to transform coordinates and generate a Schema 1 manifest.
3. Cascades directly to wincc-engineering (New-WinCCGrafexeObject.ps1) to validate or apply the manifest.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File Invoke-WinCCAutoDraw.ps1 `
  -ConfirmedLayout ".\confirmed_layout.json" -TargetPicture "ProcessOverview.pdl" -ValidateOnly
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ConfirmedLayout,

    [string]$TargetPicture = 'ProcessOverview.pdl',

    [switch]$NewPicture,

    [int]$CanvasWidth = 1920,

    [int]$CanvasHeight = 1080,

    [string]$OutputManifest,

    [switch]$ValidateOnly,

    [switch]$PreflightOnly,

    [string]$ApprovedPreflightPath,

    [switch]$ConfirmedTagDependencies
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$rootDir = (Resolve-Path (Join-Path $scriptDir '..\..')).Path

$layoutFull = (Resolve-Path $ConfirmedLayout).Path
if (-not (Test-Path -LiteralPath $layoutFull -PathType Leaf)) {
    throw "Confirmed layout file not found at '$layoutFull'."
}

if ([string]::IsNullOrWhiteSpace($OutputManifest)) {
    $OutputManifest = Join-Path (Split-Path -Path $layoutFull -Parent) 'manifest-schema1-generated.json'
}
$manifestFull = [System.IO.Path]::GetFullPath($OutputManifest)

# 1. Invoke build_schema.py to generate Schema 1 manifest
$pythonScript = Join-Path $scriptDir 'build_schema.py'
$picMode = if ($NewPicture) { 'new' } else { 'active' }

$pyArgs = @(
    'run',
    'python',
    $pythonScript,
    '--confirmed-layout', $layoutFull,
    '--output-manifest', $manifestFull,
    '--picture-name', $TargetPicture,
    '--picture-mode', $picMode,
    '--canvas-width', $CanvasWidth,
    '--canvas-height', $CanvasHeight
)

$pyOut = uv @pyArgs 2>&1
if ($LASTEXITCODE -ne 0) {
    throw "Schema generation failed: $($pyOut -join "`n")"
}

# 2. Invoke wincc-engineering to validate or execute
$engineeringScript = Join-Path $rootDir 'wincc-engineering\scripts\New-WinCCGrafexeObject.ps1'
if (-not (Test-Path -LiteralPath $engineeringScript -PathType Leaf)) {
    throw "wincc-engineering executor not found at '$engineeringScript'."
}

$engArgs = @{
    ManifestPath = $manifestFull
}
if ($ValidateOnly) { $engArgs['ValidateOnly'] = $true }
if ($PreflightOnly) { $engArgs['PreflightOnly'] = $true }
if (-not [string]::IsNullOrEmpty($ApprovedPreflightPath)) { $engArgs['ApprovedPreflightPath'] = $ApprovedPreflightPath }
if ($ConfirmedTagDependencies) { $engArgs['ConfirmedTagDependencies'] = $true }

$result = & $engineeringScript @engArgs
return $result
