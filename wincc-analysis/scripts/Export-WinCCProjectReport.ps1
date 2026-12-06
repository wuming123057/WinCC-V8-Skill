<#
.SYNOPSIS
Generates a comprehensive Markdown audit report for a WinCC V8 project's picture inventory, hierarchy, and navigation flow.

.DESCRIPTION
Combines Tier 1 (inventory, sizes, backups, GraCS.ini start picture) and Tier 2 (picture windows, script calls,
reachability, orphan detection, Mermaid diagram) into a formatted Markdown report.

Runs strictly read-only and offline: does not connect to WinCC or modify any project file.
Enforces safety rule: output report must be written outside the WinCC project directory.

.EXAMPLE
powershell.exe -NoProfile -File Export-WinCCProjectReport.ps1 -ProjectFile "C:\Project\Demo\Demo.mcp" -OutputPath "D:\Reports\Demo-Audit.md"
#>
[CmdletBinding(DefaultParameterSetName = 'ProjectFile')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'ProjectFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ProjectFile,

    [Parameter(ParameterSetName = 'ProjectFile')]
    [string]$OwnName,

    [Parameter(Mandatory = $true, ParameterSetName = 'GraCSFolder')]
    [ValidateNotNullOrEmpty()]
    [string]$GraCSFolder,

    [Parameter(ParameterSetName = 'GraCSFolder')]
    [string]$StartPicture,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [string]$ReportTitle = "WinCC V8 Project Picture Structure & Navigation Audit Report",

    [switch]$GroupByRole
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Format-Code([string]$Text) {
    if ([string]::IsNullOrEmpty($Text)) { return '-' }
    return '`' + $Text + '`'
}

$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$pathsScript = Join-Path $scriptDir '..\..\wincc-operations\scripts\Get-WinCCProjectPaths.ps1'
$navScript = Join-Path $scriptDir 'Get-WinCCPictureNavigation.ps1'
$treeScript = Join-Path $scriptDir 'Get-WinCCPictureTree.ps1'

$targetGraCS = $GraCSFolder
$targetStart = $StartPicture
$projectDir = $null
$projName = "WinCC Project"

if ($PSCmdlet.ParameterSetName -eq 'ProjectFile') {
    if (-not (Test-Path -LiteralPath $pathsScript)) {
        throw "Get-WinCCProjectPaths.ps1 not found at '$pathsScript'."
    }
    $args = @{ ProjectFile = $ProjectFile }
    if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $args['OwnName'] = $OwnName }
    $paths = & $pathsScript @args

    $targetGraCS = $paths.PictureFolder
    $targetStart = $paths.BasePicture
    $projectDir = $paths.ProjectDirectory
    $projName = [IO.Path]::GetFileNameWithoutExtension($ProjectFile)
}
else {
    $projectDir = Split-Path -Path (Resolve-Path $targetGraCS).Path -Parent
}

# Assert OutputPath is outside project folder
$outFull = [IO.Path]::GetFullPath($OutputPath)
if (-not [string]::IsNullOrWhiteSpace($projectDir)) {
    $projFull = [IO.Path]::GetFullPath($projectDir).TrimEnd('\') + '\'
    if ($outFull.StartsWith($projFull, [StringComparison]::OrdinalIgnoreCase)) {
        throw "-OutputPath '$outFull' is inside the WinCC project folder '$projFull'. Analysis output must be written outside the project."
    }
}

$parentDir = Split-Path -Path $outFull -Parent
if (-not (Test-Path -LiteralPath $parentDir)) {
    [void](New-Item -ItemType Directory -Path $parentDir -Force)
}

# Collect Tier 1 file-system inventory metrics (sizes, backups, timestamps, folders)
$gracsRoot = [IO.Path]::GetFullPath($targetGraCS).TrimEnd('\') + '\'
$allFiles = @(Get-ChildItem -LiteralPath $targetGraCS -Recurse -File -ErrorAction Stop)
$backupSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($f in $allFiles) {
    if ($f.Extension -ieq '.sav') {
        [void]$backupSet.Add($f.FullName)
    }
}
$inventoryByRel = @{}
$folderSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
[long]$totalBytes = 0
foreach ($f in $allFiles) {
    if ($f.Extension -ieq '.pdl') {
        $rel = $f.FullName.Substring($gracsRoot.Length)
        $folder = Split-Path -Path $rel -Parent
        if ([string]::IsNullOrEmpty($folder)) { $folder = '.' }
        [void]$folderSet.Add($folder)
        $totalBytes += [long]$f.Length
        $savPath = [IO.Path]::ChangeExtension($f.FullName, '.sav')
        $inventoryByRel[$rel.ToLowerInvariant()] = [pscustomobject]@{
            SizeBytes        = [long]$f.Length
            SizeKB           = [math]::Round($f.Length / 1KB, 2)
            HasBackup        = $backupSet.Contains($savPath)
            LastWriteTimeUtc = $f.LastWriteTimeUtc.ToString('yyyy-MM-dd HH:mm:ss')
            Folder           = $folder
        }
    }
}
$totalSizeKB = [math]::Round($totalBytes / 1KB, 2)
$backupCount = $backupSet.Count
$folderCount = $folderSet.Count

# Run Navigation Analysis and Picture Tree
$navParams = @{
    PictureFolder = $targetGraCS
    StartPicture = $targetStart
}
$navRaw = & $navScript @navParams
$navReport = $navRaw | ConvertFrom-Json
$treeParams = @{
    PictureFolder = $targetGraCS
    StartPicture = $targetStart
}
if ($GroupByRole) { $treeParams['GroupByRole'] = $true }
$treeReport = (& $treeScript @treeParams) | ConvertFrom-Json

# Build Markdown lines using single-quoted strings where appropriate
$lines = [System.Collections.Generic.List[string]]::new()
$lines.Add("# $ReportTitle")
$lines.Add('')
$lines.Add('> [!NOTE]')
$lines.Add('> Generated offline by `wincc-analysis`. Read-only analysis of `.pdl` files, `GraCS.ini`, and WinCC V8 companion `.json` artifacts.')
$lines.Add('')
$lines.Add('## 1. Project Summary')
$lines.Add('')
$lines.Add('| Item | Value |')
$lines.Add('|---|---|')
$lines.Add("| **Report Date** | $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') |")
$lines.Add("| **Project Directory** | $(Format-Code $projectDir) |")
$lines.Add("| **GraCS Folder** | $(Format-Code $targetGraCS) |")
$lines.Add("| **Start Picture (BasePicture)** | $(Format-Code $navReport.StartPicture) |")
$lines.Add("| **Total Pictures (.pdl)** | $($navReport.TotalPictures) |")
$lines.Add("| **Folders Containing Pictures** | $folderCount |")
$lines.Add("| **Total Picture Size** | $totalSizeKB KB |")
$lines.Add("| **Backup Files (.sav)** | $backupCount |")
$lines.Add("| **Reachable Pictures** | $($navReport.ReachablePictures) |")
$lines.Add("| **Orphan Pictures (Unreachable)** | $(@($navReport.OrphanPictures).Count) |")
$lines.Add("| **Unresolved References** | $(@($navReport.UnresolvedReferences).Count) |")
$lines.Add('')

$lines.Add('## 2. Navigation Architecture Diagram')
$lines.Add('')
$lines.Add('Grouped by `GraCS` subfolder. Solid arrows (`-->`) are **read** from WinCC V8 companion JSON (`PictureWindow` / `DirectConnection`); dashed arrows (`-.->`) are **inferred** from script or `.pdl` references:')
$lines.Add('')
$lines.Add('```mermaid')
$lines.Add($treeReport.ArchitectureMermaid)
$lines.Add('```')
$lines.Add('')
$lines.Add('### Offline Picture Tree')
$lines.Add('')
$lines.Add('```text')
$lines.Add($treeReport.TextTree)
$lines.Add('```')
$lines.Add('')

$lines.Add('## 3. Picture Navigation Links')
$lines.Add('')
if (@($navReport.Edges).Count -gt 0) {
    $lines.Add('| Source Picture | Target Picture | Link Mechanism | Object Name | Evidence | Status |')
    $lines.Add('|---|---|---|---|---|---|')
    foreach ($edge in $navReport.Edges) {
        $statusStr = if ($edge.IsResolved) { 'Resolved' } else { '**UNRESOLVED (Dead Link)**' }
        $fromStr = Format-Code $edge.From
        $toStr = Format-Code $edge.To
        $kindStr = Format-Code $edge.Kind
        $evStr = Format-Code $edge.Evidence
        $objStr = Format-Code $edge.ObjectName
        $lines.Add("| $fromStr | $toStr | $kindStr | $objStr | $evStr | $statusStr |")
    }
}
else {
    $lines.Add('*No navigation links or picture window bindings were detected in the project.*')
}
$lines.Add('')

$lines.Add('## 4. Picture Inventory & Health')
$lines.Add('')
$lines.Add('| Picture (Relative to GraCS) | Size (KB) | Backup (.sav) | Last Modified (UTC) | Role | Reachability |')
$lines.Add('|---|---|---|---|---|---|')
foreach ($pic in $navReport.Pictures) {
    $role = if ($pic.IsStartPicture) { '**Start Picture**' } else { 'Normal' }
    $reach = if ($pic.IsStartPicture) { 'Root (Reachable)' } elseif ($pic.IsReachable) { 'Reachable' } else { '**Orphan (Unreachable)**' }
    $relStr = Format-Code $pic.RelativePath
    $meta = $inventoryByRel[$pic.RelativePath.ToLowerInvariant()]
    $sizeStr = if ($meta) { "$($meta.SizeKB)" } else { '-' }
    $bakStr = if ($meta -and $meta.HasBackup) { 'Yes' } else { 'No' }
    $modStr = if ($meta) { $meta.LastWriteTimeUtc } else { '-' }
    $lines.Add("| $relStr | $sizeStr | $bakStr | $modStr | $role | $reach |")
}
$lines.Add('')

$navWarnings = @()
if ($navReport.PSObject.Properties['Warnings'] -and $navReport.Warnings) {
    $navWarnings = @($navReport.Warnings)
}

if (@($navReport.OrphanPictures).Count -gt 0 -or @($navReport.UnresolvedReferences).Count -gt 0 -or $navWarnings.Count -gt 0) {
    $lines.Add('## 5. Audit Warnings')
    $lines.Add('')
    if (@($navReport.OrphanPictures).Count -gt 0) {
        $lines.Add('### Orphan Pictures (Never Referenced)')
        $lines.Add('> [!WARNING]')
        $lines.Add('> The following pictures are not reachable from the start picture. Verify if they are obsolete, popups opened dynamically by tag values, or opened by external systems:')
        $lines.Add('')
        foreach ($orph in $navReport.OrphanPictures) {
            $lines.Add("- $(Format-Code $orph.RelativePath)")
        }
        $lines.Add('')
    }
    if (@($navReport.UnresolvedReferences).Count -gt 0) {
        $lines.Add('### Unresolved Target References (Dead Links)')
        $lines.Add('> [!CAUTION]')
        $lines.Add('> The following pictures are referenced in scripts or windows but do NOT exist in GraCS:')
        $lines.Add('')
        foreach ($unres in $navReport.UnresolvedReferences) {
            $lines.Add("- Target: $(Format-Code $unres.To) (Referenced by $(Format-Code $unres.From) via $(Format-Code $unres.Kind))")
        }
        $lines.Add('')
    }
    if ($navWarnings.Count -gt 0) {
        $lines.Add('### Scanner Warnings')
        $lines.Add('')
        foreach ($warn in $navWarnings) {
            $lines.Add("- $warn")
        }
        $lines.Add('')
    }
}

$mdContent = $lines -join "`n"
Set-Content -LiteralPath $outFull -Value $mdContent -Encoding UTF8

$result = [pscustomobject]@{
    Status = 'Success'
    ReportPath = $outFull
    TotalPictures = $navReport.TotalPictures
    FolderCount = $folderCount
    TotalSizeKB = $totalSizeKB
    BackupCount = $backupCount
    ReachablePictures = $navReport.ReachablePictures
    OrphanCount = @($navReport.OrphanPictures).Count
    UnresolvedCount = @($navReport.UnresolvedReferences).Count
    WarningCount = $navWarnings.Count
}
Write-Output ($result | ConvertTo-Json -Depth 5)
