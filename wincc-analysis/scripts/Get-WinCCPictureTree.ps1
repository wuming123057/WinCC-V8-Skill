<#
.SYNOPSIS
Builds a read-only offline Picture Tree (folder hierarchy + navigation/PictureWindow hierarchy tree) for a WinCC V8 project.

.DESCRIPTION
Constructs two complementary offline trees from <project>\GraCS without opening pictures, using COM, or querying the
undocumented WinCC Picture Tree Manager (PTM) SQL database:
1. FolderTree (Evidence: read): exact directory hierarchy of all .pdl files under GraCS, with start-picture, size, and .sav backup flags.
2. NavigationTree & DisconnectedTrees (Evidence: read for companion JSON PictureWindow/DirectConnection; inferred for script/PDL references):
   cycle-safe spanning trees rooted at the start picture (BasePicture) and any disconnected entry pictures (such as Tablet views).

Refuses to write -OutputPath inside the WinCC project folder.

.EXAMPLE
powershell.exe -NoProfile -File .\wincc-analysis\scripts\Get-WinCCPictureTree.ps1 -ProjectFile "C:\Project\Demo\Demo.mcp" -AsTree
powershell.exe -NoProfile -File .\wincc-analysis\scripts\Get-WinCCPictureTree.ps1 -PictureFolder "C:\Project\Demo\GraCS" -StartPicture "Start.pdl"
#>
[CmdletBinding(DefaultParameterSetName = 'PictureFolder')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'PictureFolder')]
    [ValidateNotNullOrEmpty()]
    [string]$PictureFolder,

    [Parameter(Mandatory = $true, ParameterSetName = 'ProjectFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ProjectFile,

    [Parameter(ParameterSetName = 'ProjectFile')]
    [string]$OwnName,

    [string]$StartPicture,

    [string]$OutputPath,

    [switch]$AsTree,

    [switch]$AsMermaid,

    [switch]$GroupByRole
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$navScript = Join-Path $scriptDir 'Get-WinCCPictureNavigation.ps1'
$pathsScript = Join-Path $scriptDir '..\..\wincc-operations\scripts\Get-WinCCProjectPaths.ps1'

$targetGraCS = $PictureFolder
$targetStart = $StartPicture
$projectDir = $null

if ($PSCmdlet.ParameterSetName -eq 'ProjectFile') {
    if (Test-Path -LiteralPath $pathsScript -PathType Leaf) {
        $pathArgs = @{ ProjectFile = $ProjectFile }
        if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $pathArgs['OwnName'] = $OwnName }
        $paths = & $pathsScript @pathArgs
        $targetGraCS = $paths.PictureFolder
        $projectDir = $paths.ProjectDirectory
        if ([string]::IsNullOrWhiteSpace($targetStart) -and -not [string]::IsNullOrWhiteSpace($paths.BasePicture)) {
            $targetStart = $paths.BasePicture
        }
    }
    else {
        $projectDir = Split-Path -Path (Resolve-Path $ProjectFile).Path -Parent
        $targetGraCS = Join-Path $projectDir 'GraCS'
    }
}
else {
    $resolvedGraCS = (Resolve-Path -LiteralPath $targetGraCS).Path
    $targetGraCS = $resolvedGraCS
    $projectDir = Split-Path -Path $resolvedGraCS -Parent
}

if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    $outFull = [IO.Path]::GetFullPath($OutputPath)
    if (-not [string]::IsNullOrWhiteSpace($projectDir)) {
        $projFull = [IO.Path]::GetFullPath($projectDir).TrimEnd('\') + '\'
        if ($outFull.StartsWith($projFull, [StringComparison]::OrdinalIgnoreCase)) {
            throw "-OutputPath '$outFull' is inside the WinCC project folder '$projFull'. Analysis output must be written outside the project."
        }
    }
}

# 1. Run Tier 2 navigation analysis offline
$navArgs = @{ PictureFolder = $targetGraCS }
if (-not [string]::IsNullOrWhiteSpace($targetStart)) { $navArgs['StartPicture'] = $targetStart }
$navReport = (& $navScript @navArgs) | ConvertFrom-Json

# 2. Collect file metadata for FolderTree (Evidence: read)
$gracsRoot = [IO.Path]::GetFullPath($targetGraCS).TrimEnd('\') + '\'
$allFiles = @(Get-ChildItem -LiteralPath $targetGraCS -Recurse -File -ErrorAction Stop)
$backupSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($f in $allFiles) {
    if ($f.Extension -ieq '.sav') {
        [void]$backupSet.Add($f.FullName)
    }
}

$picMeta = @{}
foreach ($f in $allFiles) {
    if ($f.Extension -ieq '.pdl') {
        $rel = $f.FullName.Substring($gracsRoot.Length)
        $savPath = [IO.Path]::ChangeExtension($f.FullName, '.sav')
        $picMeta[$rel.ToLowerInvariant()] = [pscustomobject]@{
            RelativePath = $rel
            Name         = $f.Name
            SizeKB       = [math]::Round($f.Length / 1KB, 2)
            HasBackup    = $backupSet.Contains($savPath)
        }
    }
}

$startRel = if ($navReport.StartPicture) { [string]$navReport.StartPicture } else { $null }

function New-FolderNode {
    param([string]$Name, [string]$RelativePath)
    return @{
        Name         = $Name
        RelativePath = $RelativePath
        Kind         = 'Folder'
        Evidence     = 'read'
        SubFolders   = [ordered]@{}
        Pictures     = [System.Collections.Generic.List[pscustomobject]]::new()
    }
}

$folderRoot = New-FolderNode -Name 'GraCS' -RelativePath '.'
foreach ($p in ($navReport.Pictures | Sort-Object RelativePath)) {
    $rel = [string]$p.RelativePath
    $parts = $rel.Split('\')
    $curr = $folderRoot
    $accPath = ''
    for ($i = 0; $i -lt ($parts.Length - 1); $i++) {
        $seg = $parts[$i]
        $accPath = if ([string]::IsNullOrEmpty($accPath)) { $seg } else { "$accPath\$seg" }
        $segKey = $seg.ToLowerInvariant()
        if (-not $curr.SubFolders.Contains($segKey)) {
            $curr.SubFolders[$segKey] = New-FolderNode -Name $seg -RelativePath $accPath
        }
        $curr = $curr.SubFolders[$segKey]
    }
    $meta = $picMeta[$rel.ToLowerInvariant()]
    $curr.Pictures.Add([pscustomobject]@{
        Name           = $parts[$parts.Length - 1]
        RelativePath   = $rel
        Kind           = 'Picture'
        IsStartPicture = [bool]$p.IsStartPicture
        SizeKB         = $(if ($meta) { $meta.SizeKB } else { 0 })
        HasBackup      = $(if ($meta) { $meta.HasBackup } else { $false })
        Evidence       = 'read'
    })
}

function Convert-FolderNodeToObject {
    param([hashtable]$Node)
    $children = [System.Collections.Generic.List[pscustomobject]]::new()
    $totalCount = $Node.Pictures.Count
    foreach ($subKey in ($Node.SubFolders.Keys | Sort-Object)) {
        $subObj = Convert-FolderNodeToObject -Node $Node.SubFolders[$subKey]
        $totalCount += $subObj.PictureCount
        $children.Add($subObj)
    }
    foreach ($picObj in ($Node.Pictures | Sort-Object Name)) {
        $children.Add($picObj)
    }
    return [pscustomobject]@{
        Name         = $Node.Name
        RelativePath = $Node.RelativePath
        Kind         = 'Folder'
        Evidence     = 'read'
        PictureCount = $totalCount
        Children     = @($children)
    }
}

$folderTree = Convert-FolderNodeToObject -Node $folderRoot

# 3. Build Navigation & PictureWindow Hierarchy Trees (cycle-safe)
$kindPriority = @{
    'PictureWindow'        = 1
    'DirectConnection'     = 2
    'PictureTreeContainer' = 3
    'PictureTreeNode'      = 3
    'PictureTreeChild'     = 3
    'OpenPicture'          = 4
    'ScreenName'           = 5
    'ReferencedPdl'        = 6
}

$outgoingMap = @{}
$incomingCount = @{}
foreach ($p in $navReport.Pictures) {
    $k = ([string]$p.RelativePath).ToLowerInvariant()
    $outgoingMap[$k] = [System.Collections.Generic.Dictionary[string, pscustomobject]]::new([StringComparer]::OrdinalIgnoreCase)
    $incomingCount[$k] = 0
}

foreach ($edge in @($navReport.Edges | Where-Object { $_.IsResolved })) {
    $fromKey = ([string]$edge.From).ToLowerInvariant()
    $toKey = ([string]$edge.To).ToLowerInvariant()
    if (-not $outgoingMap.ContainsKey($fromKey) -or -not $outgoingMap.ContainsKey($toKey)) { continue }

    $newPrio = if ($kindPriority.ContainsKey($edge.Kind)) { $kindPriority[$edge.Kind] } else { 99 }
    if ($outgoingMap[$fromKey].ContainsKey($toKey)) {
        $existing = $outgoingMap[$fromKey][$toKey]
        $oldPrio = if ($kindPriority.ContainsKey($existing.Kind)) { $kindPriority[$existing.Kind] } else { 99 }
        if ($newPrio -lt $oldPrio) {
            $outgoingMap[$fromKey][$toKey] = $edge
        }
    }
    else {
        $outgoingMap[$fromKey][$toKey] = $edge
        $incomingCount[$toKey]++
    }
}

$relByKey = @{}
foreach ($p in $navReport.Pictures) {
    $relByKey[([string]$p.RelativePath).ToLowerInvariant()] = [string]$p.RelativePath
}

function Build-NavTreeNode {
    param(
        [string]$PictureRel,
        [string]$EdgeKind,
        [string]$ObjectName,
        [string]$Evidence,
        [int]$Depth,
        [System.Collections.Generic.HashSet[string]]$Ancestors,
        [System.Collections.Generic.HashSet[string]]$GlobalVisited
    )

    $key = $PictureRel.ToLowerInvariant()
    [void]$GlobalVisited.Add($key)

    $children = [System.Collections.Generic.List[pscustomobject]]::new()
    if ($outgoingMap.ContainsKey($key)) {
        $orderedEdges = @($outgoingMap[$key].Values | Sort-Object @{ Expression = { if ($kindPriority.ContainsKey($_.Kind)) { $kindPriority[$_.Kind] } else { 99 } } }, To)
        foreach ($e in $orderedEdges) {
            $childRel = [string]$e.To
            $childKey = $childRel.ToLowerInvariant()
            if ($Ancestors.Contains($childKey)) {
                $children.Add([pscustomobject]@{
                    Picture        = $childRel
                    IsStartPicture = ($startRel -and $childRel -ieq $startRel)
                    EdgeKind       = [string]$e.Kind
                    ObjectName     = [string]$e.ObjectName
                    Evidence       = [string]$e.Evidence
                    Depth          = $Depth + 1
                    IsCycle        = $true
                    Children       = @()
                })
            }
            else {
                $nextAncestors = [System.Collections.Generic.HashSet[string]]::new($Ancestors, [StringComparer]::OrdinalIgnoreCase)
                [void]$nextAncestors.Add($childKey)
                $childNode = Build-NavTreeNode -PictureRel $childRel -EdgeKind ([string]$e.Kind) -ObjectName ([string]$e.ObjectName) -Evidence ([string]$e.Evidence) -Depth ($Depth + 1) -Ancestors $nextAncestors -GlobalVisited $GlobalVisited
                $children.Add($childNode)
            }
        }
    }

    return [pscustomobject]@{
        Picture        = $PictureRel
        IsStartPicture = ($startRel -and $PictureRel -ieq $startRel)
        EdgeKind       = $EdgeKind
        ObjectName     = $ObjectName
        Evidence       = $Evidence
        Depth          = $Depth
        IsCycle        = $false
        Children       = @($children)
    }
}

$globalVisited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$navigationTree = $null
if (-not [string]::IsNullOrWhiteSpace($startRel)) {
    $anc = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    [void]$anc.Add($startRel.ToLowerInvariant())
    $navigationTree = Build-NavTreeNode -PictureRel $startRel -EdgeKind 'StartPicture' -ObjectName '' -Evidence 'read' -Depth 0 -Ancestors $anc -GlobalVisited $globalVisited
}

# Build DisconnectedTrees for unreachable pictures that have outgoing edges (e.g., secondary/tablet entry points)
$disconnectedTrees = [System.Collections.Generic.List[pscustomobject]]::new()
$disconnectedCandidates = @($navReport.Pictures | Sort-Object RelativePath | Where-Object {
    $k = ([string]$_.RelativePath).ToLowerInvariant()
    (-not $globalVisited.Contains($k)) -and ($outgoingMap[$k].Count -gt 0)
})
# Prefer root candidates (no incoming edges from other unreachable nodes)
$disconnectedRoots = @($disconnectedCandidates | Where-Object { $incomingCount[([string]$_.RelativePath).ToLowerInvariant()] -eq 0 })
foreach ($cand in @($disconnectedRoots + $disconnectedCandidates)) {
    $k = ([string]$cand.RelativePath).ToLowerInvariant()
    if ($globalVisited.Contains($k)) { continue }
    $anc = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    [void]$anc.Add($k)
    $tree = Build-NavTreeNode -PictureRel ([string]$cand.RelativePath) -EdgeKind 'DisconnectedRoot' -ObjectName '' -Evidence 'inferred' -Depth 0 -Ancestors $anc -GlobalVisited $globalVisited
    $disconnectedTrees.Add($tree)
}

$isolatedOrphans = @($navReport.Pictures | Sort-Object RelativePath | Where-Object {
    -not $globalVisited.Contains(([string]$_.RelativePath).ToLowerInvariant())
} | ForEach-Object { [string]$_.RelativePath })

# 4. Render human-readable TextTree
$treeLines = [System.Collections.Generic.List[string]]::new()

function Write-FolderTextTree {
    param([pscustomobject]$Node, [string]$Prefix, [bool]$IsLast, [bool]$IsRoot)
    if ($IsRoot) {
        $treeLines.Add("$($Node.Name)/ ($($Node.PictureCount) pictures)")
        $childPrefix = ''
    }
    else {
        $branch = if ($IsLast) { '\-- ' } else { '+-- ' }
        if ($Node.Kind -eq 'Folder') {
            $treeLines.Add("$Prefix$branch$($Node.Name)/ ($($Node.PictureCount))")
        }
        else {
            $tags = [System.Collections.Generic.List[string]]::new()
            if ($Node.IsStartPicture) { $tags.Add('Start') }
            if ($Node.HasBackup) { $tags.Add('.sav') }
            $tagStr = if ($tags.Count -gt 0) { ' [' + ($tags -join ', ') + ']' } else { '' }
            $treeLines.Add("$Prefix$branch$($Node.Name)$tagStr ($($Node.SizeKB) KB)")
        }
        $childPrefix = $Prefix + $(if ($IsLast) { '    ' } else { '|   ' })
    }
    if ($Node.Kind -eq 'Folder') {
        $kids = @($Node.Children)
        for ($i = 0; $i -lt $kids.Count; $i++) {
            Write-FolderTextTree -Node $kids[$i] -Prefix $childPrefix -IsLast ($i -eq ($kids.Count - 1)) -IsRoot $false
        }
    }
}

function Write-NavTextTree {
    param([pscustomobject]$Node, [string]$Prefix, [bool]$IsLast, [bool]$IsRoot)
    $meta = [System.Collections.Generic.List[string]]::new()
    if (-not $IsRoot) {
        $kindLabel = if (-not [string]::IsNullOrWhiteSpace($Node.ObjectName)) { "$($Node.EdgeKind):$($Node.ObjectName)" } else { $Node.EdgeKind }
        $meta.Add("$kindLabel, $($Node.Evidence)")
    }
    elseif ($Node.IsStartPicture) {
        $meta.Add('StartPicture, read')
    }
    else {
        $meta.Add('DisconnectedRoot, inferred')
    }
    if ($Node.IsCycle) { $meta.Add('CYCLE') }
    $suffix = ' [' + ($meta -join '; ') + ']'

    if ($IsRoot) {
        $treeLines.Add("$($Node.Picture)$suffix")
        $childPrefix = ''
    }
    else {
        $branch = if ($IsLast) { '\-- ' } else { '+-- ' }
        $treeLines.Add("$Prefix$branch$($Node.Picture)$suffix")
        $childPrefix = $Prefix + $(if ($IsLast) { '    ' } else { '|   ' })
    }

    $kids = @($Node.Children)
    for ($i = 0; $i -lt $kids.Count; $i++) {
        Write-NavTextTree -Node $kids[$i] -Prefix $childPrefix -IsLast ($i -eq ($kids.Count - 1)) -IsRoot $false
    }
}

$treeLines.Add('=== Folder Tree (Read: GraCS file system) ===')
Write-FolderTextTree -Node $folderTree -Prefix '' -IsLast $true -IsRoot $true
$treeLines.Add('')
$treeLines.Add('=== Navigation & PictureWindow Tree (From Start Picture) ===')
if ($null -ne $navigationTree) {
    Write-NavTextTree -Node $navigationTree -Prefix '' -IsLast $true -IsRoot $true
}
else {
    $treeLines.Add('(Start picture not specified or not found in GraCS)')
}

if ($disconnectedTrees.Count -gt 0) {
    $treeLines.Add('')
    $treeLines.Add('=== Disconnected Subtrees (Unreachable from Start Picture) ===')
    foreach ($dt in $disconnectedTrees) {
        Write-NavTextTree -Node $dt -Prefix '' -IsLast $true -IsRoot $true
    }
}

if ($isolatedOrphans.Count -gt 0) {
    $treeLines.Add('')
    $treeLines.Add("=== Isolated Orphan Pictures ($($isolatedOrphans.Count)) ===")
    foreach ($o in $isolatedOrphans) {
        $treeLines.Add("- $o")
    }
}

$textTree = $treeLines -join "`n"

# 5. Render folder-grouped Mermaid Architecture Diagram (solid = read, dashed = inferred)
$disconnectedRootSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($dt in $disconnectedTrees) {
    [void]$disconnectedRootSet.Add([string]$dt.Picture)
}
$isolatedSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($iso in $isolatedOrphans) {
    [void]$isolatedSet.Add([string]$iso)
}

function ConvertTo-MermaidId {
    param([string]$Prefix, [string]$Text)
    $safe = ($Text -replace '[^A-Za-z0-9_]', '_')
    if ([string]::IsNullOrEmpty($safe)) { $safe = 'root' }
    return "${Prefix}_${safe}"
}

function Get-WinCCPictureRoleGroup {
    param([pscustomobject]$Picture)
    $name = [string]$Picture.Name
    if ($name -notlike '@*') {
        return '1_User_Process_Pictures'
    }
    if ($name -match '^@PTN_(.+)\.pdl$') {
        return '2_PictureTree_Containers'
    }
    if ($name -match '^@(screen|1001|Overview1|Overview1alt|Welcome|Logo|Clock|Exit|PictureNav|PictureInfo|PictureTemplate|ScreenSettings|Language|PTN0)\.') {
        return '3_OS_Root_and_Overview'
    }
    if ($name -match '^@(Buttons|AreaButtons|AreaSelector|ButtonAlarm)') {
        return '4_Navigation_and_ButtonBars'
    }
    if ($name -match '^@(Alarm|TopAlarm|ProtAlarm|HidingLocked|LockMsg|Horn|WarningLevel|WarningTopfield|CSig|CSIG|SIGNAL)') {
        return '5_Alarms_and_Signals'
    }
    return '6_System_Admin_and_Templates'
}

$archLines = [System.Collections.Generic.List[string]]::new()
$archLines.Add('flowchart TB')

# Group pictures by relative folder (default) or functional role (-GroupByRole, helpful for flat PCS 7 OS projects)
$folderGroups = [ordered]@{}
foreach ($p in ($navReport.Pictures | Sort-Object RelativePath)) {
    $rel = [string]$p.RelativePath
    $groupKey = if ($GroupByRole) {
        Get-WinCCPictureRoleGroup -Picture $p
    } else {
        $folder = Split-Path -Path $rel -Parent
        if ([string]::IsNullOrEmpty($folder)) { '.' } else { $folder }
    }
    if (-not $folderGroups.Contains($groupKey)) {
        $folderGroups[$groupKey] = [System.Collections.Generic.List[pscustomobject]]::new()
    }
    $folderGroups[$groupKey].Add($p)
}

foreach ($folderName in ($folderGroups.Keys | Sort-Object)) {
    $picsInFolder = $folderGroups[$folderName]
    $sgId = ConvertTo-MermaidId -Prefix 'SG' -Text $folderName
    $sgLabel = if ($GroupByRole) {
        "$($folderName -replace '^\d+_', '' -replace '_', ' ') - $($picsInFolder.Count) pictures"
    } elseif ($folderName -eq '.') {
        "GraCS Root (.) - $($picsInFolder.Count) pictures"
    } else {
        "$folderName - $($picsInFolder.Count) pictures"
    }
    $archLines.Add("    subgraph $sgId[""$sgLabel""]")
    foreach ($p in $picsInFolder) {
        $rel = [string]$p.RelativePath
        $nodeId = ConvertTo-MermaidId -Prefix 'P' -Text $rel
        $leafName = [string]$p.Name
        if ($p.IsStartPicture) {
            $archLines.Add("        $nodeId[""$leafName (Start)""]:::startClass")
        }
        elseif ($disconnectedRootSet.Contains($rel)) {
            $archLines.Add("        $nodeId[""$leafName (SubRoot)""]:::subRootClass")
        }
        elseif ($isolatedSet.Contains($rel)) {
            $archLines.Add("        $nodeId[""$leafName""]:::orphanClass")
        }
        else {
            $archLines.Add("        $nodeId[""$leafName""]")
        }
    }
    $archLines.Add('    end')
}

# Add resolved edges (deduplicated per From->To using highest-priority evidence)
foreach ($fromKey in ($outgoingMap.Keys | Sort-Object)) {
    $fromRel = $relByKey[$fromKey]
    $fromId = ConvertTo-MermaidId -Prefix 'P' -Text $fromRel
    foreach ($e in ($outgoingMap[$fromKey].Values | Sort-Object To)) {
        $toId = ConvertTo-MermaidId -Prefix 'P' -Text ([string]$e.To)
        $edgeLabel = if (-not [string]::IsNullOrWhiteSpace([string]$e.ObjectName)) {
            "$($e.Kind):$($e.ObjectName) ($($e.Evidence))"
        } else {
            "$($e.Kind) ($($e.Evidence))"
        }
        if ($e.Evidence -eq 'read') {
            $archLines.Add("    $fromId -->|""$edgeLabel""| $toId")
        }
        else {
            $archLines.Add("    $fromId -.->|""$edgeLabel""| $toId")
        }
    }
}

# Add unresolved targets subgraph if any exist
$unresolvedList = @($navReport.UnresolvedReferences)
if ($unresolvedList.Count -gt 0) {
    $uniqueUnresolved = @($unresolvedList | Select-Object -ExpandProperty To -Unique | Sort-Object)
    $archLines.Add("    subgraph SG_Unresolved[""Unresolved Targets ($($uniqueUnresolved.Count) missing)""]")
    foreach ($u in $uniqueUnresolved) {
        $uId = ConvertTo-MermaidId -Prefix 'U' -Text ([string]$u)
        $archLines.Add("        $uId[""$u (Missing)""]:::deadClass")
    }
    $archLines.Add('    end')
    foreach ($uEdge in $unresolvedList) {
        $fromId = ConvertTo-MermaidId -Prefix 'P' -Text ([string]$uEdge.From)
        $uId = ConvertTo-MermaidId -Prefix 'U' -Text ([string]$uEdge.To)
        $archLines.Add("    $fromId -.->|""$($uEdge.Kind) (missing)""| $uId")
    }
}

$archLines.Add('    classDef startClass fill:#d4edda,stroke:#28a745,stroke-width:2px;')
$archLines.Add('    classDef subRootClass fill:#d1ecf1,stroke:#17a2b8,stroke-width:2px;')
$archLines.Add('    classDef orphanClass fill:#fff3cd,stroke:#ffc107,stroke-width:1px,stroke-dasharray: 4 4;')
$archLines.Add('    classDef deadClass fill:#f8d7da,stroke:#dc3545,stroke-width:1px,stroke-dasharray: 5 5;')
$architectureMermaid = $archLines -join "`n"

$warnings = @()
if ($navReport.PSObject.Properties['Warnings'] -and $navReport.Warnings) {
    $warnings = @($navReport.Warnings)
}

$ptnContainers = @($navReport.Pictures | Where-Object { $_.Name -match '^@PTN_(.+)\.pdl$' } | Sort-Object RelativePath | ForEach-Object { [string]$_.RelativePath })
$ptmInfo = if ($ptnContainers.Count -gt 0) {
    [pscustomobject]@{
        Status     = 'InferredFromPtnPictures'
        Evidence   = 'inferred'
        Containers = $ptnContainers
        Note       = 'Detected PCS 7 / WinCC Picture Tree Navigator (@PTN_*.Pdl) container files in GraCS and inferred container-to-picture links offline. The underlying PTM SQL database is not queried.'
    }
} else {
    [pscustomobject]@{
        Status     = 'UnavailableOffline'
        Evidence   = 'unknown'
        Containers = @()
        Note       = 'WinCC Picture Tree Manager (PTM) containers are stored in the project SQL database with no documented Siemens API; this tree is built strictly from offline GraCS files, companion JSON, and inferred navigation.'
    }
}

$result = [pscustomobject]@{
    Status              = 'Success'
    GraCSFolder         = $targetGraCS
    StartPicture        = $startRel
    TotalPictures       = $navReport.TotalPictures
    PictureTreeManager  = $ptmInfo
    FolderTree          = $folderTree
    NavigationTree      = $navigationTree
    DisconnectedTrees   = @($disconnectedTrees)
    IsolatedOrphans     = @($isolatedOrphans)
    Warnings            = @($warnings)
    TextTree            = $textTree
    ArchitectureMermaid = $architectureMermaid
}

if ($AsMermaid) {
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $parent = Split-Path -Path ([IO.Path]::GetFullPath($OutputPath)) -Parent
        if (-not (Test-Path -LiteralPath $parent)) { [void](New-Item -ItemType Directory -Path $parent -Force) }
        Set-Content -LiteralPath $OutputPath -Value $architectureMermaid -Encoding UTF8
    }
    Write-Output $architectureMermaid
}
elseif ($AsTree) {
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $parent = Split-Path -Path ([IO.Path]::GetFullPath($OutputPath)) -Parent
        if (-not (Test-Path -LiteralPath $parent)) { [void](New-Item -ItemType Directory -Path $parent -Force) }
        Set-Content -LiteralPath $OutputPath -Value $textTree -Encoding UTF8
    }
    Write-Output $textTree
}
else {
    $jsonOut = $result | ConvertTo-Json -Depth 20
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $parent = Split-Path -Path ([IO.Path]::GetFullPath($OutputPath)) -Parent
        if (-not (Test-Path -LiteralPath $parent)) { [void](New-Item -ItemType Directory -Path $parent -Force) }
        Set-Content -LiteralPath $OutputPath -Value $jsonOut -Encoding UTF8
    }
    Write-Output $jsonOut
}
