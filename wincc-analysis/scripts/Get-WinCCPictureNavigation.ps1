<#
.SYNOPSIS
Tier 2 read-only picture structure analysis: extract screen navigation, picture windows, and dependencies offline.

.DESCRIPTION
Analyzes picture navigation and hierarchy starting from the start picture (or across all pictures):
1. Reads picture inventory across <project>\GraCS and all subfolders.
2. Extracts navigation targets from:
   - WinCC V8 companion <picture>.json files (if present, UTF-16).
   - Embedded script patterns (OpenPicture, ScreenName, BaseScreenName) in .pdl files.
   - Picture window references.
3. Strictly adheres to WinCC V8 relative path identity (relative to GraCS\, case-insensitive, bare names only match root pictures).
4. Generates a Mermaid navigation graph, identifies unreachable/orphan pictures, and lists unresolved targets.

Runs purely offline without WinCC or COM.

.EXAMPLE
powershell.exe -NoProfile -File Get-WinCCPictureNavigation.ps1 -PictureFolder "C:\Project\Demo\GraCS" -StartPicture "Start.pdl"
#>
[CmdletBinding(DefaultParameterSetName = 'PictureFolder')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'PictureFolder')]
    [ValidateNotNullOrEmpty()]
    [string]$PictureFolder,

    [Parameter(ParameterSetName = 'ProjectFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ProjectFile,

    [Parameter(ParameterSetName = 'ProjectFile')]
    [string]$OwnName,

    [string]$StartPicture,

    [string]$OutputPath,

    [switch]$AsMermaid
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Normalize-WinCCPictureKey {
    param([string]$PathOrName)

    if ([string]::IsNullOrWhiteSpace($PathOrName)) { return '' }
    $clean = $PathOrName.Trim().Replace('/', '\').TrimStart('\')
    if ($clean.EndsWith('.pdl', [StringComparison]::OrdinalIgnoreCase)) {
        $clean = $clean.Substring(0, $clean.Length - 4)
    }
    return $clean.ToLowerInvariant()
}

function Extract-WinCCScriptTargets {
    param([string]$Text)

    $targets = [System.Collections.Generic.List[hashtable]]::new()
    if ([string]::IsNullOrWhiteSpace($Text)) { return $targets }

    # C OpenPicture("Sub\Name.pdl") or OpenPicture("Sub\\Name.pdl") (handles optional JSON escaping \" and \\)
    $cMatches = [regex]::Matches($Text, '(?i)OpenPicture\s*\(\s*\\?(["''])((?:\\\\|\\[^"''\r\n\x00-\x1F]|[^"''\r\n\x00-\x1F\\])+?)\\?\1')
    foreach ($m in $cMatches) {
        $target = ($m.Groups[2].Value.Trim() -replace '\\+', '\').Trim('\', '"', "'")
        if (-not [string]::IsNullOrWhiteSpace($target)) {
            $targets.Add(@{ Target = $target; Kind = 'OpenPicture'; Evidence = 'inferred' })
        }
    }

    # VBS HMIRuntime.BaseScreenName = "Sub\Name" or ScreenName = "Name" (handles optional JSON escaping)
    $vbsMatches = [regex]::Matches($Text, '(?i)(?:BaseScreenName|ScreenName)\s*=\s*\\?(["''])((?:\\\\|\\[^"''\r\n\x00-\x1F]|[^"''\r\n\x00-\x1F\\])+?)\\?\1')
    foreach ($m in $vbsMatches) {
        $target = ($m.Groups[2].Value.Trim() -replace '\\+', '\').Trim('\', '"', "'")
        if (-not [string]::IsNullOrWhiteSpace($target)) {
            $targets.Add(@{ Target = $target; Kind = 'ScreenName'; Evidence = 'inferred' })
        }
    }

    return $targets
}

function Get-SafeProp($obj, [string]$prop) {
    if ($null -eq $obj) { return $null }
    if ($obj.PSObject -and $obj.PSObject.Properties[$prop]) {
        return $obj.$prop
    }
    return $null
}

function Read-WinCCJsonText {
    param([Parameter(Mandatory = $true)][string]$Path)

    $bytes = [IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -eq 0) { return '' }

    # Detect UTF-16 LE (BOM FF FE or BOM-less ASCII-first UTF-16 LE written by WinCC V8)
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if (($bytes.Length % 2 -eq 0) -and $bytes.Length -ge 4) {
        if ($bytes[0] -ne 0 -and $bytes[1] -eq 0 -and $bytes[3] -eq 0) {
            return [System.Text.Encoding]::Unicode.GetString($bytes)
        }
        if ($bytes[0] -eq 0 -and $bytes[1] -ne 0 -and $bytes[2] -eq 0) {
            return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes)
        }
    }

    return [System.Text.Encoding]::UTF8.GetString($bytes)
}

function Format-WinCCWarningMessage {
    param([string]$Message, [int]$MaxLength = 240)

    if ([string]::IsNullOrEmpty($Message)) { return '' }
    $clean = (($Message -replace "`0", '') -replace '[\r\n\t]+', ' ').Trim()
    if ($clean.Length -gt $MaxLength) {
        return $clean.Substring(0, $MaxLength) + '...'
    }
    return $clean
}

function Get-WinCCPictureNavigation {
    param(
        [string]$GraCSFolder,
        [string]$BasePictureRelative
    )

    if (-not (Test-Path -LiteralPath $GraCSFolder -PathType Container)) {
        throw "The GraCS folder '$GraCSFolder' does not exist."
    }

    $root = [IO.Path]::GetFullPath($GraCSFolder).TrimEnd('\') + '\'
    $pdlFiles = @(Get-ChildItem -LiteralPath $GraCSFolder -Recurse -File -Filter '*.pdl' -ErrorAction Stop)

    $knownPictures = [ordered]@{}
    foreach ($file in $pdlFiles) {
        $rel = $file.FullName.Substring($root.Length)
        $key = Normalize-WinCCPictureKey $rel
        $knownPictures[$key] = [pscustomobject]@{
            RelativePath = $rel
            Key = $key
            File = $file
            Name = $file.Name
            Folder = Split-Path -Path $rel -Parent
            IsStart = $false
        }
    }

    $startKey = Normalize-WinCCPictureKey $BasePictureRelative
    if (-not [string]::IsNullOrEmpty($startKey) -and $knownPictures.Contains($startKey)) {
        $knownPictures[$startKey].IsStart = $true
    }

    $edges = [System.Collections.Generic.List[pscustomobject]]::new()
    $edgeKeys = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $warnings = [System.Collections.Generic.List[string]]::new()

    function Add-Edge([string]$FromRel, [string]$RawTarget, [string]$Kind, [string]$Evidence, [string]$ObjectName) {
        if ([string]::IsNullOrWhiteSpace($RawTarget)) { return }

        # Strip Serverprefix:: if present
        $cleanTarget = $RawTarget
        $colon = $cleanTarget.IndexOf('::')
        if ($colon -ge 0) {
            $cleanTarget = $cleanTarget.Substring($colon + 2)
        }

        $targetKey = Normalize-WinCCPictureKey $cleanTarget
        $resolvedRel = $null
        $resolved = $false

        if ($knownPictures.Contains($targetKey)) {
            $resolvedRel = $knownPictures[$targetKey].RelativePath
            $resolved = $true
        }

        $dedupKey = "$FromRel->$cleanTarget|$Kind|$ObjectName"
        if ($edgeKeys.Add($dedupKey)) {
            $edges.Add([pscustomobject]@{
                From = $FromRel
                To = $(if ($resolved) { $resolvedRel } else { $cleanTarget })
                TargetKey = $targetKey
                IsResolved = $resolved
                Kind = $Kind
                Evidence = $Evidence
                ObjectName = $ObjectName
            })
        }
    }

    foreach ($key in $knownPictures.Keys) {
        $pic = $knownPictures[$key]
        $file = $pic.File

        # 1. Check companion JSON (WinCC V8 writes UTF-16 LE without BOM; also supports UTF-16 BOM / UTF-8)
        $jsonPath = [IO.Path]::ChangeExtension($file.FullName, '.json')
        if (Test-Path -LiteralPath $jsonPath -PathType Leaf) {
            try {
                $jsonContent = Read-WinCCJsonText -Path $jsonPath
                $parsed = $jsonContent | ConvertFrom-Json -ErrorAction Stop

                # Extract items / objects (WinCC V8 uses lowercase 'props' with Type 'CBuBWndObj')
                $itemList = $null
                if (Get-SafeProp $parsed 'items') { $itemList = $parsed.items }
                elseif (Get-SafeProp $parsed 'Objects') { $itemList = $parsed.Objects }
                elseif (Get-SafeProp $parsed 'elements') { $itemList = $parsed.elements }

                if ($itemList) {
                    foreach ($item in $itemList) {
                        $propBag = Get-SafeProp $item 'props'
                        if (-not $propBag) { $propBag = Get-SafeProp $item 'Properties' }

                        $itemType = [string](Get-SafeProp $item 'Type')
                        if ([string]::IsNullOrWhiteSpace($itemType) -and $propBag) {
                            $itemType = [string](Get-SafeProp $propBag 'Type')
                        }
                        # Non-window graphic objects (e.g., SVG / GraphicObject) store graphic-library IDs in PictureName
                        if (-not [string]::IsNullOrWhiteSpace($itemType) -and $itemType -notmatch '(?i)WndObj|PictureWindow|ScreenWindow') {
                            continue
                        }

                        $propName = Get-SafeProp $item 'PictureName'
                        if (-not $propName) { $propName = Get-SafeProp $item 'ScreenName' }
                        if (-not $propName -and $propBag) {
                            $propName = Get-SafeProp $propBag 'PictureName'
                            if (-not $propName) { $propName = Get-SafeProp $propBag 'ScreenName' }
                        }

                        if (-not [string]::IsNullOrWhiteSpace([string]$propName) -and ([string]$propName -notmatch '^\d+(\.\d+){3,}$')) {
                            $objName = [string](Get-SafeProp $item 'ObjectName')
                            if ([string]::IsNullOrWhiteSpace($objName) -and $propBag) {
                                $objName = [string](Get-SafeProp $propBag 'ObjectName')
                            }
                            Add-Edge -FromRel $pic.RelativePath -RawTarget ([string]$propName) -Kind 'PictureWindow' -Evidence 'read' -ObjectName $objName
                        }
                    }
                }

                # Extract WinCC V8 functionlists SetProperty(targetObj, "PictureName"|"ScreenName", targetPicture)
                $funcLists = Get-SafeProp $parsed 'functionlists'
                if ($funcLists) {
                    foreach ($fl in $funcLists) {
                        $entries = Get-SafeProp $fl 'list'
                        if (-not $entries) { continue }
                        foreach ($entry in $entries) {
                            $setProp = Get-SafeProp $entry 'SetProperty'
                            if ($setProp -and @($setProp).Count -ge 3) {
                                $spArr = @($setProp)
                                $targetPropName = [string]$spArr[1]
                                if ($targetPropName -ieq 'PictureName' -or $targetPropName -ieq 'ScreenName') {
                                    Add-Edge -FromRel $pic.RelativePath -RawTarget ([string]$spArr[2]) -Kind 'DirectConnection' -Evidence 'read' -ObjectName ([string]$spArr[0])
                                }
                            }
                        }
                    }
                }

                # Extract script targets from companion JSON
                $scriptMatches = Extract-WinCCScriptTargets -Text $jsonContent
                foreach ($sm in $scriptMatches) {
                    Add-Edge -FromRel $pic.RelativePath -RawTarget $sm.Target -Kind $sm.Kind -Evidence $sm.Evidence -ObjectName ''
                }
            }
            catch {
                $msg = Format-WinCCWarningMessage -Message $_.Exception.Message
                $warnings.Add("Failed to parse companion JSON for '$($pic.RelativePath)': $msg")
            }
        }

        # 2. Extract string literals from .pdl binary/text directly
        try {
            $bytes = [IO.File]::ReadAllBytes($file.FullName)
            # Scan UTF-16 LE and ASCII strings
            $strAscii = [System.Text.Encoding]::ASCII.GetString($bytes)
            $strUnicode = [System.Text.Encoding]::Unicode.GetString($bytes)

            foreach ($text in @($strAscii, $strUnicode)) {
                $scriptMatches = Extract-WinCCScriptTargets -Text $text
                foreach ($sm in $scriptMatches) {
                    Add-Edge -FromRel $pic.RelativePath -RawTarget $sm.Target -Kind $sm.Kind -Evidence $sm.Evidence -ObjectName ''
                }

                # Scan for *.pdl mentions that match known pictures (including PCS 7 OS @-prefixed pictures)
                $pdlMatches = [regex]::Matches($text, '(?i)(?<![@A-Za-z0-9_\\\-])([@A-Za-z0-9_\\\-]+\.pdl)(?![A-Za-z0-9_])')
                foreach ($pm in $pdlMatches) {
                    $cand = $pm.Groups[1].Value.Trim()
                    $candKey = Normalize-WinCCPictureKey $cand
                    if ($candKey -ne $pic.Key -and $knownPictures.Contains($candKey)) {
                        Add-Edge -FromRel $pic.RelativePath -RawTarget $cand -Kind 'ReferencedPdl' -Evidence 'inferred' -ObjectName ''
                    }
                }
            }

            # 3. PCS 7 / WinCC Picture Tree Manager (@PTN_<Container>.Pdl) offline container resolution
            if ($pic.Name -match '^@PTN_(.+)\.pdl$') {
                $ptnContainerName = $Matches[1]
                $areaButtonsKey = Normalize-WinCCPictureKey '@AreaButtons.PDL'
                if ($knownPictures.Contains($areaButtonsKey)) {
                    Add-Edge -FromRel $knownPictures[$areaButtonsKey].RelativePath -RawTarget $pic.RelativePath -Kind 'PictureTreeContainer' -Evidence 'inferred' -ObjectName $ptnContainerName
                }

                $combinedPtnText = "$strAscii`n$strUnicode"
                $containerPicKey = Normalize-WinCCPictureKey $ptnContainerName
                $hasContainerPic = ($containerPicKey -ne $pic.Key) -and $knownPictures.Contains($containerPicKey)
                if ($hasContainerPic) {
                    Add-Edge -FromRel $pic.RelativePath -RawTarget $knownPictures[$containerPicKey].RelativePath -Kind 'PictureTreeNode' -Evidence 'inferred' -ObjectName $ptnContainerName
                }

                # Match non-@ known pictures referenced without .pdl extension inside @PTN_<Container>.Pdl
                # Note: WinCC PTN stores node/picture values with an optional leading '@' (e.g. '@NewPdl2' in UTF-16)
                foreach ($uKey in $knownPictures.Keys) {
                    $uPic = $knownPictures[$uKey]
                    if ($uPic.Name -like '@*' -or $uKey -eq $pic.Key -or $uKey -eq $containerPicKey) { continue }
                    $escapedKey = [regex]::Escape($uKey)
                    if ([regex]::IsMatch($combinedPtnText, "(?i)(?<![A-Za-z0-9_\\\-])$escapedKey(?![A-Za-z0-9_])")) {
                        $edgeKind = if ($hasContainerPic) { 'PictureTreeChild' } else { 'PictureTreeNode' }
                        Add-Edge -FromRel $pic.RelativePath -RawTarget $uPic.RelativePath -Kind $edgeKind -Evidence 'inferred' -ObjectName $ptnContainerName
                    }
                }
            }
        }
        catch {
            $warnings.Add("Failed to scan picture file '$($pic.RelativePath)': $($_.Exception.Message)")
        }
    }

    # Walk reachability from start picture if start picture is defined
    $reachable = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if (-not [string]::IsNullOrEmpty($startKey) -and $knownPictures.Contains($startKey)) {
        $queue = [System.Collections.Generic.Queue[string]]::new()
        $startRel = $knownPictures[$startKey].RelativePath
        [void]$reachable.Add($startRel)
        $queue.Enqueue($startRel)

        while ($queue.Count -gt 0) {
            $curr = $queue.Dequeue()
            $outgoing = @($edges | Where-Object { $_.From -ieq $curr -and $_.IsResolved })
            foreach ($e in $outgoing) {
                if ($reachable.Add($e.To)) {
                    $queue.Enqueue($e.To)
                }
            }
        }
    }

    $allPictures = @($knownPictures.Values | ForEach-Object {
        $isReachable = if ($reachable.Count -gt 0) { $reachable.Contains($_.RelativePath) } else { $null }
        [pscustomobject]@{
            RelativePath = $_.RelativePath
            Name = $_.Name
            Folder = $_.Folder
            IsStartPicture = $_.IsStart
            IsReachable = $isReachable
        }
    })

    $orphans = @($allPictures | Where-Object { $_.IsReachable -eq $false -and -not $_.IsStartPicture })
    $unresolved = @($edges | Where-Object { -not $_.IsResolved } | Select-Object -Unique To, Kind, From)

    # Generate Mermaid Flowchart
    $mermaidLines = [System.Collections.Generic.List[string]]::new()
    $mermaidLines.Add('flowchart TD')
    foreach ($p in $allPictures) {
        $nodeId = ($p.RelativePath -replace '[^A-Za-z0-9_]', '_')
        $label = $p.RelativePath
        if ($p.IsStartPicture) {
            $mermaidLines.Add("    $nodeId[""$label (Start)""]:::startClass")
        }
        elseif ($p.IsReachable -eq $false) {
            $mermaidLines.Add("    $nodeId[""$label (Orphan)""]:::orphanClass")
        }
        else {
            $mermaidLines.Add("    $nodeId[""$label""]")
        }
    }
    foreach ($e in $edges) {
        if ($e.IsResolved) {
            $fromId = ($e.From -replace '[^A-Za-z0-9_]', '_')
            $toId = ($e.To -replace '[^A-Za-z0-9_]', '_')
            $mermaidLines.Add("    $fromId -->|""$($e.Kind)""| $toId")
        }
    }
    $mermaidLines.Add('    classDef startClass fill:#d4edda,stroke:#28a745,stroke-width:2px;')
    $mermaidLines.Add('    classDef orphanClass fill:#f8d7da,stroke:#dc3545,stroke-width:1px,stroke-dasharray: 5 5;')
    $mermaidText = $mermaidLines -join "`n"

    return [pscustomobject]@{
        Status = 'Success'
        GraCSFolder = $GraCSFolder
        TotalPictures = $allPictures.Count
        StartPicture = $(if (-not [string]::IsNullOrEmpty($startKey) -and $knownPictures.Contains($startKey)) { $knownPictures[$startKey].RelativePath } else { $null })
        ReachablePictures = @($allPictures | Where-Object { $_.IsReachable -eq $true }).Count
        OrphanPictures = $orphans
        UnresolvedReferences = $unresolved
        Pictures = $allPictures
        Edges = $edges
        Warnings = @($warnings)
        MermaidDiagram = $mermaidText
    }
}

# Resolve target GraCS folder and start picture
$targetFolder = $PictureFolder
$basePic = $StartPicture

if ($PSCmdlet.ParameterSetName -eq 'ProjectFile') {
    $scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
    $pathsTool = Join-Path $scriptDir '..\..\wincc-operations\scripts\Get-WinCCProjectPaths.ps1'
    if (Test-Path -LiteralPath $pathsTool) {
        $paths = & $pathsTool -ProjectFile $ProjectFile -OwnName $OwnName
        $targetFolder = $paths.PictureFolder
        if ([string]::IsNullOrEmpty($basePic) -and -not [string]::IsNullOrEmpty($paths.BasePicture)) {
            $basePic = $paths.BasePicture
        }
    }
    else {
        $targetFolder = Join-Path (Split-Path -Path $ProjectFile -Parent) 'GraCS'
    }
}

$report = Get-WinCCPictureNavigation -GraCSFolder $targetFolder -BasePictureRelative $basePic

if ($AsMermaid) {
    Write-Output $report.MermaidDiagram
}
else {
    $json = $report | ConvertTo-Json -Depth 10
    if (-not [string]::IsNullOrEmpty($OutputPath)) {
        Set-Content -LiteralPath $OutputPath -Value $json -Encoding UTF8
    }
    Write-Output $json
}
