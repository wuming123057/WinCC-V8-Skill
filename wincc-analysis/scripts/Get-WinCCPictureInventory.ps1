<#
.SYNOPSIS
Quick tier of picture-structure analysis: the start picture and an inventory of every .pdl file under <project>\GraCS.

.DESCRIPTION
Read-only and file-system only: WinCC does not have to run and no picture is opened. It uses wincc-operations'
Get-WinCCProjectPaths.ps1 (a sibling skill folder) to find the project, the computer folder (Own Name) and the start
picture (GraCS.ini BasePicture), then lists every .pdl under <project>\GraCS including subfolders. The .sav files next to
the pictures are WinCC's backup copies: they are not listed, they only set HasBackup and are counted.

Each picture carries a Fingerprint (size and last write time). Save the result with -OutputPath and pass it back with
-ComparePath later to see what was Added, Removed or Changed since then, so a deeper analysis only has to re-read those
pictures. -OutputPath refuses to write inside the WinCC project folder.

Output is JSON on the pipeline.

.EXAMPLE
powershell.exe -NoProfile -File Get-WinCCPictureInventory.ps1
powershell.exe -NoProfile -File Get-WinCCPictureInventory.ps1 -ProjectFile C:\Project\Demo\Demo.mcp -OwnName SERVER2023 -OutputPath D:\Analysis\Demo-inventory.json
#>
[CmdletBinding(DefaultParameterSetName = 'Open')]
param(
    # A project folder to analyze without CCStartStop (for example a project that is not open).
    [Parameter(Mandatory = $true, ParameterSetName = 'File')]
    [ValidateNotNullOrEmpty()]
    [string]$ProjectFile,
    [Parameter(ParameterSetName = 'File')]
    [string]$OwnName,
    # An existing CCStartStop /out report instead of running CCStartStop (the project must be open).
    [Parameter(ParameterSetName = 'Open')]
    [string]$InfoPath,
    # Where to save the inventory (UTF-8 JSON). Must be outside the WinCC project folder.
    [string]$OutputPath,
    # A previously saved inventory to compare with.
    [string]$ComparePath
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Test-WinCCPathEqual {
    param([string]$Left, [string]$Right)

    if ([string]::IsNullOrWhiteSpace($Left) -or [string]::IsNullOrWhiteSpace($Right)) {
        return $false
    }
    try {
        return [string]::Equals([IO.Path]::GetFullPath($Left), [IO.Path]::GetFullPath($Right), [StringComparison]::OrdinalIgnoreCase)
    }
    catch {
        return $false
    }
}

function Get-WinCCPictureInventory {
    param([string]$PictureFolder, [string]$StartPicturePath)

    $root = [IO.Path]::GetFullPath($PictureFolder).TrimEnd('\') + '\'
    $files = @(Get-ChildItem -LiteralPath $PictureFolder -Recurse -File -ErrorAction Stop)
    $backups = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($file in $files) {
        if ($file.Extension -ieq '.sav') {
            [void]$backups.Add($file.FullName)
        }
    }
    $pictures = @($files | Where-Object { $_.Extension -ieq '.pdl' } | Sort-Object { $_.FullName.ToLowerInvariant() } | ForEach-Object {
        $relative = $_.FullName.Substring($root.Length)
        $folder = Split-Path -Path $relative -Parent
        [pscustomobject]@{
            RelativePath = $relative
            Folder = $(if ([string]::IsNullOrEmpty($folder)) { '.' } else { $folder })
            Name = $_.Name
            SizeBytes = [long]$_.Length
            LastWriteTimeUtc = $_.LastWriteTimeUtc.ToString('o')
            Fingerprint = '{0}|{1}' -f $_.Length, $_.LastWriteTimeUtc.Ticks
            IsStartPicture = Test-WinCCPathEqual $_.FullName $StartPicturePath
            HasBackup = $backups.Contains([IO.Path]::ChangeExtension($_.FullName, '.sav'))
        }
    })
    $folders = @($pictures | Group-Object Folder | Sort-Object { $_.Name.ToLowerInvariant() } | ForEach-Object {
        [pscustomobject]@{ Folder = $_.Name; Pictures = $_.Count; TotalBytes = [long](($_.Group | Measure-Object SizeBytes -Sum).Sum) }
    })
    $other = @($files | Where-Object { $_.Extension -ine '.pdl' -and $_.Extension -ine '.sav' })
    return [pscustomobject]@{
        Pictures = $pictures
        Folders = $folders
        Totals = [pscustomobject]@{
            Pictures = $pictures.Count
            Folders = $folders.Count
            TotalBytes = [long](($pictures | Measure-Object SizeBytes -Sum).Sum)
            BackupFiles = $backups.Count
            OtherFiles = $other.Count
        }
    }
}

# Added, Removed and Changed compare the RelativePath (ignoring case) and the Fingerprint.
function Compare-WinCCPictureInventory {
    param([object[]]$Previous, [object[]]$Current)

    $before = @{}
    foreach ($picture in $Previous) { $before[([string]$picture.RelativePath).ToLowerInvariant()] = $picture }
    $after = @{}
    foreach ($picture in $Current) { $after[([string]$picture.RelativePath).ToLowerInvariant()] = $picture }
    $added = @($Current | Where-Object { -not $before.ContainsKey(([string]$_.RelativePath).ToLowerInvariant()) } | ForEach-Object { $_.RelativePath })
    $removed = @($Previous | Where-Object { -not $after.ContainsKey(([string]$_.RelativePath).ToLowerInvariant()) } | ForEach-Object { $_.RelativePath })
    $changed = @($Current | Where-Object {
        $key = ([string]$_.RelativePath).ToLowerInvariant()
        $before.ContainsKey($key) -and $before[$key].Fingerprint -ne $_.Fingerprint
    } | ForEach-Object { $_.RelativePath })
    return [pscustomobject]@{
        Added = $added
        Removed = $removed
        Changed = $changed
        Unchanged = $Current.Count - $added.Count - $changed.Count
    }
}

# The snapshot belongs outside the project: the WinCC project folder is not a place for analysis output.
function Assert-WinCCOutsideProject {
    param([string]$OutputPath, [string]$ProjectDirectory)

    $full = [IO.Path]::GetFullPath($OutputPath)
    if (-not [string]::IsNullOrWhiteSpace($ProjectDirectory)) {
        $project = [IO.Path]::GetFullPath($ProjectDirectory).TrimEnd('\') + '\'
        if ($full.StartsWith($project, [StringComparison]::OrdinalIgnoreCase)) {
            throw "-OutputPath '$full' is inside the WinCC project folder '$project'. Analysis output is not written into a project; choose a folder outside it."
        }
    }
    return $full
}

if ($MyInvocation.InvocationName -ne '.') {
    $pathsScript = Join-Path -Path $PSScriptRoot -ChildPath '..\..\wincc-operations\scripts\Get-WinCCProjectPaths.ps1'
    if (-not (Test-Path -LiteralPath $pathsScript -PathType Leaf)) {
        throw "wincc-operations\scripts\Get-WinCCProjectPaths.ps1 was not found next to this skill ($pathsScript); the skills must stay in sibling folders."
    }
    $arguments = @{}
    if ($PSCmdlet.ParameterSetName -eq 'File') {
        $arguments.ProjectFile = $ProjectFile
        if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $arguments.OwnName = $OwnName }
    }
    elseif (-not [string]::IsNullOrWhiteSpace($InfoPath)) {
        $arguments.InfoPath = $InfoPath
    }
    $paths = & $pathsScript @arguments

    $outputFull = $null
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $outputFull = Assert-WinCCOutsideProject -OutputPath $OutputPath -ProjectDirectory $paths.ProjectDirectory
    }
    if (-not $paths.PictureFolderExists) {
        throw "The picture folder '$($paths.PictureFolder)' does not exist or is not reachable."
    }
    $inventory = Get-WinCCPictureInventory -PictureFolder $paths.PictureFolder -StartPicturePath $paths.BasePicturePath

    $warnings = New-Object 'System.Collections.Generic.List[string]'
    foreach ($warning in @($paths.Warning, $paths.StartPictureWarning)) {
        if (-not [string]::IsNullOrWhiteSpace($warning)) { $warnings.Add($warning) }
    }
    if ($paths.BasePictureExists -and @($inventory.Pictures | Where-Object IsStartPicture).Count -eq 0) {
        $warnings.Add('The start picture file exists but is not a .pdl file in the inventory.')
    }

    $changes = $null
    if (-not [string]::IsNullOrWhiteSpace($ComparePath)) {
        $previous = Get-Content -LiteralPath $ComparePath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
        if ($null -eq $previous.PSObject.Properties['Pictures']) {
            throw "'$ComparePath' is not a saved picture inventory."
        }
        $changes = Compare-WinCCPictureInventory -Previous @($previous.Pictures) -Current $inventory.Pictures
    }

    $result = [pscustomobject]@{
        Status = 'Inventoried'
        ProjectFile = $paths.ProjectFile
        ProjectDirectory = $paths.ProjectDirectory
        Resolution = $paths.Resolution
        OwnName = $paths.OwnName
        OwnNameFolder = $paths.OwnNameFolder
        PictureFolder = $paths.PictureFolder
        StartPicture = [pscustomobject]@{
            BasePicture = $paths.BasePicture
            Path = $paths.BasePicturePath
            Exists = $paths.BasePictureExists
        }
        Totals = $inventory.Totals
        Folders = $inventory.Folders
        Pictures = $inventory.Pictures
        Changes = $changes
        OutputPath = $outputFull
        Warnings = $warnings.ToArray()
        ReadOnly = $true
    }
    $json = $result | ConvertTo-Json -Depth 8
    if ($null -ne $outputFull) {
        $folder = Split-Path -Path $outputFull -Parent
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
            throw "The folder '$folder' for -OutputPath does not exist; it is not created automatically."
        }
        [IO.File]::WriteAllText($outputFull, $json, (New-Object System.Text.UTF8Encoding($true)))
    }
    $json
}
