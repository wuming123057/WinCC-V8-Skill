<#
Read-only. Reports where the open WinCC project really lives, where its pictures go and which picture is the start picture.

CCStartStop reports the project as a UNC path even when the share is on this computer (observed:
\\SERVER2023\WinCC_Project_Test001\Test001.mcp). Graphics Designer's SaveAs to that UNC path returned E_FAIL on the
target (the file was written anyway), while the local path of the same folder works. When the UNC server is this
computer, the share is resolved to its local folder through Win32_Share. Nothing is changed.

Start picture: each computer of a project has a folder named after its Own Name (CCStartStop /i, "Own Name:") in the
project directory. <project>\<Own Name>\GraCS\GraCS.ini (UTF-16 LE) holds [General] BasePicture, the start picture of
Runtime, relative to <project>\GraCS and possibly inside a subfolder (observed: Electronics\Framework\Start.Pdl).
Observed in 13 GraCS.ini files of 10 projects: the value can also be a plain file name or empty, and 2-byte empty GraCS.ini files exist in
other folders (project-level GraCS, PAS), which are not the one to use. Only the file system is read; WinCC need not
be running.

Output: ProjectFile (as CCStartStop reports it), Resolution, ProjectDirectory, PictureFolder (<project directory>\GraCS),
PictureFolderExists, LocalProjectFile, Server, Share, OwnName, Warning, and for the start picture OwnNameFolder,
GraCSIniPath, GraCSIniExists, BasePicture, BasePicturePath, BasePictureExists, OwnNameCandidates, GraCSIni (all sections
and values), StartPictureWarning.
Resolution: LocalPath (the report already gave a drive path), LocalShare (UNC resolved to a local folder),
UncUnresolved (UNC to this computer, but the share was not found), RemoteUnc (UNC to another computer; no local path).

-ProjectFile <.mcp path> [-OwnName <name>] analyzes a project folder without CCStartStop (for example a project that is
not open); without -OwnName the start picture is taken only when exactly one computer folder has a GraCS.ini.
#>
[CmdletBinding(DefaultParameterSetName = 'Info')]
param(
    # Use an existing CCStartStop /out report instead of running CCStartStop.
    [Parameter(ParameterSetName = 'Info')]
    [string]$InfoPath,
    [Parameter(ParameterSetName = 'Info')]
    [string]$CommandPath,
    [Parameter(Mandatory = $true, ParameterSetName = 'File')]
    [ValidateNotNullOrEmpty()]
    [string]$ProjectFile,
    [Parameter(ParameterSetName = 'File')]
    [string]$OwnName
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function ConvertFrom-WinCCProjectInfo {
    param([string]$InfoText)

    $project = $null
    $ownName = $null
    foreach ($line in ($InfoText -split '\r?\n')) {
        if ($null -eq $project -and $line -match '^\s*Opened\s+Project\s*:\s*(.+?)\s*$') {
            $project = $Matches[1].Trim().Trim('"')
        }
        elseif ($null -eq $ownName -and $line -match '^\s*Own\s+Name\s*:\s*(.+?)\s*$') {
            $ownName = $Matches[1].Trim()
        }
    }
    if ([string]::IsNullOrWhiteSpace($project)) {
        throw 'The CCStartStop report has no "Opened Project:" line. Open the project first.'
    }
    return [pscustomobject]@{ ProjectFile = $project; OwnName = $ownName }
}

function Get-WinCCLocalSharePath {
    param([string]$ShareName)

    try {
        $share = Get-CimInstance -ClassName Win32_Share -Filter ("Name='{0}'" -f $ShareName.Replace("'", "''")) -ErrorAction Stop
        if ($null -ne $share -and -not [string]::IsNullOrWhiteSpace($share.Path)) {
            return [string]$share.Path
        }
    }
    catch {
        return $null
    }
    return $null
}

function Test-WinCCLocalServer {
    param([string]$Server, [string]$OwnName, [string]$ComputerName)

    $short = ($Server -split '\.')[0]
    foreach ($candidate in @($OwnName, $ComputerName)) {
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and ($Server -ieq $candidate -or $short -ieq ($candidate -split '\.')[0])) {
            return $true
        }
    }
    return $Server -in @('localhost', '127.0.0.1', '::1', '.')
}

function Resolve-WinCCProjectPaths {
    param([string]$ProjectFile, [string]$OwnName, [string]$ComputerName, [scriptblock]$ShareLookup)

    $result = [ordered]@{
        ProjectFile = $ProjectFile
        Resolution = $null
        ProjectDirectory = $null
        LocalProjectFile = $null
        Server = $null
        Share = $null
        OwnName = $OwnName
        Warning = $null
    }
    if ($ProjectFile -notmatch '^\\\\([^\\/]+)\\([^\\/]+)(\\.*)?$') {
        $result.Resolution = 'LocalPath'
        $result.LocalProjectFile = $ProjectFile
        $result.ProjectDirectory = Split-Path -Path $ProjectFile -Parent
        return [pscustomobject]$result
    }

    $server = $Matches[1]; $share = $Matches[2]; $rest = $Matches[3]
    $result.Server = $server
    $result.Share = $share
    $uncDirectory = Split-Path -Path $ProjectFile -Parent
    if (-not (Test-WinCCLocalServer -Server $server -OwnName $OwnName -ComputerName $ComputerName)) {
        $result.Resolution = 'RemoteUnc'
        $result.ProjectDirectory = $uncDirectory
        $result.Warning = "The project is on another computer ('$server'), so it has no local path. Saving a picture through a UNC path failed with E_FAIL on the target (the file was written anyway); verify the saved file."
        return [pscustomobject]$result
    }

    $sharePath = & $ShareLookup $share
    if ([string]::IsNullOrWhiteSpace($sharePath)) {
        $result.Resolution = 'UncUnresolved'
        $result.ProjectDirectory = $uncDirectory
        $result.Warning = "The UNC server is this computer but share '$share' was not found, so the local path is unknown. Saving through a UNC path failed with E_FAIL on the target; ask the operator for the local project folder."
        return [pscustomobject]$result
    }

    $localFile = $sharePath.TrimEnd('\') + $(if ($rest) { $rest } else { '' })
    $result.Resolution = 'LocalShare'
    $result.LocalProjectFile = $localFile
    $result.ProjectDirectory = Split-Path -Path $localFile -Parent
    return [pscustomobject]$result
}

# GraCS.ini is UTF-16 LE with a BOM on the target; a BOM-only file (2 bytes) is an empty ini.
function Read-WinCCIniText {
    param([string]$Path)

    $bytes = [IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return [Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    return [Text.Encoding]::Default.GetString($bytes)
}

# Sections and keys keep their order; lookups ignore case. Lines before a section, comments and lines without '=' are skipped.
function ConvertFrom-WinCCIni {
    param([string]$Text)

    $sections = [ordered]@{}
    $current = $null
    foreach ($raw in ($Text -split '\r?\n')) {
        $line = $raw.Trim()
        if ($line -eq '' -or $line.StartsWith(';') -or $line.StartsWith('#')) {
            continue
        }
        if ($line -match '^\[(.+)\]$') {
            $current = $Matches[1].Trim()
            if (-not $sections.Contains($current)) {
                $sections[$current] = [ordered]@{}
            }
        }
        elseif ($null -ne $current -and $line -match '^([^=]+?)\s*=\s*(.*)$') {
            $sections[$current][$Matches[1].Trim()] = $Matches[2].Trim()
        }
    }
    return $sections
}

function Get-WinCCIniValue {
    param([object]$Sections, [string]$Section, [string]$Key)

    foreach ($sectionName in $Sections.Keys) {
        if ($sectionName -ieq $Section) {
            foreach ($keyName in $Sections[$sectionName].Keys) {
                if ($keyName -ieq $Key) {
                    return [string]$Sections[$sectionName][$keyName]
                }
            }
        }
    }
    return $null
}

# Finds the start picture of the project from the file system only. Fails closed: when the computer folder is unknown or
# ambiguous nothing is guessed, and the candidates are listed.
function Get-WinCCStartPicture {
    param([string]$ProjectDirectory, [string]$OwnName)

    $result = [ordered]@{
        OwnNameFolder = $null
        GraCSIniPath = $null
        GraCSIniExists = $false
        BasePicture = $null
        BasePicturePath = $null
        BasePictureExists = $false
        OwnNameCandidates = @()
        GraCSIni = $null
        StartPictureWarning = $null
    }
    $warnings = New-Object 'System.Collections.Generic.List[string]'
    try {
        $candidates = @(Get-ChildItem -LiteralPath $ProjectDirectory -Directory -ErrorAction Stop |
            Where-Object { Test-Path -LiteralPath (Join-Path -Path $_.FullName -ChildPath 'GraCS\GraCS.ini') -PathType Leaf } |
            ForEach-Object { $_.Name })
    }
    catch {
        $candidates = @()
        $warnings.Add("The project directory '$ProjectDirectory' could not be read: $($_.Exception.Message)")
    }
    $result.OwnNameCandidates = $candidates

    $folderName = $null
    if (-not [string]::IsNullOrWhiteSpace($OwnName)) {
        $match = @($candidates | Where-Object { $_ -ieq $OwnName.Trim() })
        if ($match.Count -eq 1) {
            $folderName = $match[0]
        }
        else {
            $warnings.Add("No GraCS\GraCS.ini under '$ProjectDirectory\$OwnName' (Own Name '$OwnName'). Computer folders that have one: $(if ($candidates.Count -gt 0) { $candidates -join ', ' } else { 'none' }). Nothing was guessed.")
        }
    }
    elseif ($candidates.Count -eq 1) {
        $folderName = $candidates[0]
        $warnings.Add("The Own Name was not given; the only computer folder with a GraCS.ini ('$folderName') was used.")
    }
    else {
        $warnings.Add("The Own Name was not given and $($candidates.Count) computer folders have a GraCS.ini ($($candidates -join ', ')); nothing was guessed. Pass -OwnName.")
    }

    if ($null -ne $folderName) {
        $result.OwnNameFolder = $folderName
        $iniPath = Join-Path -Path $ProjectDirectory -ChildPath "$folderName\GraCS\GraCS.ini"
        $result.GraCSIniPath = $iniPath
        $result.GraCSIniExists = $true
        $ini = ConvertFrom-WinCCIni -Text (Read-WinCCIniText -Path $iniPath)
        $result.GraCSIni = $ini
        $base = Get-WinCCIniValue -Sections $ini -Section 'General' -Key 'BasePicture'
        if ([string]::IsNullOrWhiteSpace($base)) {
            $warnings.Add("GraCS.ini has no BasePicture value, so no start picture is configured for '$folderName'.")
        }
        else {
            $base = $base.Trim().Replace('/', '\')
            $result.BasePicture = $base
            $pictureRoot = [IO.Path]::GetFullPath((Join-Path -Path $ProjectDirectory -ChildPath 'GraCS')).TrimEnd('\') + '\'
            $full = $(if ([IO.Path]::IsPathRooted($base)) { [IO.Path]::GetFullPath($base) } else { [IO.Path]::GetFullPath((Join-Path -Path $pictureRoot -ChildPath $base)) })
            $result.BasePicturePath = $full
            if (-not $full.StartsWith($pictureRoot, [StringComparison]::OrdinalIgnoreCase)) {
                $warnings.Add("BasePicture '$base' resolves outside the project's GraCS folder ('$full'); it is not treated as an existing start picture.")
            }
            else {
                try { $result.BasePictureExists = [bool](Test-Path -LiteralPath $full -PathType Leaf -ErrorAction Stop) } catch { $result.BasePictureExists = $false }
                if (-not $result.BasePictureExists) {
                    $warnings.Add("The start picture file '$full' does not exist.")
                }
            }
        }
    }
    if ($warnings.Count -gt 0) {
        $result.StartPictureWarning = $warnings -join ' '
    }
    return [pscustomobject]$result
}

function Get-WinCCProjectInfoText {
    param([string]$InfoPath, [string]$CommandPath)

    if (-not [string]::IsNullOrWhiteSpace($InfoPath)) {
        return (Get-Content -LiteralPath $InfoPath -Raw -ErrorAction Stop)
    }
    . (Join-Path -Path $PSScriptRoot -ChildPath 'Resolve-WinCCStartStopPath.ps1')
    $startStop = Resolve-WinCCStartStopPath -CommandPath $CommandPath
    $reportPath = Join-Path ([IO.Path]::GetTempPath()) ('WinCC-project-paths-' + [guid]::NewGuid().ToString('N') + '.txt')
    try {
        & $startStop "/out:$reportPath" 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "CCStartStop project inspection exited with code $LASTEXITCODE."
        }
        if (-not (Test-Path -LiteralPath $reportPath -PathType Leaf)) {
            throw 'CCStartStop did not create its project-information report.'
        }
        return (Get-Content -LiteralPath $reportPath -Raw -ErrorAction Stop)
    }
    finally {
        if (Test-Path -LiteralPath $reportPath -PathType Leaf) {
            Remove-Item -LiteralPath $reportPath -Force
        }
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    if ($PSCmdlet.ParameterSetName -eq 'File') {
        if (-not (Test-Path -LiteralPath $ProjectFile -PathType Leaf)) {
            throw "The project file '$ProjectFile' does not exist."
        }
        $info = [pscustomobject]@{ ProjectFile = $ProjectFile; OwnName = $OwnName }
    }
    else {
        $info = ConvertFrom-WinCCProjectInfo -InfoText (Get-WinCCProjectInfoText -InfoPath $InfoPath -CommandPath $CommandPath)
    }
    $paths = Resolve-WinCCProjectPaths -ProjectFile $info.ProjectFile -OwnName $info.OwnName -ComputerName $env:COMPUTERNAME -ShareLookup { param($name) Get-WinCCLocalSharePath -ShareName $name }
    $pictureFolder = Join-Path -Path $paths.ProjectDirectory -ChildPath 'GraCS'
    # A folder on an unreachable server makes Test-Path raise instead of returning false.
    try { $pictureFolderExists = [bool](Test-Path -LiteralPath $pictureFolder -PathType Container -ErrorAction Stop) } catch { $pictureFolderExists = $false }
    $paths | Add-Member -NotePropertyName PictureFolder -NotePropertyValue $pictureFolder
    $paths | Add-Member -NotePropertyName PictureFolderExists -NotePropertyValue $pictureFolderExists
    $start = Get-WinCCStartPicture -ProjectDirectory $paths.ProjectDirectory -OwnName $info.OwnName
    foreach ($property in $start.PSObject.Properties) {
        $paths | Add-Member -NotePropertyName $property.Name -NotePropertyValue $property.Value
    }
    $paths
}
