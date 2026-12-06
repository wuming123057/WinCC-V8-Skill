[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\Get-WinCCProjectPaths.ps1'
$source = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}
$expectedFunctions = @('ConvertFrom-WinCCProjectInfo', 'Get-WinCCLocalSharePath', 'Test-WinCCLocalServer', 'Resolve-WinCCProjectPaths', 'Read-WinCCIniText', 'ConvertFrom-WinCCIni', 'Get-WinCCIniValue', 'Get-WinCCStartPicture')
$functions = @($syntax.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $expectedFunctions
}, $true))
if ($functions.Count -ne $expectedFunctions.Count) {
    throw 'Expected project-path functions were not found.'
}
foreach ($function in $functions) {
    . ([scriptblock]::Create($function.Extent.Text))
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)

    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

# The report format observed on the target.
$observed = "Opened Project: \\SERVER2023\WinCC_Project_Test001\Test001.mcp`r`nRuntime active: no`r`nProjecttype: Single-User Project`r`nOwn Name: SERVER2023`r`nOwn redundancy state: Uninitialized`r`n"
$info = ConvertFrom-WinCCProjectInfo -InfoText $observed
Assert-Equal $info.ProjectFile '\\SERVER2023\WinCC_Project_Test001\Test001.mcp' 'The opened project is read from the report'
Assert-Equal $info.OwnName 'SERVER2023' 'The own computer name is read from the report'
Assert-Equal (ConvertFrom-WinCCProjectInfo -InfoText "Opened Project: D:\P\P.mcp").OwnName $null 'A report without an own name is accepted'
foreach ($text in @('No Project open', '', "Runtime active: no`r`nOwn Name: A")) {
    $threw = $false
    try { [void](ConvertFrom-WinCCProjectInfo -InfoText $text) } catch { $threw = $true }
    Assert-Equal $threw $true "A report without an opened project must fail: '$text'"
}

$script:LookupCalls = New-Object 'System.Collections.Generic.List[string]'
function New-Lookup {
    param([hashtable]$Shares)

    $script:LookupCalls.Clear()
    $calls = $script:LookupCalls
    return { param($name) $calls.Add($name); $Shares[$name] }.GetNewClosure()
}
$shares = @{ 'WinCC_Project_Test001' = 'C:\Project\Test001'; 'C$' = 'C:\'; 'Plant' = 'D:\Plants\' }

$r = Resolve-WinCCProjectPaths -ProjectFile $info.ProjectFile -OwnName 'SERVER2023' -ComputerName 'SERVER2023' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.Resolution 'LocalShare' 'A UNC path on this computer resolves to its share folder'
Assert-Equal $r.LocalProjectFile 'C:\Project\Test001\Test001.mcp' 'The local project file'
Assert-Equal $r.ProjectDirectory 'C:\Project\Test001' 'The local project directory'
Assert-Equal $r.Warning $null 'A resolved path has no warning'
Assert-Equal $r.Share 'WinCC_Project_Test001' 'The share name is reported'

$r = Resolve-WinCCProjectPaths -ProjectFile '\\SERVER2023\C$\Siemens\Demo\Demo.mcp' -OwnName 'SERVER2023' -ComputerName 'X' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.LocalProjectFile 'C:\Siemens\Demo\Demo.mcp' 'A share rooted at a drive keeps a single backslash'
$r = Resolve-WinCCProjectPaths -ProjectFile '\\SERVER2023\Plant\Line1\P.mcp' -OwnName 'SERVER2023' -ComputerName 'X' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.LocalProjectFile 'D:\Plants\Line1\P.mcp' 'A share with a trailing backslash and a subfolder resolves'
Assert-Equal $r.ProjectDirectory 'D:\Plants\Line1' 'The directory follows the subfolder'

foreach ($server in @('server2023', 'SERVER2023.corp.local', 'localhost')) {
    $r = Resolve-WinCCProjectPaths -ProjectFile "\\$server\WinCC_Project_Test001\Test001.mcp" -OwnName 'SERVER2023' -ComputerName 'OTHER' -ShareLookup (New-Lookup $shares)
    Assert-Equal $r.Resolution 'LocalShare' "The server name '$server' is this computer"
}
$r = Resolve-WinCCProjectPaths -ProjectFile '\\SERVER2023\WinCC_Project_Test001\Test001.mcp' -OwnName $null -ComputerName 'server2023' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.Resolution 'LocalShare' 'The computer name is used when the report has no own name'

$r = Resolve-WinCCProjectPaths -ProjectFile '\\SERVER20230\WinCC_Project_Test001\Test001.mcp' -OwnName 'SERVER2023' -ComputerName 'SERVER2023' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.Resolution 'RemoteUnc' 'A server that merely starts with this computer name is another computer'
Assert-Equal $script:LookupCalls.Count 0 'A remote server must never be resolved through the local share table'
Assert-Equal $r.LocalProjectFile $null 'A remote project has no local file'
Assert-Equal $r.ProjectDirectory '\\SERVER20230\WinCC_Project_Test001' 'A remote project keeps its UNC directory'
if ([string]::IsNullOrWhiteSpace($r.Warning)) { throw 'A remote project must carry a warning about saving through UNC.' }

$r = Resolve-WinCCProjectPaths -ProjectFile '\\SERVER2023\Unknown\Test001.mcp' -OwnName 'SERVER2023' -ComputerName 'SERVER2023' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.Resolution 'UncUnresolved' 'An unknown share on this computer is reported, not guessed'
Assert-Equal $r.ProjectDirectory '\\SERVER2023\Unknown' 'The UNC directory is kept'
if ([string]::IsNullOrWhiteSpace($r.Warning)) { throw 'An unresolved share must carry a warning.' }

$r = Resolve-WinCCProjectPaths -ProjectFile 'D:\Siemens\Demo\Demo.mcp' -OwnName 'SERVER2023' -ComputerName 'SERVER2023' -ShareLookup (New-Lookup $shares)
Assert-Equal $r.Resolution 'LocalPath' 'A drive path is already local'
Assert-Equal $r.ProjectDirectory 'D:\Siemens\Demo' 'The directory of a drive path'
Assert-Equal $script:LookupCalls.Count 0 'A drive path needs no share lookup'

Assert-Equal (Get-WinCCLocalSharePath -ShareName ('NoSuchShare_' + [guid]::NewGuid().ToString('N'))) $null 'An unknown share must give no path, not an error'

# ---- Start picture: GraCS.ini of the computer folder ----
$project = Join-Path ([IO.Path]::GetTempPath()) ('WinCCStartPictureTests-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $project)
function New-ComputerIni {
    param([string]$Computer, [string]$Text, [string]$Encoding = 'utf16')

    $folder = Join-Path $project "$Computer\GraCS"
    [void](New-Item -ItemType Directory -Path $folder -Force)
    $bytes = switch ($Encoding) {
        'utf16' { [byte[]](0xFF, 0xFE) + [Text.Encoding]::Unicode.GetBytes($Text) }
        'utf16be' { [byte[]](0xFE, 0xFF) + [Text.Encoding]::BigEndianUnicode.GetBytes($Text) }
        'utf8bom' { [byte[]](0xEF, 0xBB, 0xBF) + [Text.Encoding]::UTF8.GetBytes($Text) }
        'ansi' { [Text.Encoding]::Default.GetBytes($Text) }
        'bomonly' { [byte[]](0xFF, 0xFE) }
    }
    [IO.File]::WriteAllBytes((Join-Path $folder 'GraCS.ini'), $bytes)
}
function New-Picture {
    param([string]$Relative)

    $path = Join-Path $project "GraCS\$Relative"
    [void](New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force)
    Set-Content -LiteralPath $path -Value 'x'
}
try {
    $ini = "[General]`r`nBasePicture=Electronics\Framework\Start.Pdl`r`nFilePrefix=@`r`n[MainWindow]`r`nFullScreen=1`r`n"
    New-ComputerIni 'SERVER2023' $ini
    New-Picture 'Electronics\Framework\Start.Pdl'

    # Every encoding a GraCS.ini could plausibly have decodes to the same text.
    foreach ($encoding in @('utf16', 'utf16be', 'utf8bom', 'ansi')) {
        New-ComputerIni 'SERVER2023' $ini $encoding
        Assert-Equal (Read-WinCCIniText -Path (Join-Path $project 'SERVER2023\GraCS\GraCS.ini')) $ini "The ini text must decode from $encoding"
    }
    New-ComputerIni 'SERVER2023' $ini

    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
    Assert-Equal $s.OwnNameFolder 'SERVER2023' 'The computer folder is the Own Name'
    Assert-Equal $s.GraCSIniPath (Join-Path $project 'SERVER2023\GraCS\GraCS.ini') 'The ini path'
    Assert-Equal $s.GraCSIniExists $true 'The ini exists'
    Assert-Equal $s.BasePicture 'Electronics\Framework\Start.Pdl' 'The base picture is read, with its subfolder'
    Assert-Equal $s.BasePicturePath (Join-Path $project 'GraCS\Electronics\Framework\Start.Pdl') 'The full path is <project>\GraCS plus the value'
    Assert-Equal $s.BasePictureExists $true 'The start picture file exists'
    Assert-Equal $s.StartPictureWarning $null 'A clean start picture has no warning'
    Assert-Equal $s.GraCSIni['MainWindow']['FullScreen'] '1' 'Other settings are returned too'
    Assert-Equal (Get-WinCCIniValue -Sections $s.GraCSIni -Section 'general' -Key 'BASEPICTURE') 'Electronics\Framework\Start.Pdl' 'Lookups ignore case'

    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'server2023'
    Assert-Equal $s.OwnNameFolder 'SERVER2023' 'The Own Name matches without case; the real folder name is reported'

    New-ComputerIni 'SERVER2023' "[General]`r`nBasePicture=Electronics/Framework/Start.Pdl`r`n"
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
    Assert-Equal $s.BasePicture 'Electronics\Framework\Start.Pdl' 'Forward slashes are normalized'
    Assert-Equal $s.BasePictureExists $true 'The normalized path exists'

    New-ComputerIni 'SERVER2023' "[General]`r`nBasePicture=Gone.Pdl`r`n"
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
    Assert-Equal $s.BasePictureExists $false 'A missing start picture file is reported'
    if ($s.StartPictureWarning -notlike '*does not exist*') { throw 'A missing start picture needs a warning.' }
    Assert-Equal $s.BasePicturePath (Join-Path $project 'GraCS\Gone.Pdl') 'The expected path is still shown'

    foreach ($text in @("[General]`r`nBasePicture=`r`n", "[General]`r`nFilePrefix=@`r`n", "BasePicture=Start.Pdl`r`n", "[Other]`r`nBasePicture=Start.Pdl`r`n")) {
        New-ComputerIni 'SERVER2023' $text
        $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
        Assert-Equal $s.BasePicture $null "No [General] BasePicture means no start picture: $($text -replace '\r?\n',' | ')"
        if ($s.StartPictureWarning -notlike '*no BasePicture*') { throw 'An empty or missing BasePicture needs a warning.' }
    }

    New-ComputerIni 'SERVER2023' $null 'bomonly'
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
    Assert-Equal $s.GraCSIniExists $true 'A BOM-only ini is an existing, empty ini'
    Assert-Equal $s.BasePicture $null 'An empty ini has no start picture'

    foreach ($escape in @('..\Outside\Start.Pdl', '..\..\Windows\win.ini', 'C:\Windows\win.ini')) {
        New-ComputerIni 'SERVER2023' "[General]`r`nBasePicture=$escape`r`n"
        $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
        Assert-Equal $s.BasePictureExists $false "A value outside GraCS is never reported as the start picture: $escape"
        if ($s.StartPictureWarning -notlike '*outside*GraCS*') { throw "A value outside GraCS needs a warning: $escape" }
    }

    # Own Name unknown or ambiguous: nothing is guessed.
    New-ComputerIni 'SERVER2023' $ini
    New-ComputerIni 'WIN-OTHER' "[General]`r`nBasePicture=Other.Pdl`r`n"
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName $null
    Assert-Equal $s.OwnNameFolder $null 'Two computer folders and no Own Name: nothing is chosen'
    Assert-Equal ($s.OwnNameCandidates -join ',') 'SERVER2023,WIN-OTHER' 'The candidates are listed'
    if ($s.StartPictureWarning -notlike '*nothing was guessed*') { throw 'An ambiguous project needs a warning.' }
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'WIN-OTHER'
    Assert-Equal $s.BasePicture 'Other.Pdl' 'Each computer has its own start picture'
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'NOBODY'
    Assert-Equal $s.OwnNameFolder $null 'An Own Name without a folder is not replaced by another computer'
    if ($s.StartPictureWarning -notlike '*NOBODY*nothing was guessed*') { throw 'A missing Own Name folder needs a warning that lists the candidates.' }

    Remove-Item -LiteralPath (Join-Path $project 'WIN-OTHER') -Recurse -Force
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName $null
    Assert-Equal $s.OwnNameFolder 'SERVER2023' 'One computer folder and no Own Name: it is used, with a warning'
    if ($s.StartPictureWarning -notlike '*Own Name was not given*') { throw 'Using the only candidate must be disclosed.' }

    # Empty GraCS.ini files elsewhere in the project (project-level GraCS, PAS) are not computer folders' ini.
    New-Item -ItemType Directory -Path (Join-Path $project 'PAS') | Out-Null
    [IO.File]::WriteAllBytes((Join-Path $project 'PAS\GraCS.ini'), [byte[]](0xFF, 0xFE))
    [IO.File]::WriteAllBytes((Join-Path $project 'GraCS\GraCS.ini'), [byte[]](0xFF, 0xFE))
    $s = Get-WinCCStartPicture -ProjectDirectory $project -OwnName 'SERVER2023'
    Assert-Equal ($s.OwnNameCandidates -join ',') 'SERVER2023' 'Only <computer>\GraCS\GraCS.ini counts; PAS and the project-level GraCS do not'

    Assert-Equal (Get-WinCCStartPicture -ProjectDirectory (Join-Path $project 'nope') -OwnName 'SERVER2023').OwnNameFolder $null 'An unreadable project directory is reported, not an error'

    # The script without CCStartStop, on a folder: -ProjectFile / -OwnName.
    Set-Content -LiteralPath (Join-Path $project 'Demo.mcp') -Value 'x'
    New-ComputerIni 'SERVER2023' $ini
    $out = powershell.exe -NoProfile -Command "& '$scriptPath' -ProjectFile '$(Join-Path $project 'Demo.mcp')' -OwnName 'SERVER2023' | Select-Object * -ExcludeProperty GraCSIni | ConvertTo-Json" | Out-String | ConvertFrom-Json
    Assert-Equal $out.Resolution 'LocalPath' 'A project file path is local'
    Assert-Equal $out.BasePicturePath (Join-Path $project 'GraCS\Electronics\Framework\Start.Pdl') 'The script reports the full start picture path'
    Assert-Equal $out.BasePictureExists $true 'The script reports that it exists'
    $previousPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        powershell.exe -NoProfile -File $scriptPath -ProjectFile (Join-Path $project 'Missing.mcp') *> $null
        $missingExit = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousPreference
    }
    if ($missingExit -eq 0) { throw 'A missing project file must fail.' }
}
finally {
    Remove-Item -LiteralPath $project -Recurse -Force
}

# The script end to end on a saved report; results do not depend on this machine's shares.
$work = Join-Path ([IO.Path]::GetTempPath()) ('WinCCProjectPathsTests-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $work)
try {
    $reportFile = Join-Path $work 'info.txt'
    foreach ($case in @(
        @{ Text = "Opened Project: \\unreachable-$([guid]::NewGuid().ToString('N').Substring(0,6)).invalid\Share\Demo.mcp`r`nOwn Name: SOMEBODY"; Resolution = 'RemoteUnc'; Folder = '\GraCS' },
        @{ Text = "Opened Project: D:\No\Such\Demo.mcp`r`nOwn Name: SOMEBODY"; Resolution = 'LocalPath'; Folder = 'D:\No\Such\GraCS' }
    )) {
        Set-Content -LiteralPath $reportFile -Value $case.Text
        $json = powershell.exe -NoProfile -Command "& '$scriptPath' -InfoPath '$reportFile' | ConvertTo-Json" | Out-String
        if ($LASTEXITCODE -ne 0) { throw "The script failed for '$($case.Resolution)'." }
        $out = $json | ConvertFrom-Json -ErrorAction Stop
        Assert-Equal $out.Resolution $case.Resolution 'The script must report the resolution'
        if (-not $out.PictureFolder.EndsWith($case.Folder)) { throw "PictureFolder '$($out.PictureFolder)' must end with '$($case.Folder)'." }
        Assert-Equal $out.PictureFolderExists $false 'A folder that does not exist must be reported as such'
    }
    Set-Content -LiteralPath $reportFile -Value 'No Project open'
    $previousPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        powershell.exe -NoProfile -File $scriptPath -InfoPath $reportFile *> $null
        $exitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousPreference
    }
    if ($exitCode -eq 0) { throw 'The script must fail when no project is open.' }
}
finally {
    Remove-Item -LiteralPath $work -Recurse -Force
}

'PASS: project path resolution (report parsing, UNC to local share, drive and remote paths, unresolved shares, no lookup for remote servers, script output) and start picture (GraCS.ini encodings, Own Name folder choice, subfolders, missing, empty and escaping BasePicture, ambiguous computers, -ProjectFile). Read-only; WinCC was not contacted.'
