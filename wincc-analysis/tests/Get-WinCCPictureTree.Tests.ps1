[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\Get-WinCCPictureTree.ps1'

# Parse syntax
$tokens = $null
$parseErrors = $null
$null = [System.Management.Automation.Language.Parser]::ParseInput((Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8), [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)
    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

$tempDir = Join-Path ([IO.Path]::GetTempPath()) ('WinCCPicTreeTests-' + [guid]::NewGuid().ToString('N'))
$projDir = Join-Path $tempDir 'DemoProj'
$gracs = Join-Path $projDir 'GraCS'
$outDir = Join-Path $tempDir 'Out'
[void](New-Item -ItemType Directory -Path $gracs, (Join-Path $gracs 'Sub'), (Join-Path $gracs 'Tablet'), $outDir -Force)

try {
    # Start.pdl -> Sub\Child.pdl (via UTF-16 LE no-BOM companion JSON PictureWindow)
    Set-Content -LiteralPath (Join-Path $gracs 'Start.pdl') -Value 'start' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $gracs 'Start.sav') -Value 'backup' -Encoding ASCII
    $startJson = @{
        v = '1'
        items = @(
            @{ props = @{ ObjectName = 'PW_Body'; Type = 'CBuBWndObj'; PictureName = 'Sub\Child.pdl' } },
            @{ props = @{ ObjectName = 'SVG1'; Type = 'CGeSvgObject'; PictureName = '4294967295.0.3.0.0.0' } }
        )
    }
    $utf16NoBom = New-Object System.Text.UnicodeEncoding($false, $false)
    [IO.File]::WriteAllText((Join-Path $gracs 'Start.json'), ($startJson | ConvertTo-Json -Depth 6), $utf16NoBom)

    # Sub\Child.pdl -> Start.pdl (cycle back to Start.pdl!)
    Set-Content -LiteralPath (Join-Path $gracs 'Sub\Child.pdl') -Value 'void GoHome() { OpenPicture("Start.pdl"); }' -Encoding ASCII

    # Disconnected subtree: Tablet\Main.pdl -> Tablet\Page1.pdl
    Set-Content -LiteralPath (Join-Path $gracs 'Tablet\Main.pdl') -Value 'HMIRuntime.BaseScreenName = "Tablet\Page1"' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $gracs 'Tablet\Page1.pdl') -Value 'page1' -Encoding ASCII

    # Isolated orphan
    Set-Content -LiteralPath (Join-Path $gracs 'Unused.pdl') -Value 'unused' -Encoding ASCII

    $outJson = Join-Path $outDir 'tree.json'
    $raw = powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $scriptPath -PictureFolder $gracs -StartPicture 'Start.pdl' -OutputPath $outJson
    $tree = $raw | ConvertFrom-Json

    Assert-Equal $tree.Status 'Success' 'Tree generation must succeed'
    Assert-Equal $tree.TotalPictures 5 'Must find 5 pictures'
    Assert-Equal $tree.StartPicture 'Start.pdl' 'StartPicture must be Start.pdl'
    Assert-Equal $tree.PictureTreeManager.Status 'UnavailableOffline' 'Must clearly label PTM DB boundary'
    Assert-Equal $tree.FolderTree.PictureCount 5 'FolderTree root must count 5 pictures'

    # NavigationTree: Start.pdl -> Sub\Child.pdl -> Start.pdl (IsCycle = true)
    Assert-Equal $tree.NavigationTree.Picture 'Start.pdl' 'NavigationTree root must be Start.pdl'
    Assert-Equal @($tree.NavigationTree.Children).Count 1 'Start.pdl must have 1 resolved child (SVG graphic ID ignored)'
    $child = $tree.NavigationTree.Children[0]
    Assert-Equal $child.Picture 'Sub\Child.pdl' 'Child must be Sub\Child.pdl'
    Assert-Equal $child.EdgeKind 'PictureWindow' 'EdgeKind must be PictureWindow'
    Assert-Equal $child.Evidence 'read' 'Evidence must be read'
    Assert-Equal @($child.Children).Count 1 'Sub\Child.pdl must show cycle edge back to Start.pdl'
    Assert-Equal $child.Children[0].IsCycle $true 'Back-edge to Start.pdl must be marked IsCycle=true'

    # DisconnectedTrees: Tablet\Main.pdl -> Tablet\Page1.pdl
    Assert-Equal @($tree.DisconnectedTrees).Count 1 'Must identify 1 disconnected subtree'
    Assert-Equal $tree.DisconnectedTrees[0].Picture 'Tablet\Main.pdl' 'Disconnected root must be Tablet\Main.pdl'
    Assert-Equal $tree.DisconnectedTrees[0].Children[0].Picture 'Tablet\Page1.pdl' 'Disconnected child must be Tablet\Page1.pdl'

    # IsolatedOrphans: Unused.pdl only
    Assert-Equal @($tree.IsolatedOrphans).Count 1 'Must identify 1 isolated orphan'
    Assert-Equal $tree.IsolatedOrphans[0] 'Unused.pdl' 'Isolated orphan must be Unused.pdl'

    # Verify -AsTree text output
    $textOut = (powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $scriptPath -PictureFolder $gracs -StartPicture 'Start.pdl' -AsTree) -join "`n"
    if ($textOut -notmatch 'Folder Tree' -or $textOut -notmatch 'CYCLE' -or $textOut -notmatch 'Tablet\\Main\.pdl') {
        throw 'AsTree output missing expected sections or cycle marker.'
    }

    # Verify -AsMermaid folder-grouped architecture diagram (solid for read, dashed for inferred)
    $mermaidOut = (powershell.exe -NoProfile -STA -File $scriptPath -PictureFolder $gracs -StartPicture 'Start.pdl' -AsMermaid) -join "`n"
    if ($mermaidOut -notmatch 'flowchart TB' -or $mermaidOut -notmatch 'subgraph SG_' -or $mermaidOut -notmatch '-->\|"PictureWindow:PW_Body \(read\)"\|' -or $mermaidOut -notmatch '-\.->\|"OpenPicture \(inferred\)"\|') {
        throw "AsMermaid output missing expected folder subgraphs or read/inferred arrow styles:`n$mermaidOut"
    }

    # Verify -GroupByRole Mermaid grouping
    $roleMermaid = (powershell.exe -NoProfile -STA -File $scriptPath -PictureFolder $gracs -StartPicture 'Start.pdl' -AsMermaid -GroupByRole) -join "`n"
    if ($roleMermaid -notmatch 'subgraph SG_1_User_Process_Pictures\["User Process Pictures - 5 pictures"\]') {
        throw "GroupByRole Mermaid output missing expected role subgraph:`n$roleMermaid"
    }

    # Safety rule: OutputPath inside project folder must be refused
    $insidePath = Join-Path $projDir 'bad-tree.json'
    $refused = $false
    try {
        powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $scriptPath -PictureFolder $gracs -OutputPath $insidePath 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) { $refused = $true }
    }
    catch { $refused = $true }
    Assert-Equal $refused $true 'OutputPath inside project directory must be refused'

    Write-Host 'PASS: Get-WinCCPictureTree offline tests passed (folder tree, navigation tree, cycle detection, disconnected subtrees, SVG filter, AsTree, and project-boundary safety).'
}
finally {
    if (Test-Path -LiteralPath $tempDir) {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
