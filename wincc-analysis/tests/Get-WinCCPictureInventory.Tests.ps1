[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\Get-WinCCPictureInventory.ps1'
$source = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}
$expectedFunctions = @('Test-WinCCPathEqual', 'Get-WinCCPictureInventory', 'Compare-WinCCPictureInventory', 'Assert-WinCCOutsideProject')
$functions = @($syntax.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $expectedFunctions
}, $true))
if ($functions.Count -ne $expectedFunctions.Count) {
    throw 'Expected inventory functions were not found.'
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

function Assert-Throws {
    param([scriptblock]$Action, [string]$Pattern, [string]$Message)

    $threw = $false
    try { & $Action } catch {
        $threw = $true
        if ($_.Exception.Message -notlike $Pattern) { throw "$Message (message was '$($_.Exception.Message)')." }
    }
    if (-not $threw) { throw "$Message (no error)." }
}

$work = Join-Path ([IO.Path]::GetTempPath()) ('WinCCInventoryTests-' + [guid]::NewGuid().ToString('N'))
$project = Join-Path $work 'Project'
$outside = Join-Path $work 'Analysis'
[void](New-Item -ItemType Directory -Path $project, $outside)

function New-File {
    param([string]$Relative, [string]$Content = 'x')

    $path = Join-Path $project $Relative
    [void](New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force)
    Set-Content -LiteralPath $path -Value $Content -NoNewline
    return $path
}

try {
    # A project with subfolders, upper-case extensions, backups and non-picture files.
    [void](New-File 'GraCS\Electronics\Framework\Start.Pdl' 'start')
    [void](New-File 'GraCS\Electronics\Framework\Start.sav' 'start backup')
    [void](New-File 'GraCS\Electronics\Content\Overview.pdl' 'overview')
    [void](New-File 'GraCS\Electronics\Content\Overview.sav' 'overview backup')
    [void](New-File 'GraCS\Electronics\Content\Detail.PDL' 'detail')
    [void](New-File 'GraCS\Electronics\Content\Deep\Nested\Leaf.Pdl' 'leaf')
    [void](New-File 'GraCS\Root.pdl' 'root')
    [void](New-File 'GraCS\logo.bmp' 'bmp')
    [void](New-File 'GraCS\notes.txt' 'notes')
    [void](New-File 'GraCS\Orphan.sav' 'a backup without a picture')
    $ini = "[General]`r`nBasePicture=Electronics\Framework\Start.Pdl`r`n"
    $iniPath = Join-Path $project 'SERVER2023\GraCS\GraCS.ini'
    [void](New-Item -ItemType Directory -Path (Split-Path $iniPath -Parent) -Force)
    [IO.File]::WriteAllBytes($iniPath, [byte[]](0xFF, 0xFE) + [Text.Encoding]::Unicode.GetBytes($ini))
    $mcp = New-File 'Demo.mcp'

    $startPath = Join-Path $project 'GraCS\Electronics\Framework\Start.Pdl'
    $inventory = Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath
    Assert-Equal $inventory.Totals.Pictures 5 'Every .pdl is listed, whatever the case of the extension, at any depth'
    Assert-Equal ($inventory.Pictures | ForEach-Object { $_.RelativePath } | Out-String).Contains('.sav') $false 'Backup files are not pictures'
    Assert-Equal (@($inventory.Pictures | ForEach-Object { $_.RelativePath }) -join '|') 'Electronics\Content\Deep\Nested\Leaf.Pdl|Electronics\Content\Detail.PDL|Electronics\Content\Overview.pdl|Electronics\Framework\Start.Pdl|Root.pdl' 'Pictures are sorted by path, relative to GraCS'
    Assert-Equal $inventory.Totals.BackupFiles 3 'All .sav files are counted, also the one without a picture'
    Assert-Equal $inventory.Totals.OtherFiles 2 'Other files are counted, not listed'
    Assert-Equal @($inventory.Pictures | Where-Object IsStartPicture).Count 1 'Exactly one picture is the start picture'
    Assert-Equal (@($inventory.Pictures | Where-Object IsStartPicture)[0].RelativePath) 'Electronics\Framework\Start.Pdl' 'The start picture is flagged by its full path'
    Assert-Equal (@($inventory.Pictures | Where-Object HasBackup | ForEach-Object { $_.Name }) -join ',') 'Overview.pdl,Start.Pdl' 'HasBackup follows the .sav next to the picture'
    $root = $inventory.Pictures | Where-Object Name -eq 'Root.pdl'
    Assert-Equal $root.Folder '.' 'A picture directly in GraCS belongs to the folder "."'
    Assert-Equal (@($inventory.Folders | ForEach-Object { $_.Folder }) -join '|') '.|Electronics\Content|Electronics\Content\Deep\Nested|Electronics\Framework' 'Folders are listed with their own pictures'
    Assert-Equal ($inventory.Folders | Where-Object Folder -eq 'Electronics\Content').Pictures 2 'A folder counts only its own pictures'
    Assert-Equal $inventory.Totals.TotalBytes ($inventory.Pictures | Measure-Object SizeBytes -Sum).Sum 'The total size is the sum of the pictures'
    if ($inventory.Pictures[0].Fingerprint -notmatch '^\d+\|\d+$') { throw 'A fingerprint is size|ticks.' }
    $none = Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $null
    Assert-Equal @($none.Pictures | Where-Object IsStartPicture).Count 0 'No start picture path: nothing is flagged'
    $upperStart = Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath.ToUpperInvariant()
    Assert-Equal @($upperStart.Pictures | Where-Object IsStartPicture).Count 1 'The start picture path matches without case'

    # Comparison for incremental analysis.
    $before = $inventory.Pictures
    $leaf = Join-Path $project 'GraCS\Electronics\Content\Deep\Nested\Leaf.Pdl'
    Set-Content -LiteralPath $leaf -Value 'leaf changed and longer' -NoNewline
    [void](New-File 'GraCS\Electronics\Content\Brand New.pdl' 'new')
    Remove-Item -LiteralPath (Join-Path $project 'GraCS\Root.pdl')
    $after = (Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath).Pictures
    $diff = Compare-WinCCPictureInventory -Previous $before -Current $after
    Assert-Equal ($diff.Added -join '|') 'Electronics\Content\Brand New.pdl' 'A new picture is Added'
    Assert-Equal ($diff.Removed -join '|') 'Root.pdl' 'A deleted picture is Removed'
    Assert-Equal ($diff.Changed -join '|') 'Electronics\Content\Deep\Nested\Leaf.Pdl' 'A picture with another size or time is Changed'
    Assert-Equal $diff.Unchanged 3 'The rest is Unchanged'
    $noChange = Compare-WinCCPictureInventory -Previous $after -Current $after
    Assert-Equal ($noChange.Added.Count + $noChange.Removed.Count + $noChange.Changed.Count) 0 'Identical inventories have no changes'

    # The fingerprint is both size and time: either alone is a change.
    $target = Join-Path $project 'GraCS\Electronics\Content\Overview.pdl'
    $stamp = (Get-Item -LiteralPath $target).LastWriteTimeUtc
    $snapshot = (Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath).Pictures
    Set-Content -LiteralPath $target -Value 'a different, longer content' -NoNewline
    (Get-Item -LiteralPath $target).LastWriteTimeUtc = $stamp
    $sizeOnly = Compare-WinCCPictureInventory -Previous $snapshot -Current (Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath).Pictures
    Assert-Equal ($sizeOnly.Changed -join '|') 'Electronics\Content\Overview.pdl' 'A size change with the same time is a change'
    $snapshot = (Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath).Pictures
    (Get-Item -LiteralPath $target).LastWriteTimeUtc = $stamp.AddMinutes(7)
    $timeOnly = Compare-WinCCPictureInventory -Previous $snapshot -Current (Get-WinCCPictureInventory -PictureFolder (Join-Path $project 'GraCS') -StartPicturePath $startPath).Pictures
    Assert-Equal ($timeOnly.Changed -join '|') 'Electronics\Content\Overview.pdl' 'A time change with the same size is a change'
    $renamedCase = $after | ForEach-Object { $copy = $_.PSObject.Copy(); $copy.RelativePath = $copy.RelativePath.ToUpperInvariant(); $copy }
    Assert-Equal (Compare-WinCCPictureInventory -Previous $after -Current $renamedCase).Added.Count 0 'Paths compare without case'
    $empty = Compare-WinCCPictureInventory -Previous @() -Current $after
    Assert-Equal $empty.Added.Count $after.Count 'Against an empty inventory everything is Added'

    Assert-Throws { Assert-WinCCOutsideProject -OutputPath (Join-Path $project 'GraCS\inventory.json') -ProjectDirectory $project } '*inside the WinCC project folder*' 'Output inside the project is refused'
    Assert-Throws { Assert-WinCCOutsideProject -OutputPath ($project.ToUpperInvariant() + '\x.json') -ProjectDirectory $project } '*inside the WinCC project folder*' 'The project check ignores case'
    Assert-Throws { Assert-WinCCOutsideProject -OutputPath (Join-Path $project '..\Project\sub\x.json') -ProjectDirectory $project } '*inside the WinCC project folder*' 'The project check normalizes paths'
    Assert-Equal (Assert-WinCCOutsideProject -OutputPath (Join-Path $outside 'x.json') -ProjectDirectory $project) (Join-Path $outside 'x.json') 'Output outside the project is accepted'
    Assert-Equal (Assert-WinCCOutsideProject -OutputPath ($project + '2\x.json') -ProjectDirectory $project) ($project + '2\x.json') 'A sibling folder with the same prefix is outside'

    # The script end to end on a folder, then incrementally against its own saved output.
    [void](New-File 'GraCS\Root.pdl' 'root again')
    $saved = Join-Path $outside 'inventory.json'
    $run = powershell.exe -NoProfile -Command "& '$scriptPath' -ProjectFile '$mcp' -OwnName SERVER2023 -OutputPath '$saved'" | Out-String
    if ($LASTEXITCODE -ne 0) { throw 'The inventory script failed on a folder.' }
    $result = $run | ConvertFrom-Json
    Assert-Equal $result.Status 'Inventoried' 'The script reports Inventoried'
    Assert-Equal $result.ReadOnly $true 'The result says it is read-only'
    Assert-Equal $result.StartPicture.BasePicture 'Electronics\Framework\Start.Pdl' 'The start picture value comes through'
    Assert-Equal $result.StartPicture.Exists $true 'The start picture exists'
    Assert-Equal $result.OwnNameFolder 'SERVER2023' 'The computer folder is reported'
    Assert-Equal $result.Totals.Pictures 6 'The script lists every picture (5 original, Root recreated, Brand New added, none deleted)'
    Assert-Equal $result.Changes $null 'Without -ComparePath there is no change list'
    Assert-Equal (Test-Path -LiteralPath $saved) $true 'The inventory is saved'
    Assert-Equal @(Get-ChildItem $project -Recurse -Filter 'inventory*.json').Count 0 'Nothing is written into the project'
    $roundTrip = Get-Content -LiteralPath $saved -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Equal $roundTrip.Totals.Pictures 6 'The saved file is the same inventory'

    Set-Content -LiteralPath $leaf -Value 'changed again, much longer than before' -NoNewline
    [void](New-File 'GraCS\Electronics\Extra.pdl' 'extra')
    $again = powershell.exe -NoProfile -Command "& '$scriptPath' -ProjectFile '$mcp' -OwnName SERVER2023 -ComparePath '$saved'" | Out-String | ConvertFrom-Json
    Assert-Equal ($again.Changes.Added -join '|') 'Electronics\Extra.pdl' 'The script reports the added picture since the saved inventory'
    Assert-Equal ($again.Changes.Changed -join '|') 'Electronics\Content\Deep\Nested\Leaf.Pdl' 'The script reports the changed picture'
    Assert-Equal $again.Changes.Removed.Count 0 'Nothing was removed'

    $previousPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        powershell.exe -NoProfile -File $scriptPath -ProjectFile $mcp -OwnName SERVER2023 -OutputPath (Join-Path $project 'GraCS\inside.json') *> $null
        $insideExit = $LASTEXITCODE
        powershell.exe -NoProfile -File $scriptPath -ProjectFile $mcp -OwnName SERVER2023 -OutputPath (Join-Path $outside 'no-such-folder\x.json') *> $null
        $missingFolderExit = $LASTEXITCODE
        Set-Content -LiteralPath (Join-Path $outside 'not-an-inventory.json') -Value '{"a":1}'
        powershell.exe -NoProfile -File $scriptPath -ProjectFile $mcp -OwnName SERVER2023 -ComparePath (Join-Path $outside 'not-an-inventory.json') *> $null
        $badCompareExit = $LASTEXITCODE
        powershell.exe -NoProfile -File $scriptPath -ProjectFile (Join-Path $project 'Missing.mcp') *> $null
        $missingProjectExit = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousPreference
    }
    if ($insideExit -eq 0) { throw 'Writing the inventory inside the project must fail.' }
    if ($missingFolderExit -eq 0) { throw 'A missing output folder must fail (it is not created).' }
    if ($badCompareExit -eq 0) { throw 'Comparing with a file that is not an inventory must fail.' }
    if ($missingProjectExit -eq 0) { throw 'A missing project file must fail.' }
    Assert-Equal @(Get-ChildItem $project -Recurse -Filter 'inside.json').Count 0 'The refused output was not written'

    # No project GraCS folder: a clear failure.
    $bare = Join-Path $work 'Bare'
    [void](New-Item -ItemType Directory -Path $bare)
    Set-Content -LiteralPath (Join-Path $bare 'Bare.mcp') -Value 'x'
    $ErrorActionPreference = 'Continue'
    try {
        powershell.exe -NoProfile -File $scriptPath -ProjectFile (Join-Path $bare 'Bare.mcp') *> $null
        $bareExit = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousPreference
    }
    if ($bareExit -eq 0) { throw 'A project without a GraCS folder must fail.' }

    # Static safety: nothing is opened, changed or deleted in the project.
    foreach ($forbidden in @('Remove-Item', 'Set-Content', 'Out-File', 'New-Item', 'Move-Item', 'Copy-Item', 'Rename-Item', 'GetActiveObject', 'GetObject', 'Grafexe', 'Add-Type')) {
        if ($source -match [regex]::Escape($forbidden)) { throw "The inventory script must not use '$forbidden'." }
    }
    if (([regex]::Matches($source, 'WriteAllText')).Count -ne 1) { throw 'The inventory output is written in exactly one place.' }
}
finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Output 'PASS: picture inventory (recursive .pdl listing, backups, folders, start picture flag, fingerprints, incremental comparison, output outside the project, failures) and static read-only checks. No WinCC calls were made.'
