[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\Get-WinCCPictureNavigation.ps1'

# Parse syntax to ensure clean PowerShell code
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput((Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8), [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)
    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

$tempDir = Join-Path ([IO.Path]::GetTempPath()) ('WinCCNavTests-' + [guid]::NewGuid().ToString('N'))
$gracs = Join-Path $tempDir 'GraCS'
[void](New-Item -ItemType Directory -Path $gracs -Force)

try {
    # 1. Setup mock pictures
    # Start picture: Start.pdl
    $startPdl = Join-Path $gracs 'Start.pdl'
    # Embedded OpenPicture to Overview.pdl and unknown Missing.pdl
    Set-Content -LiteralPath $startPdl -Value 'void OnClick() { OpenPicture("Overview.pdl"); OpenPicture("Missing.pdl"); }' -Encoding ASCII

    # Overview.pdl has a WinCC V8 companion JSON (UTF-16 LE WITHOUT BOM) with props.PictureName and functionlists SetProperty
    $overviewPdl = Join-Path $gracs 'Overview.pdl'
    Set-Content -LiteralPath $overviewPdl -Value 'dummy pdl content' -Encoding ASCII
    $overviewJson = Join-Path $gracs 'Overview.json'
    $jsonObj = @{
        v = '1'
        items = @(
            @{
                props = @{
                    ObjectName = 'PW_Main'
                    Type = 'CBuBWndObj'
                    PictureName = 'Sub\Detail.pdl'
                }
            }
        )
        functionlists = @(
            @{
                elementID = 1
                list = @(
                    @{ SetProperty = @('PW_Main', 'PictureName', 'Sub\Alarm.pdl') }
                )
            }
        )
    }
    $utf16NoBom = New-Object System.Text.UnicodeEncoding($false, $false)
    [IO.File]::WriteAllText($overviewJson, ($jsonObj | ConvertTo-Json -Depth 6), $utf16NoBom)

    # Sub\Detail.pdl in subfolder, with C and VBS subfolder script navigation
    $subFolder = Join-Path $gracs 'Sub'
    [void](New-Item -ItemType Directory -Path $subFolder -Force)
    $detailPdl = Join-Path $subFolder 'Detail.pdl'
    Set-Content -LiteralPath $detailPdl -Value 'void OnBtn() { OpenPicture("Sub\\Trend.pdl"); } HMIRuntime.BaseScreenName = "Sub\Alarm"' -Encoding ASCII

    # Sub\Trend.pdl and Sub\Alarm.pdl reachable via subfolder script targets
    $trendPdl = Join-Path $subFolder 'Trend.pdl'
    Set-Content -LiteralPath $trendPdl -Value 'trend view' -Encoding ASCII
    $alarmPdl = Join-Path $subFolder 'Alarm.pdl'
    Set-Content -LiteralPath $alarmPdl -Value 'alarm view' -Encoding ASCII

    # Orphan.pdl: unreferenced picture with a malformed companion JSON to verify Warnings reporting
    $orphanPdl = Join-Path $gracs 'Orphan.pdl'
    Set-Content -LiteralPath $orphanPdl -Value 'orphan picture' -Encoding ASCII
    $orphanJson = Join-Path $gracs 'Orphan.json'
    Set-Content -LiteralPath $orphanJson -Value '{ broken json' -Encoding UTF8

    # 2. Execute Get-WinCCPictureNavigation
    $output = powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $scriptPath -PictureFolder $gracs -StartPicture 'Start.pdl'
    $report = $output | ConvertFrom-Json

    # 3. Verify assertions
    Assert-Equal $report.Status 'Success' 'Navigation analysis must succeed'
    Assert-Equal $report.TotalPictures 6 'Must find all 6 pictures'
    Assert-Equal $report.StartPicture 'Start.pdl' 'Must identify Start.pdl as start picture'
    Assert-Equal $report.ReachablePictures 5 'Start, Overview, Sub\Detail, Sub\Trend, and Sub\Alarm must be reachable'

    # Verify UTF-16 LE companion JSON PictureWindow and DirectConnection edges
    $pwEdge = @($report.Edges | Where-Object { $_.From -eq 'Overview.pdl' -and $_.To -eq 'Sub\Detail.pdl' -and $_.Kind -eq 'PictureWindow' -and $_.ObjectName -eq 'PW_Main' -and $_.Evidence -eq 'read' })
    Assert-Equal $pwEdge.Count 1 'Must parse UTF-16 LE without BOM companion JSON props.PictureName with ObjectName'
    $dcEdge = @($report.Edges | Where-Object { $_.From -eq 'Overview.pdl' -and $_.To -eq 'Sub\Alarm.pdl' -and $_.Kind -eq 'DirectConnection' -and $_.ObjectName -eq 'PW_Main' -and $_.Evidence -eq 'read' })
    Assert-Equal $dcEdge.Count 1 'Must parse UTF-16 LE without BOM companion JSON functionlists SetProperty PictureName'

    # Verify subfolder script edges were resolved
    $trendEdge = @($report.Edges | Where-Object { $_.From -eq 'Sub\Detail.pdl' -and $_.To -eq 'Sub\Trend.pdl' -and $_.Kind -eq 'OpenPicture' })
    Assert-Equal $trendEdge.Count 1 'Must extract and resolve subfolder C OpenPicture target with escaped backslash'
    $alarmEdge = @($report.Edges | Where-Object { $_.From -eq 'Sub\Detail.pdl' -and $_.To -eq 'Sub\Alarm.pdl' -and $_.Kind -eq 'ScreenName' })
    Assert-Equal $alarmEdge.Count 1 'Must extract and resolve subfolder VBS BaseScreenName target with backslash'

    # Check malformed companion JSON produced a warning
    $warnings = @($report.Warnings)
    Assert-Equal $warnings.Count 1 'Malformed companion JSON must be recorded in Warnings'
    if ($warnings[0] -notmatch 'Orphan\.pdl') {
        throw "Warning must identify Orphan.pdl (got '$($warnings[0])')."
    }

    # Check orphans
    $orphans = @($report.OrphanPictures)
    Assert-Equal $orphans.Count 1 'Must identify exactly 1 orphan picture'
    Assert-Equal $orphans[0].RelativePath 'Orphan.pdl' 'Orphan must be Orphan.pdl'

    # Check unresolved references
    $unresolved = @($report.UnresolvedReferences)
    Assert-Equal $unresolved.Count 1 'Must identify exactly 1 unresolved reference'
    Assert-Equal $unresolved[0].To 'Missing.pdl' 'Unresolved reference must be Missing.pdl'

    # Check Mermaid diagram presence
    Assert-Equal ([string]::IsNullOrWhiteSpace($report.MermaidDiagram)) $false 'Mermaid diagram must be generated'
    if ($report.MermaidDiagram -notmatch 'flowchart TD') {
        throw 'Mermaid diagram must start with flowchart TD'
    }
    if ($report.MermaidDiagram -notmatch 'Start_pdl') {
        throw 'Mermaid diagram must include Start_pdl node'
    }

    # 4. PCS 7 OS framework (@-prefixed pictures + @PTN_*.Pdl Picture Tree containers) regression test
    $pcs7Gracs = Join-Path $tempDir 'PCS7GraCS'
    [void](New-Item -ItemType Directory -Path $pcs7Gracs -Force)
    Set-Content -LiteralPath (Join-Path $pcs7Gracs '@screen.pdl') -Value 'PW1=@1001.PDL;PW2=@Overview1.PDL;IGNORE=\Build\@1001.PDL' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs '@1001.PDL') -Value 'PW=@Buttons11.PDL' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs '@Overview1.PDL') -Value 'PW=@AreaButtons.PDL' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs '@AreaButtons.PDL') -Value 'area buttons' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs '@Buttons11.PDL') -Value 'buttons' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs '@PTN_NewPdl0.Pdl') -Value 'PTN_NODE_LDOWN @NewPdl0 @NewPdl2' -Encoding Unicode
    Set-Content -LiteralPath (Join-Path $pcs7Gracs 'NewPdl0.Pdl') -Value 'user area 0' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs 'NewPdl2.Pdl') -Value 'user child 2' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $pcs7Gracs 'NewPdl20.Pdl') -Value 'unrelated picture NewPdl20 must not match NewPdl2' -Encoding ASCII

    $pcs7Out = powershell.exe -NoProfile -STA -File $scriptPath -PictureFolder $pcs7Gracs -StartPicture '@SCREEN.PDL'
    $pcs7Report = $pcs7Out | ConvertFrom-Json
    Assert-Equal $pcs7Report.TotalPictures 9 'PCS 7 test must find all 9 pictures'
    Assert-Equal $pcs7Report.ReachablePictures 8 'PCS 7 @screen.pdl must reach OS framework + @PTN_NewPdl0 + NewPdl0 + NewPdl2 (excluding NewPdl20)'
    Assert-Equal @($pcs7Report.OrphanPictures).Count 1 'Only NewPdl20.Pdl should remain unreachable'
    Assert-Equal $pcs7Report.OrphanPictures[0].RelativePath 'NewPdl20.Pdl' 'NewPdl2 token must not false-match NewPdl20.Pdl'
    $ptnChildEdge = @($pcs7Report.Edges | Where-Object { $_.From -eq '@PTN_NewPdl0.Pdl' -and $_.To -eq 'NewPdl2.Pdl' -and $_.Kind -eq 'PictureTreeChild' -and $_.Evidence -eq 'inferred' })
    Assert-Equal $ptnChildEdge.Count 1 'Must infer PictureTreeChild edge from @PTN_NewPdl0.Pdl to NewPdl2.Pdl'

    Write-Host 'PASS: Get-WinCCPictureNavigation offline tests passed (start picture, companion json window, script navigation, PCS 7 @-prefixed & @PTN_* pictures, orphan detection, unresolved references, and Mermaid generation).'
}
finally {
    if (Test-Path -LiteralPath $tempDir) {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
