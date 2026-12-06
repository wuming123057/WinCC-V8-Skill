[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\Export-WinCCProjectReport.ps1'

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

$tempDir = Join-Path ([IO.Path]::GetTempPath()) ('WinCCReportTests-' + [guid]::NewGuid().ToString('N'))
$projDir = Join-Path $tempDir 'MyProject'
$gracs = Join-Path $projDir 'GraCS'
$outDir = Join-Path $tempDir 'Reports'
[void](New-Item -ItemType Directory -Path $gracs, $outDir -Force)

try {
    # 1. Setup mock picture files (including a .sav backup for Main.pdl)
    $startPdl = Join-Path $gracs 'Main.pdl'
    Set-Content -LiteralPath $startPdl -Value 'void OnClick() { OpenPicture("Detail.pdl"); OpenPicture("DeadLink.pdl"); }' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $gracs 'Main.sav') -Value 'backup' -Encoding ASCII

    $detailPdl = Join-Path $gracs 'Detail.pdl'
    Set-Content -LiteralPath $detailPdl -Value 'detail content' -Encoding ASCII

    $orphanPdl = Join-Path $gracs 'OrphanView.pdl'
    Set-Content -LiteralPath $orphanPdl -Value 'orphan content' -Encoding ASCII

    $reportFile = Join-Path $outDir 'ProjectAudit.md'

    # 2. Execute report generation
    $output = powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $scriptPath -GraCSFolder $gracs -StartPicture 'Main.pdl' -OutputPath $reportFile
    $reportObj = $output | ConvertFrom-Json

    Assert-Equal $reportObj.Status 'Success' 'Report generation must succeed'
    Assert-Equal $reportObj.BackupCount 1 'Report must count 1 .sav backup file'
    Assert-Equal $reportObj.FolderCount 1 'Report must count 1 folder containing pictures'
    Assert-Equal (Test-Path -LiteralPath $reportFile) $true 'Output markdown file must exist'

    $content = Get-Content -LiteralPath $reportFile -Raw -Encoding UTF8
    if ($content -notmatch 'flowchart TB' -or $content -notmatch 'subgraph SG_') {
        throw 'Report markdown must contain folder-grouped Mermaid flowchart TB architecture diagram'
    }
    if ($content -notmatch '### Offline Picture Tree') {
        throw 'Report markdown must contain Offline Picture Tree section'
    }

    # 2b. Verify -GroupByRole produces role-grouped Mermaid subgraphs
    $roleReportFile = Join-Path $outDir 'ProjectAuditRole.md'
    $null = powershell.exe -NoProfile -STA -File $scriptPath -GraCSFolder $gracs -StartPicture 'Main.pdl' -OutputPath $roleReportFile -GroupByRole
    $roleContent = Get-Content -LiteralPath $roleReportFile -Raw -Encoding UTF8
    if ($roleContent -notmatch 'subgraph SG_1_User_Process_Pictures') {
        throw 'Report with -GroupByRole must contain role-grouped Mermaid subgraph'
    }
    if ($content -notmatch 'Backup Files \(\.sav\)') {
        throw 'Report must include Tier 1 backup file summary'
    }
    if ($content -notmatch 'Size \(KB\)') {
        throw 'Report inventory table must include Tier 1 Size (KB) column'
    }
    if ($content -notmatch 'Main\.pdl') {
        throw 'Report must mention Main.pdl'
    }
    if ($content -notmatch 'OrphanView\.pdl') {
        throw 'Report must identify OrphanView.pdl in orphan section'
    }
    if ($content -notmatch 'DeadLink\.pdl') {
        throw 'Report must flag DeadLink.pdl as unresolved dead link'
    }

    # 3. Test safety rule: OutputPath inside project must be refused
    $insideFile = Join-Path $projDir 'InsideReport.md'
    $insideFailed = $false
    try {
        powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $scriptPath -GraCSFolder $gracs -OutputPath $insideFile 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) { $insideFailed = $true }
    }
    catch {
        $insideFailed = $true
    }
    Assert-Equal $insideFailed $true 'OutputPath inside project directory must be refused'

    Write-Host 'PASS: Export-WinCCProjectReport offline tests passed (markdown formatting, Mermaid graph, audit warnings, and project-boundary safety enforcement).'
}
finally {
    if (Test-Path -LiteralPath $tempDir) {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
