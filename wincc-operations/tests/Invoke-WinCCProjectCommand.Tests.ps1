[CmdletBinding()]
param()

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$scriptPath = (Resolve-Path (Join-Path $PSScriptRoot '..\scripts\Invoke-WinCCProjectCommand.ps1')).Path

# Parse syntax
$tokens = $null
$parseErrors = $null
$null = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)
    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

$tempDir = Join-Path ([IO.Path]::GetTempPath()) ('WinCCProjCmdTests-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tempDir -Force)

try {
    # Mock CCStartStop executable that echoes its arguments to stdout and records them to a log
    $argLog = Join-Path $tempDir 'invoked-args.txt'
    $mockCmd = Join-Path $tempDir 'MockCCStartStop.cmd'
    $cmdBody = "@echo off`r`necho %*>>`"$argLog`"`r`necho MOCK_ARGS:%*`r`nexit /b 0`r`n"
    [IO.File]::WriteAllText($mockCmd, $cmdBody, [Text.Encoding]::ASCII)

    # 1. Read-only Info must succeed in -NonInteractive host without -Confirm:$false
    $infoOut = (powershell.exe -NoProfile -NonInteractive -File $scriptPath -Action Info -CommandPath $mockCmd) -join "`n"
    Assert-Equal $LASTEXITCODE 0 'Read-only Info must succeed in NonInteractive mode without -Confirm:$false'
    if ($infoOut -notmatch 'MOCK_ARGS:/i') {
        throw "Info must pass /i to CCStartStop (got '$infoOut')."
    }

    # 2. Read-only Info with -LogPath must pass /out:<path>
    $outPath = Join-Path $tempDir 'info.txt'
    $infoOut2 = (powershell.exe -NoProfile -NonInteractive -File $scriptPath -Action Info -LogPath $outPath -CommandPath $mockCmd) -join "`n"
    Assert-Equal $LASTEXITCODE 0 'Info with -LogPath must succeed'
    if ($infoOut2 -notmatch [regex]::Escape("/out:$outPath")) {
        throw "Info with -LogPath must pass /out:<path> (got '$infoOut2')."
    }

    # 3. Info -WhatIf must NOT invoke the executable
    if (Test-Path -LiteralPath $argLog) { Remove-Item -LiteralPath $argLog -Force }
    $whatIfOut = (powershell.exe -NoProfile -NonInteractive -File $scriptPath -Action Info -WhatIf -CommandPath $mockCmd) -join "`n"
    Assert-Equal $LASTEXITCODE 0 'Info -WhatIf must succeed'
    Assert-Equal (Test-Path -LiteralPath $argLog) $false 'Info -WhatIf must not execute CCStartStop'
    if ($whatIfOut -notmatch 'What if:') {
        throw "Info -WhatIf must emit WhatIf output (got '$whatIfOut')."
    }

    # 4. State-changing action (DeactivateRedundancyChecked) with -Confirm:$false passes /td
    $tdOut = (& $scriptPath -Action DeactivateRedundancyChecked -CommandPath $mockCmd -Confirm:$false) -join "`n"
    if ($tdOut -notmatch 'MOCK_ARGS:/td') {
        throw "DeactivateRedundancyChecked must pass /td (got '$tdOut')."
    }

    # 5. State-changing action (Open) without -ProjectPath must throw
    $openThrew = $false
    try {
        & $scriptPath -Action Open -CommandPath $mockCmd -Confirm:$false | Out-Null
    }
    catch {
        if ($_.Exception.Message -match 'requires -ProjectPath') { $openThrew = $true }
    }
    Assert-Equal $openThrew $true 'Open without -ProjectPath must fail validation'

    # 6. ConfigureServiceModeUser with -Domain but no -UserName must throw; verbose output must redact password
    $sec = ConvertTo-SecureString 'TopSecret123!' -AsPlainText -Force
    $domThrew = $false
    try {
        & $scriptPath -Action ConfigureServiceModeUser -Domain 'PLANT' -Password $sec -CommandPath $mockCmd -Confirm:$false | Out-Null
    }
    catch {
        if ($_.Exception.Message -match '-Domain can only be used') { $domThrew = $true }
    }
    Assert-Equal $domThrew $true 'ConfigureServiceModeUser with -Domain and no -UserName must throw'

    $verboseStream = (& $scriptPath -Action ConfigureServiceModeUser -UserName 'op1' -Password $sec -CommandPath $mockCmd -WhatIf -Verbose 4>&1) | ForEach-Object { $_.ToString() }
    $verboseText = $verboseStream -join "`n"
    if ($verboseText -match 'TopSecret123!') {
        throw 'Verbose output must never contain plaintext password.'
    }
    if ($verboseText -notmatch '/password:\*{8}') {
        throw "Verbose output must redact password as /password:******** (got '$verboseText')."
    }

    Write-Host 'PASS: Invoke-WinCCProjectCommand offline tests passed (non-interactive read-only Info, WhatIf, /td, parameter validation, password redaction).'
}
finally {
    if (Test-Path -LiteralPath $tempDir) {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
