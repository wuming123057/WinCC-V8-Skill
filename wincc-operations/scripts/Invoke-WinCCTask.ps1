<#
.SYNOPSIS
Unified task runner and offline test orchestrator across WinCC skills.

.DESCRIPTION
Provides a single reviewable entry point for:
1. TestAll: Runs offline unit/mock test suites across all WinCC skills (or core skills only with -CoreOnly) and outputs a consolidated test report.
2. ValidateManifest: Validates a schema 1, 2, or 3 manifest without WinCC or COM.
3. AnalyzePictures: Runs Tier 2 (navigation & orphans) analysis on a project or GraCS folder.
4. ResolvePaths: Resolves local paths, GraCS directory, and start picture for a project.
5. ExportReport: Generates a Markdown audit report combining inventory and navigation analysis.

Runs safely offline without touching live WinCC instances.

.EXAMPLE
powershell.exe -NoProfile -File .\wincc-operations\scripts\Invoke-WinCCTask.ps1 -Action TestAll -CoreOnly
powershell.exe -NoProfile -File .\wincc-operations\scripts\Invoke-WinCCTask.ps1 -Action ValidateManifest -Path .\picture-plan.json
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateSet('TestAll', 'ValidateManifest', 'AnalyzePictures', 'PictureTree', 'ResolvePaths', 'ExportReport')]
    [string]$Action,

    [Parameter(Position = 1)]
    [string]$Path,

    [string]$OutputPath,
    [string]$ProjectFile,
    [string]$OwnName,
    [string]$StartPicture,
    [switch]$AsMermaid,
    [switch]$AsTree,
    [switch]$GroupByRole,
    [switch]$CoreOnly
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$rootDir = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path

function Invoke-NativeCapture {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Executable,
        [Parameter(Mandatory = $true)]
        [string[]]$Arguments
    )

    $prevPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $output = & $Executable @Arguments 2>&1
        $exitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $prevPreference
    }

    $lines = @($output | ForEach-Object { $_.ToString() })
    return [pscustomobject]@{
        ExitCode = $exitCode
        Output   = ($lines -join "`n")
    }
}

switch ($Action) {
    'TestAll' {
        $scopeLabel = if ($CoreOnly) { 'Core WinCC Skills' } else { 'All WinCC Skills' }
        Write-Host "=== Running Offline Test Suites ($scopeLabel) ===" -ForegroundColor Cyan
        $results = [System.Collections.Generic.List[pscustomobject]]::new()

        $suites = [System.Collections.Generic.List[hashtable]]::new()
        $suites.Add(@{
            Skill = 'wincc-script-reference'
            Suite = 'pytest (manual lookup & table builders)'
            Kind  = 'Native'
            Exe   = 'uv'
            Args  = @('run', '--with', 'pytest', '--with', 'pypdf>=5,<8', 'pytest', (Join-Path $rootDir 'wincc-script-reference\tests'))
        })
        $suites.Add(@{
            Skill = 'wincc-engineering'
            Suite = 'New-WinCCGrafexeObject (Schema 1/2/3 + Save + Backup)'
            Kind  = 'PowerShell'
            Files = @((Join-Path $rootDir 'wincc-engineering\tests\New-WinCCGrafexeObject.Tests.ps1'))
        })
        $suites.Add(@{
            Skill = 'wincc-engineering'
            Suite = 'New-WinCCGrafexeObject.PictureSwitch'
            Kind  = 'PowerShell'
            Files = @((Join-Path $rootDir 'wincc-engineering\tests\New-WinCCGrafexeObject.PictureSwitch.Tests.ps1'))
        })
        $suites.Add(@{
            Skill = 'wincc-engineering'
            Suite = 'New-WinCCTagBatch (HMIGO) & Read-WinCCLiveObject'
            Kind  = 'PowerShell'
            Files = @(
                (Join-Path $rootDir 'wincc-engineering\tests\New-WinCCTagBatch.Tests.ps1'),
                (Join-Path $rootDir 'wincc-engineering\tests\Read-WinCCLiveObject.Tests.ps1')
            )
        })
        $suites.Add(@{
            Skill = 'wincc-analysis'
            Suite = 'Inventory, Navigation, PictureTree & Audit Report'
            Kind  = 'PowerShell'
            Files = @(
                (Join-Path $rootDir 'wincc-analysis\tests\Get-WinCCPictureInventory.Tests.ps1'),
                (Join-Path $rootDir 'wincc-analysis\tests\Get-WinCCPictureNavigation.Tests.ps1'),
                (Join-Path $rootDir 'wincc-analysis\tests\Get-WinCCPictureTree.Tests.ps1'),
                (Join-Path $rootDir 'wincc-analysis\tests\Export-WinCCProjectReport.Tests.ps1')
            )
        })
        $suites.Add(@{
            Skill = 'wincc-operations'
            Suite = 'ProjectPaths, ProjectCommand & ApplicationTracking'
            Kind  = 'PowerShell'
            Files = @(
                (Join-Path $rootDir 'wincc-operations\tests\Get-WinCCProjectPaths.Tests.ps1'),
                (Join-Path $rootDir 'wincc-operations\tests\Invoke-WinCCProjectCommand.Tests.ps1'),
                (Join-Path $rootDir 'wincc-operations\tests\Manage-WinCCApplication.Tests.ps1')
            )
        })

        if (-not $CoreOnly) {
            $suites.Add(@{
                Skill = 'wincc-cad-parser'
                Suite = 'ezdxf layout & HTML template'
                Kind  = 'Native'
                Exe   = 'uv'
                Args  = @('run', '--with', 'ezdxf', '--with', 'pytest', 'pytest', (Join-Path $rootDir 'wincc-cad-parser\tests'))
            })
            $suites.Add(@{
                Skill = 'wincc-schema-builder'
                Suite = 'Coordinate transformation (pytest)'
                Kind  = 'Native'
                Exe   = 'uv'
                Args  = @('run', '--with', 'pytest', 'pytest', (Join-Path $rootDir 'wincc-schema-builder\tests\test_schema_builder.py'))
            })
            $suites.Add(@{
                Skill = 'wincc-schema-builder'
                Suite = 'Invoke-WinCCAutoDraw (offline cascade)'
                Kind  = 'PowerShell'
                Files = @((Join-Path $rootDir 'wincc-schema-builder\tests\Invoke-WinCCAutoDraw.Tests.ps1'))
            })
        }

        $total = $suites.Count
        $index = 0
        foreach ($suite in $suites) {
            $index++
            Write-Host ("-> [{0}/{1}] Testing {2} ({3})..." -f $index, $total, $suite.Skill, $suite.Suite) -NoNewline
            try {
                $failedMessages = [System.Collections.Generic.List[string]]::new()
                if ($suite.Kind -eq 'Native') {
                    $run = Invoke-NativeCapture -Executable $suite.Exe -Arguments $suite.Args
                    if ($run.ExitCode -ne 0) {
                        $failedMessages.Add("ExitCode=$($run.ExitCode): $($run.Output)")
                    }
                }
                else {
                    foreach ($testFile in $suite.Files) {
                        $run = Invoke-NativeCapture -Executable 'powershell.exe' -Arguments @('-NoProfile', '-STA', '-File', $testFile)
                        if ($run.ExitCode -ne 0) {
                            $failedMessages.Add("$([IO.Path]::GetFileName($testFile)) failed (ExitCode=$($run.ExitCode)): $($run.Output)")
                        }
                    }
                }

                if ($failedMessages.Count -eq 0) {
                    Write-Host " PASS" -ForegroundColor Green
                    $results.Add([pscustomobject]@{ Skill = $suite.Skill; Suite = $suite.Suite; Status = 'PASS'; Error = $null })
                }
                else {
                    Write-Host " FAIL" -ForegroundColor Red
                    $results.Add([pscustomobject]@{ Skill = $suite.Skill; Suite = $suite.Suite; Status = 'FAIL'; Error = ($failedMessages -join "`n---`n") })
                }
            }
            catch {
                Write-Host " FAIL" -ForegroundColor Red
                $results.Add([pscustomobject]@{ Skill = $suite.Skill; Suite = $suite.Suite; Status = 'FAIL'; Error = $_.Exception.Message })
            }
        }

        Write-Host "`n=== Consolidated Offline Test Summary ===" -ForegroundColor Cyan
        $results | Format-Table -AutoSize
        $failedCount = @($results | Where-Object { $_.Status -ne 'PASS' }).Count
        if ($failedCount -gt 0) {
            Write-Host "Completed with $failedCount test failure(s)." -ForegroundColor Red
            exit 1
        }
        else {
            Write-Host "All offline suites PASSED successfully (100% offline, no WinCC calls)." -ForegroundColor Green
        }
    }

    'ValidateManifest' {
        if ([string]::IsNullOrWhiteSpace($Path)) {
            throw "Please supply manifest file path via -Path."
        }
        $executor = Join-Path $rootDir 'wincc-engineering\scripts\New-WinCCGrafexeObject.ps1'
        powershell.exe -NoProfile -STA -File $executor -ManifestPath $Path -ValidateOnly
    }

    'AnalyzePictures' {
        $navScript = Join-Path $rootDir 'wincc-analysis\scripts\Get-WinCCPictureNavigation.ps1'
        $params = @{}
        if (-not [string]::IsNullOrWhiteSpace($ProjectFile)) {
            $params['ProjectFile'] = $ProjectFile
            if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $params['OwnName'] = $OwnName }
        }
        elseif (-not [string]::IsNullOrWhiteSpace($Path)) {
            $params['PictureFolder'] = $Path
        }
        else {
            throw "Please supply either -Path (GraCS folder) or -ProjectFile."
        }
        if (-not [string]::IsNullOrWhiteSpace($StartPicture)) { $params['StartPicture'] = $StartPicture }
        if ($AsMermaid) { $params['AsMermaid'] = $true }

        & $navScript @params
    }

    'PictureTree' {
        $treeScript = Join-Path $rootDir 'wincc-analysis\scripts\Get-WinCCPictureTree.ps1'
        $params = @{}
        if (-not [string]::IsNullOrWhiteSpace($ProjectFile)) {
            $params['ProjectFile'] = $ProjectFile
            if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $params['OwnName'] = $OwnName }
        }
        elseif (-not [string]::IsNullOrWhiteSpace($Path)) {
            $params['PictureFolder'] = $Path
        }
        else {
            throw "Please supply either -Path (GraCS folder) or -ProjectFile."
        }
        if (-not [string]::IsNullOrWhiteSpace($StartPicture)) { $params['StartPicture'] = $StartPicture }
        if (-not [string]::IsNullOrWhiteSpace($OutputPath)) { $params['OutputPath'] = $OutputPath }
        if ($AsMermaid) { $params['AsMermaid'] = $true }
        elseif ($AsTree) { $params['AsTree'] = $true }
        if ($GroupByRole) { $params['GroupByRole'] = $true }

        & $treeScript @params
    }

    'ResolvePaths' {
        if ([string]::IsNullOrWhiteSpace($ProjectFile)) {
            throw "Please supply project file path via -ProjectFile."
        }
        $pathsScript = Join-Path $rootDir 'wincc-operations\scripts\Get-WinCCProjectPaths.ps1'
        $params = @{ ProjectFile = $ProjectFile }
        if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $params['OwnName'] = $OwnName }
        & $pathsScript @params
    }

    'ExportReport' {
        if ([string]::IsNullOrWhiteSpace($OutputPath)) {
            throw "Please supply destination markdown path via -OutputPath."
        }
        $reportScript = Join-Path $rootDir 'wincc-analysis\scripts\Export-WinCCProjectReport.ps1'
        $params = @{ OutputPath = $OutputPath }
        if (-not [string]::IsNullOrWhiteSpace($ProjectFile)) {
            $params['ProjectFile'] = $ProjectFile
            if (-not [string]::IsNullOrWhiteSpace($OwnName)) { $params['OwnName'] = $OwnName }
        }
        elseif (-not [string]::IsNullOrWhiteSpace($Path)) {
            $params['GraCSFolder'] = $Path
        }
        else {
            throw "Please supply either -Path (GraCS folder) or -ProjectFile."
        }
        if (-not [string]::IsNullOrWhiteSpace($StartPicture)) { $params['StartPicture'] = $StartPicture }
        if ($GroupByRole) { $params['GroupByRole'] = $true }

        & $reportScript @params
    }
}
