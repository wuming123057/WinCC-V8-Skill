[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('GetInstallInfo', 'Launch', 'Close')]
    [string]$Action,

    [ValidateSet(
        'Grafexe',
        'CCScriptEditor',
        'GlobalCScriptEditor',
        'MachineManagement',
        'TagManagement',
        'MenuToolbar',
        'ResourceList',
        'AlarmLogging',
        'TagLogging',
        'TextLibrary',
        'UserAdministrator',
        'UserArchive',
        'RestConnector',
        'AuditEditor',
        'PictureTree',
        'HornEditor'
    )]
    [string]$Application,

    [ValidateNotNullOrEmpty()]
    [string]$ConfirmedProject,

    [ValidateRange(1, 2147483647)]
    [int]$ProcessId
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$script:WinCCSetupRegistryPath = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Siemens\WinCC\Setup'
$script:WinCCApplicationStatePath = Join-Path $env:LOCALAPPDATA 'WinCC-Operations\managed-applications.json'

function Get-WinCCInstallInfo {
    [CmdletBinding()]
    param()

    $registryKey = $null
    try {
        $registryKey = Get-Item -LiteralPath $script:WinCCSetupRegistryPath -ErrorAction Stop
        $values = [ordered]@{}
        foreach ($name in $registryKey.GetValueNames()) {
            $values[$name] = $registryKey.GetValue($name)
        }
    }
    catch {
        throw "Could not read WinCC installation information from '$script:WinCCSetupRegistryPath'. $($_.Exception.Message)"
    }
    finally {
        if ($null -ne $registryKey) {
            $registryKey.Close()
        }
    }

    $installationPath = $values['Inst_Path']
    if ($installationPath -isnot [string] -or [string]::IsNullOrWhiteSpace($installationPath)) {
        throw "Registry key '$script:WinCCSetupRegistryPath' has no usable Inst_Path value."
    }

    [pscustomobject]@{
        Status = 'Read'
        RegistryPath = $script:WinCCSetupRegistryPath
        Inst_Path = $installationPath
        Values = $values
    }
}

function Get-WinCCApplicationDefinition {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet(
            'Grafexe', 'CCScriptEditor', 'GlobalCScriptEditor', 'MachineManagement',
            'TagManagement', 'MenuToolbar', 'ResourceList', 'AlarmLogging', 'TagLogging',
            'TextLibrary', 'UserAdministrator', 'UserArchive', 'RestConnector', 'AuditEditor',
            'PictureTree', 'HornEditor'
        )]
        [string]$Application
    )

    $definitions = @{
        Grafexe = [pscustomobject]@{ Executable = 'Grafexe.exe'; Location = 'WinCCBin'; Argument = $null }
        CCScriptEditor = [pscustomobject]@{ Executable = 'CCScriptEditor.exe'; Location = 'WinCCBin'; Argument = $null }
        GlobalCScriptEditor = [pscustomobject]@{ Executable = 'gsccs.exe'; Location = 'WinCCBin'; Argument = $null }
        MachineManagement = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=MachineManagement' }
        TagManagement = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=TagManagement' }
        MenuToolbar = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=MenuToolbar' }
        ResourceList = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=ResourceList' }
        AlarmLogging = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=AlarmLogging' }
        TagLogging = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=TagLogging' }
        TextLibrary = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=TextLibrary' }
        UserAdministrator = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=UserAdministrator' }
        UserArchive = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=UserArchive' }
        RestConnector = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=RestConnector' }
        AuditEditor = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=AuditEditor' }
        PictureTree = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=PictureTree' }
        HornEditor = [pscustomobject]@{ Executable = 'CCConfigStudio.exe'; Location = 'ConfigStudio'; Argument = 'StartPlugIn=HornEditor' }
    }
    return $definitions[$Application]
}

function Resolve-WinCCApplicationExecutable {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Application,

        [Parameter(Mandatory = $true)]
        [string]$InstallationPath,

        [Parameter(Mandatory = $true)]
        [string]$CommonFilesRoot
    )

    $definition = Get-WinCCApplicationDefinition -Application $Application
    if ($definition.Location -eq 'WinCCBin') {
        $candidate = Join-Path (Join-Path $InstallationPath 'bin') $definition.Executable
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return (Resolve-Path -LiteralPath $candidate -ErrorAction Stop).Path
        }
        throw "WinCC application '$Application' was not found at '$candidate', derived from registry Inst_Path '$InstallationPath'."
    }

    $studioRoot = Join-Path $CommonFilesRoot 'Siemens\Bin'
    $candidates = @(
        (Join-Path $studioRoot 'CCConfigStudio_x64.exe'),
        (Join-Path $studioRoot 'CCConfigStudio.exe')
    )
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return (Resolve-Path -LiteralPath $candidate -ErrorAction Stop).Path
        }
    }
    throw "Neither CCConfigStudio_x64.exe nor CCConfigStudio.exe was found under '$studioRoot'."
}

function Test-WinCCProjectInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$InfoText,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ExpectedProject
    )

    $expectedValues = New-Object 'System.Collections.Generic.List[string]'
    $expectedValues.Add($ExpectedProject.Trim().Trim('"').Trim("'"))
    try {
        $leaf = [IO.Path]::GetFileName($ExpectedProject.Trim().Trim('"').Trim("'"))
        if (-not [string]::IsNullOrWhiteSpace($leaf)) {
            $expectedValues.Add($leaf)
            $expectedValues.Add([IO.Path]::GetFileNameWithoutExtension($leaf))
        }
    }
    catch {
        throw "Could not interpret confirmed project '$ExpectedProject'. $($_.Exception.Message)"
    }

    foreach ($line in ($InfoText -split '\r?\n')) {
        $value = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($value)) {
            continue
        }

        if ($value -match '^(?i)(?:Opened\s+Project|Project(?:\s+(?:Name|File|Path))?|Project(?:Name|File|Path)|Projekt(?:\s+(?:Name|Datei|Pfad))?|Projekt(?:Name|Datei|Pfad))\s*[:=]\s*(.*?)\s*$') {
            $value = $Matches[1].Trim().Trim('"').Trim("'")
            $normalized = $value.Replace('/', '\')
            foreach ($expected in $expectedValues) {
                if ($value -ieq $expected -or $normalized -ieq $expected.Replace('/', '\')) {
                    return [pscustomobject]@{ Matched = $true; MatchedValue = $value; Evidence = 'ProjectLabel' }
                }
                try {
                    $actualLeaf = [IO.Path]::GetFileName($normalized)
                    $expectedLeaf = [IO.Path]::GetFileName($expected)
                    if ($actualLeaf -ieq $expectedLeaf -or
                        [IO.Path]::GetFileNameWithoutExtension($actualLeaf) -ieq [IO.Path]::GetFileNameWithoutExtension($expectedLeaf)) {
                        return [pscustomobject]@{ Matched = $true; MatchedValue = $value; Evidence = 'ProjectLabelPathLeaf' }
                    }
                }
                catch {
                    throw "Could not interpret project information value '$value'. $($_.Exception.Message)"
                }
            }
            continue
        }

        foreach ($expected in $expectedValues) {
            if ($value.Trim('"').Trim("'") -ieq $expected) {
                return [pscustomobject]@{ Matched = $true; MatchedValue = $value.Trim('"').Trim("'"); Evidence = 'ExactProjectLine' }
            }
        }
    }

    [pscustomobject]@{ Matched = $false; MatchedValue = $null; Evidence = $null }
}

function Assert-WinCCProjectOpen {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ProjectName
    )

    . (Join-Path -Path $PSScriptRoot -ChildPath 'Resolve-WinCCStartStopPath.ps1')
    $ccStartStopPath = Resolve-WinCCStartStopPath
    $reportPath = Join-Path ([IO.Path]::GetTempPath()) ('WinCC-project-info-' + [guid]::NewGuid().ToString('N') + '.txt')
    try {
        & $ccStartStopPath "/out:$reportPath" 2>&1 | Out-Null
        $exitCode = $LASTEXITCODE
        if ($exitCode -ne 0) {
            throw "CCStartStop project inspection exited with code $exitCode."
        }
        if (-not (Test-Path -LiteralPath $reportPath -PathType Leaf)) {
            throw 'CCStartStop did not create its project-information report.'
        }

        $infoText = Get-Content -LiteralPath $reportPath -Raw -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace($infoText)) {
            throw 'CCStartStop returned an empty project-information report.'
        }
        $match = Test-WinCCProjectInfo -InfoText $infoText -ExpectedProject $ProjectName
        if (-not $match.Matched) {
            throw "Could not reliably match the open WinCC project to '$ProjectName' from CCStartStop project information. No application was launched."
        }
        return $match
    }
    finally {
        if (Test-Path -LiteralPath $reportPath -PathType Leaf) {
            Remove-Item -LiteralPath $reportPath -Force -ErrorAction Stop
        }
    }
}

function Get-WinCCApplicationState {
    if (-not (Test-Path -LiteralPath $script:WinCCApplicationStatePath -PathType Leaf)) {
        return @()
    }
    $state = Get-Content -LiteralPath $script:WinCCApplicationStatePath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $state -or $state.SchemaVersion -ne 1 -or $state.Applications -isnot [array]) {
        throw "Application tracking file '$script:WinCCApplicationStatePath' has an unsupported or invalid schema."
    }
    return @($state.Applications)
}

function Save-WinCCApplicationState {
    param([object[]]$Applications)

    $directory = Split-Path -Parent $script:WinCCApplicationStatePath
    if (-not (Test-Path -LiteralPath $directory -PathType Container)) {
        New-Item -ItemType Directory -Path $directory -Force -ErrorAction Stop | Out-Null
    }
    $temporaryPath = Join-Path $directory ([IO.Path]::GetRandomFileName())
    try {
        [pscustomobject]@{ SchemaVersion = 1; Applications = @($Applications) } |
            ConvertTo-Json -Depth 8 |
            Set-Content -LiteralPath $temporaryPath -Encoding UTF8 -ErrorAction Stop
        Move-Item -LiteralPath $temporaryPath -Destination $script:WinCCApplicationStatePath -Force -ErrorAction Stop
    }
    finally {
        if (Test-Path -LiteralPath $temporaryPath -PathType Leaf) {
            Remove-Item -LiteralPath $temporaryPath -Force -ErrorAction Stop
        }
    }
}

function Test-WinCCTrackedProcessIdentity {
    param(
        [Parameter(Mandatory = $true)]
        [object]$TrackedApplication,

        [Parameter(Mandatory = $true)]
        [object]$Process
    )

    if ($Process.Id -ne $TrackedApplication.ProcessId) {
        return [pscustomobject]@{ Matches = $false; Reason = 'PID mismatch' }
    }
    if ($Process.ProcessName -notin @('CCConfigStudio', 'CCConfigStudio_x64')) {
        return [pscustomobject]@{ Matches = $false; Reason = "Unexpected process name '$($Process.ProcessName)'" }
    }

    try {
        $livePath = $Process.Path
        $liveStartTicks = $Process.StartTime.ToUniversalTime().Ticks
    }
    catch {
        return [pscustomobject]@{ Matches = $false; Reason = "Could not inspect process identity: $($_.Exception.Message)" }
    }
    if ([string]::IsNullOrWhiteSpace($livePath) -or $livePath -ine $TrackedApplication.ExecutablePath) {
        return [pscustomobject]@{ Matches = $false; Reason = "Executable path '$livePath' does not match the tracked path" }
    }
    if ($liveStartTicks -ne [long]$TrackedApplication.StartTimeUtcTicks) {
        return [pscustomobject]@{ Matches = $false; Reason = 'Process start time differs; the PID may have been reused' }
    }
    return [pscustomobject]@{ Matches = $true; Reason = $null }
}

# Start-Process rejects an empty -ArgumentList, so pass it only when there are arguments (Grafexe, CCScriptEditor and
# gsccs.exe are started without any).
function Start-WinCCApplicationProcess {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [AllowEmptyCollection()]
        [string[]]$Arguments = @()
    )

    $parameters = @{ FilePath = $Path; PassThru = $true; ErrorAction = 'Stop' }
    if (@($Arguments).Count -gt 0) {
        $parameters.ArgumentList = $Arguments
    }
    return Start-Process @parameters
}

if ($Action -eq 'GetInstallInfo') {
    if ($PSBoundParameters.ContainsKey('Application') -or $PSBoundParameters.ContainsKey('ConfirmedProject') -or $PSBoundParameters.ContainsKey('ProcessId')) {
        throw '-GetInstallInfo does not accept application, project or process parameters.'
    }
    Get-WinCCInstallInfo
    return
}

if ([string]::IsNullOrWhiteSpace($Application)) {
    throw "-$Action requires -Application."
}

if ($Action -eq 'Close') {
    if ([string]::IsNullOrWhiteSpace($ConfirmedProject)) {
        throw '-Close requires -ConfirmedProject to select the tracked application instance.'
    }
    $definition = Get-WinCCApplicationDefinition -Application $Application
    if ($definition.Location -ne 'ConfigStudio') {
        throw "-Close is supported only for the allow-listed CCConfigStudio plugins, not '$Application'."
    }
    $tracked = @(Get-WinCCApplicationState | Where-Object {
        $_.Application -ceq $Application -and $_.ConfirmedProject -ieq $ConfirmedProject -and
        ($ProcessId -eq 0 -or $_.ProcessId -eq $ProcessId)
    })
    if ($tracked.Count -eq 0) {
        throw "No tracked '$Application' process for project '$ConfirmedProject' was found. Only instances started and recorded by this script can be closed."
    }
    if ($tracked.Count -gt 1) {
        $pids = ($tracked | ForEach-Object { $_.ProcessId }) -join ', '
        throw "Multiple tracked '$Application' instances match project '$ConfirmedProject' (PIDs: $pids). Specify -ProcessId."
    }

    $targetApplication = $tracked[0]
    $process = Get-Process -Id $targetApplication.ProcessId -ErrorAction SilentlyContinue
    if ($null -eq $process) {
        $remaining = @(Get-WinCCApplicationState | Where-Object { $_.ProcessId -ne $targetApplication.ProcessId })
        Save-WinCCApplicationState -Applications $remaining
        [pscustomobject]@{
            Status = 'AlreadyClosed'
            Application = $Application
            ConfirmedProject = $ConfirmedProject
            ProcessId = $targetApplication.ProcessId
            Closed = $false
            Detail = 'The PID no longer exists, so the instance is treated as already closed outside this command. No stop was attempted; its stale tracking entry was removed.'
        }
        return
    }
    $identity = Test-WinCCTrackedProcessIdentity -TrackedApplication $targetApplication -Process $process
    if (-not $identity.Matches) {
        throw "Refusing to stop PID $($targetApplication.ProcessId): $($identity.Reason). The tracking entry is retained."
    }

    if ($PSCmdlet.ShouldProcess("$Application PID $($targetApplication.ProcessId) for project '$ConfirmedProject'", 'Force-stop the exact tracked CCConfigStudio process (unsaved changes may be lost)')) {
        $process = Get-Process -Id $targetApplication.ProcessId -ErrorAction SilentlyContinue
        if ($null -eq $process) {
            throw "Tracked PID $($targetApplication.ProcessId) exited before it could be stopped. Re-run to clear the stale record."
        }
        $identity = Test-WinCCTrackedProcessIdentity -TrackedApplication $targetApplication -Process $process
        if (-not $identity.Matches) {
            throw "Refusing to stop PID $($targetApplication.ProcessId): $($identity.Reason). The tracking entry is retained."
        }
        Stop-Process -Id $targetApplication.ProcessId -Force -ErrorAction Stop
        $remainingTime = 15
        $stillRunning = $null
        do {
            Start-Sleep -Milliseconds 250
            $stillRunning = Get-Process -Id $targetApplication.ProcessId -ErrorAction SilentlyContinue
            if ($null -eq $stillRunning) { break }
            $postStopIdentity = Test-WinCCTrackedProcessIdentity -TrackedApplication $targetApplication -Process $stillRunning
            if (-not $postStopIdentity.Matches) { break }
            $remainingTime -= 0.25
        } while ($remainingTime -gt 0)
        if ($null -ne $stillRunning) {
            $postStopIdentity = Test-WinCCTrackedProcessIdentity -TrackedApplication $targetApplication -Process $stillRunning
            if ($postStopIdentity.Matches) {
                throw "The tracked '$Application' process PID $($targetApplication.ProcessId) is still running after Stop-Process."
            }
        }

        $remaining = @(Get-WinCCApplicationState | Where-Object { $_.ProcessId -ne $targetApplication.ProcessId })
        Save-WinCCApplicationState -Applications $remaining
        [pscustomobject]@{
            Status = 'Stopped'
            Application = $Application
            ConfirmedProject = $ConfirmedProject
            ProcessId = $targetApplication.ProcessId
            ExecutablePath = $targetApplication.ExecutablePath
            Closed = $true
            Warning = 'Force-stopping may discard unsaved changes.'
        }
    }
    else {
        [pscustomobject]@{
            Status = 'NotStopped'
            Application = $Application
            ConfirmedProject = $ConfirmedProject
            ProcessId = $targetApplication.ProcessId
            Closed = $false
            Warning = 'No process was stopped; the tracking entry was retained.'
        }
    }
    return
}

if ([string]::IsNullOrWhiteSpace($ConfirmedProject)) {
    throw '-Launch requires -ConfirmedProject so the intended open WinCC project can be verified.'
}

$projectCheck = Assert-WinCCProjectOpen -ProjectName $ConfirmedProject
$install = Get-WinCCInstallInfo
$commonFilesRoot = [Environment]::GetFolderPath([Environment+SpecialFolder]::CommonProgramFilesX86)
if ([string]::IsNullOrWhiteSpace($commonFilesRoot)) {
    $commonFilesRoot = Join-Path ${env:ProgramFiles(x86)} 'Common Files'
}
if ([string]::IsNullOrWhiteSpace($commonFilesRoot)) {
    throw 'Could not determine the Windows x86 Common Files directory for CCConfigStudio.'
}

$definition = Get-WinCCApplicationDefinition -Application $Application
$executablePath = Resolve-WinCCApplicationExecutable -Application $Application -InstallationPath $install.Inst_Path -CommonFilesRoot $commonFilesRoot
$arguments = @()
if ($definition.Location -eq 'ConfigStudio') {
    $arguments = @($definition.Argument)
}

if ($PSCmdlet.ShouldProcess("$Application for project '$ConfirmedProject'", "Launch '$executablePath'")) {
    $process = Start-WinCCApplicationProcess -Path $executablePath -Arguments $arguments
    $tracked = $null
    $trackingError = $null
    if ($definition.Location -eq 'ConfigStudio') {
        try {
            $startedProcess = Get-Process -Id $process.Id -ErrorAction Stop
            $processPath = $startedProcess.Path
            if ([string]::IsNullOrWhiteSpace($processPath) -or $startedProcess.ProcessName -notin @('CCConfigStudio', 'CCConfigStudio_x64')) {
                throw "Started PID $($process.Id) is not a verifiable CCConfigStudio process."
            }
            $tracked = [pscustomobject]@{
                Application = $Application
                ProcessId = [int]$startedProcess.Id
                ProcessName = $startedProcess.ProcessName
                ExecutablePath = $processPath
                StartTimeUtcTicks = [long]$startedProcess.StartTime.ToUniversalTime().Ticks
                ConfirmedProject = $ConfirmedProject
                Argument = $definition.Argument
            }
            $state = @(Get-WinCCApplicationState)
            $state += $tracked
            Save-WinCCApplicationState -Applications $state
        }
        catch {
            $trackingError = $_.Exception.Message
        }
    }
    [pscustomobject]@{
        Status = $(if ($definition.Location -eq 'ConfigStudio' -and $null -eq $tracked) { 'StartedTrackingFailed' } else { 'Started' })
        Application = $Application
        ExecutablePath = $executablePath
        Arguments = $arguments
        ConfirmedProject = $ConfirmedProject
        TargetVerification = 'CCStartStopProjectInfo'
        ProjectEvidence = $projectCheck.Evidence
        MatchedProject = $projectCheck.MatchedValue
        ProcessId = $process.Id
        Started = $true
        TrackedForClose = $null -ne $tracked
        TrackingError = $trackingError
    }
}
else {
    [pscustomobject]@{
        Status = 'NotStarted'
        Application = $Application
        ExecutablePath = $executablePath
        Arguments = $arguments
        ConfirmedProject = $ConfirmedProject
        TargetVerification = 'CCStartStopProjectInfo'
        ProjectEvidence = $projectCheck.Evidence
        MatchedProject = $projectCheck.MatchedValue
        ProcessId = $null
        Started = $false
        TrackedForClose = $false
        TrackingError = $null
    }
}
