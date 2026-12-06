[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\Manage-WinCCApplication.ps1'
$source = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}

$expectedFunctions = @(
    'Get-WinCCApplicationDefinition',
    'Resolve-WinCCApplicationExecutable',
    'Test-WinCCProjectInfo',
    'Get-WinCCApplicationState',
    'Save-WinCCApplicationState',
    'Test-WinCCTrackedProcessIdentity',
    'Start-WinCCApplicationProcess'
)
$functions = @($syntax.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $expectedFunctions
}, $true))
if ($functions.Count -ne $expectedFunctions.Count) {
    throw 'Expected application-map and executable-resolution functions were not found.'
}
foreach ($function in $functions) {
    . ([scriptblock]::Create($function.Extent.Text))
}

foreach ($case in @(
    @{ Name = 'exact project label'; Text = "Project Name: DemoProject`r`nState: Open"; Expected = 'DemoProject'; Matched = $true },
    @{ Name = 'project path label'; Text = "Project Path = D:\Siemens\DemoProject.mcp`r`n"; Expected = 'DemoProject'; Matched = $true },
    @{ Name = 'CCStartStop opened project line'; Text = "Opened Project: \\SERVER\Projects\DemoProject.mcp`r`nRuntime active: no"; Expected = 'DemoProject.mcp'; Matched = $true },
    @{ Name = 'exact standalone project path'; Text = "D:\Siemens\DemoProject.mcp`r`n"; Expected = 'D:\Siemens\DemoProject.mcp'; Matched = $true },
    @{ Name = 'different project'; Text = "Project Name: OtherProject"; Expected = 'DemoProject'; Matched = $false },
    @{ Name = 'mere substring'; Text = "Description: DemoProject is not open"; Expected = 'DemoProject'; Matched = $false },
    @{ Name = 'missing project label'; Text = 'Runtime: Active'; Expected = 'DemoProject'; Matched = $false },
    @{ Name = 'empty report'; Text = ''; Expected = 'DemoProject'; Matched = $false }
)) {
    $result = Test-WinCCProjectInfo -InfoText $case.Text -ExpectedProject $case.Expected
    if ($result.Matched -ne $case.Matched) {
        throw "Project report parser failed case '$($case.Name)'."
    }
}

$harmless = Join-Path $env:SystemRoot 'System32\whoami.exe'
if (-not (Test-Path -LiteralPath $harmless -PathType Leaf)) {
    throw 'The launch-argument test needs the harmless whoami.exe.'
}
foreach ($case in @(
    @{ Name = 'no arguments given'; Arguments = $null },
    @{ Name = 'empty argument list (Grafexe, CCScriptEditor, gsccs.exe)'; Arguments = @() },
    @{ Name = 'one argument (Configuration Studio plugin style)'; Arguments = @('/?') }
)) {
    $started = $null
    try {
        if ($null -eq $case.Arguments) {
            $started = Start-WinCCApplicationProcess -Path $harmless
        }
        else {
            $started = Start-WinCCApplicationProcess -Path $harmless -Arguments $case.Arguments
        }
        if ($null -eq $started -or $started.Id -le 0) {
            throw "Start-WinCCApplicationProcess returned no process for case '$($case.Name)'."
        }
        if (-not $started.WaitForExit(15000)) {
            throw "The harmless test process did not exit for case '$($case.Name)'."
        }
    }
    finally {
        if ($null -ne $started) { $started.Dispose() }
    }
}

$trackingRoot = Join-Path ([IO.Path]::GetTempPath()) ('WinCCApplicationTrackingTests-' + [guid]::NewGuid().ToString('N'))
$script:WinCCApplicationStatePath = Join-Path $trackingRoot 'managed-applications.json'
try {
    $trackedApplication = [pscustomobject]@{
        Application = 'TagManagement'
        ProcessId = 1234
        ProcessName = 'CCConfigStudio_x64'
        ExecutablePath = 'C:\Program Files\Common Files\Siemens\Bin\CCConfigStudio_x64.exe'
        StartTimeUtcTicks = [datetime]::UtcNow.Ticks
        ConfirmedProject = 'DemoProject'
        Argument = 'StartPlugIn=TagManagement'
    }
    $liveProcess = [pscustomobject]@{
        Id = 1234
        ProcessName = 'CCConfigStudio_x64'
        Path = $trackedApplication.ExecutablePath
        StartTime = [datetime]::new($trackedApplication.StartTimeUtcTicks, [DateTimeKind]::Utc).ToLocalTime()
    }
    $identity = Test-WinCCTrackedProcessIdentity -TrackedApplication $trackedApplication -Process $liveProcess
    if (-not $identity.Matches) { throw "Matching tracked process was rejected: $($identity.Reason)" }
    foreach ($mutation in @(
        @{ Name = 'different PID'; Change = { $liveProcess.Id = 9999 } },
        @{ Name = 'wrong image'; Change = { $liveProcess.ProcessName = 'other' } },
        @{ Name = 'wrong path'; Change = { $liveProcess.Path = 'C:\Other\CCConfigStudio_x64.exe' } },
        @{ Name = 'reused PID'; Change = { $liveProcess.StartTime = $liveProcess.StartTime.AddSeconds(1) } }
    )) {
        $liveProcess.Id = 1234
        $liveProcess.ProcessName = 'CCConfigStudio_x64'
        $liveProcess.Path = $trackedApplication.ExecutablePath
        $liveProcess.StartTime = [datetime]::new($trackedApplication.StartTimeUtcTicks, [DateTimeKind]::Utc).ToLocalTime()
        & $mutation.Change
        $identity = Test-WinCCTrackedProcessIdentity -TrackedApplication $trackedApplication -Process $liveProcess
        if ($identity.Matches) { throw "Unsafe process identity was accepted: $($mutation.Name)" }
    }
    Save-WinCCApplicationState -Applications @($trackedApplication)
    $loadedState = @(Get-WinCCApplicationState)
    if ($loadedState.Count -ne 1 -or $loadedState[0].ProcessId -ne 1234 -or $loadedState[0].Argument -ne 'StartPlugIn=TagManagement') {
        throw 'Tracked application state did not survive a JSON round trip.'
    }
    $stateFile = Get-Content -LiteralPath $script:WinCCApplicationStatePath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($stateFile.SchemaVersion -ne 1 -or $stateFile.Applications.Count -ne 1) {
        throw 'Tracking file schema is incorrect.'
    }
}
finally {
    if (Test-Path -LiteralPath $trackingRoot) {
        Remove-Item -LiteralPath $trackingRoot -Recurse -Force
    }
}

$expected = [ordered]@{
    Grafexe = $null
    CCScriptEditor = $null
    GlobalCScriptEditor = $null
    MachineManagement = 'StartPlugIn=MachineManagement'
    TagManagement = 'StartPlugIn=TagManagement'
    AlarmLogging = 'StartPlugIn=AlarmLogging'
    TagLogging = 'StartPlugIn=TagLogging'
    TextLibrary = 'StartPlugIn=TextLibrary'
    UserAdministrator = 'StartPlugIn=UserAdministrator'
    UserArchive = 'StartPlugIn=UserArchive'
    HornEditor = 'StartPlugIn=HornEditor'
    PictureTree = 'StartPlugIn=PictureTree'
    ResourceList = 'StartPlugIn=ResourceList'
    MenuToolbar = 'StartPlugIn=MenuToolbar'
    RestConnector = 'StartPlugIn=RestConnector'
    AuditEditor = 'StartPlugIn=AuditEditor'
}

foreach ($application in $expected.Keys) {
    $definition = Get-WinCCApplicationDefinition -Application $application
    if ($definition.Argument -cne $expected[$application]) {
        throw "Unexpected launch argument for '$application'."
    }
}
foreach ($application in @('Grafexe', 'CCScriptEditor', 'GlobalCScriptEditor')) {
    $definition = Get-WinCCApplicationDefinition -Application $application
    if ($definition.Location -cne 'WinCCBin') {
        throw "'$application' must resolve below registry Inst_Path\bin."
    }
}
foreach ($application in @($expected.Keys | Where-Object { $_ -notin @('Grafexe', 'CCScriptEditor', 'GlobalCScriptEditor') })) {
    $definition = Get-WinCCApplicationDefinition -Application $application
    if ($definition.Location -cne 'ConfigStudio' -or $definition.Executable -cne 'CCConfigStudio.exe') {
        throw "'$application' must resolve through Configuration Studio."
    }
}

$tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('WinCCApplicationTests-' + [guid]::NewGuid().ToString('N'))
$installPath = Join-Path $tempRoot 'WinCC'
$commonFilesRoot = Join-Path $tempRoot 'Common Files'
try {
    $winccBin = Join-Path $installPath 'bin'
    $configBin = Join-Path $commonFilesRoot 'Siemens\Bin'
    New-Item -ItemType Directory -Path $winccBin, $configBin -Force | Out-Null

    foreach ($name in @('Grafexe.exe', 'CCScriptEditor.exe', 'gsccs.exe')) {
        $file = Join-Path $winccBin $name
        New-Item -ItemType File -Path $file | Out-Null
    }
    $resolved = Resolve-WinCCApplicationExecutable -Application 'Grafexe' -InstallationPath $installPath -CommonFilesRoot $commonFilesRoot
    if ($resolved -cne (Join-Path $winccBin 'Grafexe.exe')) {
        throw 'Grafexe must resolve from Inst_Path\bin.'
    }

    $config32 = Join-Path $configBin 'CCConfigStudio.exe'
    $config64 = Join-Path $configBin 'CCConfigStudio_x64.exe'
    New-Item -ItemType File -Path $config32, $config64 | Out-Null
    $resolved = Resolve-WinCCApplicationExecutable -Application 'TagManagement' -InstallationPath $installPath -CommonFilesRoot $commonFilesRoot
    if ($resolved -cne $config64) {
        throw 'CCConfigStudio_x64.exe must be preferred when both variants exist.'
    }
    Remove-Item -LiteralPath $config64
    $resolved = Resolve-WinCCApplicationExecutable -Application 'TagManagement' -InstallationPath $installPath -CommonFilesRoot $commonFilesRoot
    if ($resolved -cne $config32) {
        throw 'CCConfigStudio.exe must be used when the x64 variant is absent.'
    }
    Remove-Item -LiteralPath $config32
    $failure = $null
    try {
        Resolve-WinCCApplicationExecutable -Application 'TagManagement' -InstallationPath $installPath -CommonFilesRoot $commonFilesRoot
    }
    catch {
        $failure = $_.Exception.Message
    }
    if ($failure -notlike '*Neither CCConfigStudio_x64.exe nor CCConfigStudio.exe*') {
        throw 'Missing Configuration Studio must fail explicitly without PATH fallback.'
    }

    foreach ($application in @('CCScriptEditor', 'GlobalCScriptEditor')) {
        $definition = Get-WinCCApplicationDefinition -Application $application
        $resolved = Resolve-WinCCApplicationExecutable -Application $application -InstallationPath $installPath -CommonFilesRoot $commonFilesRoot
        if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
            throw "Could not resolve '$($definition.Executable)' from the installed WinCC bin."
        }
    }

    if ($source -notmatch [regex]::Escape('Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Siemens\WinCC\Setup')) {
        throw 'The documented 32-bit WinCC setup registry key is missing.'
    }
    if ($source -notmatch '(?s)if \(\$PSCmdlet\.ShouldProcess\("\$Application for project.*?Start-WinCCApplicationProcess') {
        throw 'Launching must remain behind ShouldProcess.'
    }
    if ($source -notmatch '(?s)Assert-WinCCProjectOpen\s+-ProjectName\s+\$ConfirmedProject.*?Start-WinCCApplicationProcess\s+-Path') {
        throw 'The project must be checked through CCStartStop before application launch.'
    }
    if ($source -match 'Start-Process\s+-FilePath\s+\$executablePath') {
        throw 'The launch flow must start applications through Start-WinCCApplicationProcess, which omits an empty -ArgumentList.'
    }
    if ($source -notmatch '(?s)Resolve-WinCCStartStopPath.*?"/out:\$reportPath".*?Test-WinCCProjectInfo') {
        throw 'The project check must use CCStartStop /out and the strict report parser.'
    }
    if ($source -notmatch 'Could not reliably match the open WinCC project.*?No application was launched') {
        throw 'Unknown project-info formats must fail closed.'
    }
    if ($source -notmatch '(?s)ProcessId\s*=\s*\[int\]\$startedProcess\.Id.*?StartTimeUtcTicks\s*=\s*\[long\]\$startedProcess\.StartTime\.ToUniversalTime\(\)\.Ticks.*?Save-WinCCApplicationState\s+-Applications\s+\$state') {
        throw 'CCConfigStudio launch must persist the exact process identity for later closing.'
    }
    if ($source -notmatch '(?s)if \(\$PSCmdlet\.ShouldProcess.*?Get-Process\s+-Id\s+\$targetApplication\.ProcessId.*?Test-WinCCTrackedProcessIdentity.*?Stop-Process\s+-Id\s+\$targetApplication\.ProcessId\s+-Force') {
        throw 'Closing must verify process identity and stop only the exact tracked PID.'
    }
    if ($source -notmatch '(?s)\$process\s*=\s*Get-Process\s+-Id\s+\$targetApplication\.ProcessId\s+-ErrorAction\s+SilentlyContinue\s+if \(\$null\s+-eq\s+\$process\).*?Status\s*=\s*''AlreadyClosed''.*?No stop was attempted.*?return\s+}\s+\$identity\s*=\s*Test-WinCCTrackedProcessIdentity') {
        throw 'A missing PID must be reported as already closed before any stop attempt.'
    }
    if ($source -notmatch '(?s)Stop-Process\s+-Id\s+\$targetApplication\.ProcessId\s+-Force.*?Save-WinCCApplicationState\s+-Applications\s+\$remaining') {
        throw 'Tracking state must only be cleared after a successful stop and exit check.'
    }
    if ($source -notmatch '(?s)if \(\$tracked\.Count -gt 1\).*?-ProcessId') {
        throw 'Ambiguous tracked instances must require an explicit PID.'
    }
    if ($source -notmatch 'Force-stop the exact tracked CCConfigStudio process \(unsaved changes may be lost\)') {
        throw 'Force-close must warn that unsaved changes may be lost.'
    }
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}

'PASS: WinCC application map, project verification, PID tracking and reuse protection, exact-instance close guards, plugin arguments, registry-derived paths, x64 preference, and missing-install errors.'
