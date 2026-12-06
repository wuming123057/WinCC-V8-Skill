[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot '..\scripts\New-WinCCTagBatch.ps1'
$source = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}
$backendNames = @('Assert-WinCCConfigurationStudioRunning', 'New-WinCCHmigoObject', 'Get-WinCCHmigoConstants', 'Get-WinCCHmigoList', 'Invoke-WinCCHmigoCreateTag', 'Remove-WinCCComReference')
$backends = @($syntax.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $backendNames
}, $true))
if ($backends.Count -ne $backendNames.Count) {
    throw 'The offline test must replace every COM backend function before running the draft.'
}
foreach ($backend in ($backends | Sort-Object { $_.Extent.StartOffset } -Descending)) {
    $source = $source.Remove($backend.Extent.StartOffset, $backend.Extent.EndOffset - $backend.Extent.StartOffset)
}
$draft = [scriptblock]::Create($source)

$processBackend = @($backends | Where-Object Name -eq 'Assert-WinCCConfigurationStudioRunning')[0].Extent.Text
foreach ($processName in @('CCConfigStudio', 'CCConfigStudio_x64', 'unrelated')) {
    & {
        param($Definition, $ProcessName)
        function Get-Process { [pscustomobject]@{ProcessName = $ProcessName} }
        . ([scriptblock]::Create($Definition))
        $failure = $null
        try { Assert-WinCCConfigurationStudioRunning } catch { $failure = $_.Exception.Message }
        if ($ProcessName -eq 'unrelated') {
            if ($failure -notlike '*Open Tag Management*') { throw 'Unrelated processes must not satisfy the Configuration Studio prerequisite.' }
        }
        elseif ($failure) { throw $failure }
    } $processBackend $processName
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)

    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

function Assert-Like {
    param([object]$Text, [string]$Pattern, [string]$Message)

    if ($Text -isnot [string] -or $Text -notlike $Pattern) {
        throw "$Message (expected like '$Pattern', got '$Text')."
    }
}

function Reset-FakeHmigo {
    $script:StudioRunning = $true
    $script:StudioChecks = 0
    $script:Connections = 0
    $script:ProgIds = New-Object 'System.Collections.Generic.List[string]'
    $script:ConstantReads = 0
    $script:RequestedConstants = $null
    $script:CreateCalls = New-Object 'System.Collections.Generic.List[object]'
    $script:Released = New-Object 'System.Collections.Generic.List[object]'
    $script:ConnectError = $false
    $script:ListError = $false
    $script:FailCreateName = $null
    $script:FakeConnections = @('PLC1', 'PLC2')
    $script:FakeConstants = @{
        TAG_NAMES = 5; TAG_CONNECTIONS = 3; OBJECT_OPENED = 3
        TAG_BINARY_TAG = 1; TAG_SIGNED_32BIT_VALUE = 6; TAG_FLOATINGPOINT_NUMBER_32BIT_IEEE_754 = 8; TAG_TEXT_TAG_8BIT_CHARACTER_SET = 10
    }
    $hmigo = [pscustomobject]@{
        Tags = @{}; ObjectStateTag = 2; TagName = ''; TagType = 0; TagConnection = ''; TagGroupName = ''; TagStart = $null
        Commits = 0; Closes = 0; FailCommit = $false; DriftType = $false; StaysClosed = $false
    }
    $hmigo | Add-Member ScriptMethod CommitTag {
        $this.Commits++
        if ($this.FailCommit) {
            throw 'Simulated CommitTag failure.'
        }
        $this.Tags[$this.TagName] = [pscustomobject]@{ Name = $this.TagName; Type = $this.TagType; Connection = $this.TagConnection; Group = $this.TagGroupName; Start = $this.TagStart }
    }
    $hmigo | Add-Member ScriptMethod CloseTag {
        $this.Closes++
        $this.ObjectStateTag = 2
    }
    $hmigo | Add-Member ScriptMethod GetTag {
        param($Name)
        if (-not $this.Tags.ContainsKey($Name)) {
            throw "Tag '$Name' was not found."
        }
        $stored = $this.Tags[$Name]
        $this.TagName = $stored.Name
        $this.TagType = $(if ($this.DriftType) { $stored.Type + 1 } else { $stored.Type })
        $this.TagConnection = $stored.Connection
        $this.TagGroupName = $stored.Group
        $this.TagStart = $stored.Start
        $this.ObjectStateTag = 3
    }
    $script:FakeHmigo = $hmigo
}

function Assert-WinCCConfigurationStudioRunning {
    $script:StudioChecks++
    if (-not $script:StudioRunning) {
        throw 'Open Tag Management: CCConfigStudio.exe or CCConfigStudio_x64.exe must be running.'
    }
}

function New-WinCCHmigoObject {
    param([string]$ProgId)

    $script:Connections++
    $script:ProgIds.Add($ProgId)
    if ($script:ConnectError) {
        throw 'Simulated class-not-registered failure.'
    }
    return $script:FakeHmigo
}

function Get-WinCCHmigoConstants {
    param([object]$Hmigo, [string[]]$Names)

    $script:ConstantReads++
    $script:RequestedConstants = $Names
    $subset = @{}
    foreach ($name in $Names) {
        if ($script:FakeConstants.ContainsKey($name)) {
            $subset[$name] = $script:FakeConstants[$name]
        }
    }
    return $subset
}

function Get-WinCCHmigoList {
    param([object]$Hmigo, [int]$ListType, [string]$Filter)

    if ($script:ListError) {
        throw 'Simulated ListTag failure.'
    }
    if ($ListType -eq 5) { return @($Hmigo.Tags.Keys) }
    if ($ListType -eq 3) { return $script:FakeConnections }
    throw "Unexpected list type '$ListType'."
}

function Invoke-WinCCHmigoCreateTag {
    param([object]$Hmigo, [string]$Name, [int]$Type, [object]$Connection, [object]$Address, [object]$Group)

    $script:CreateCalls.Add([pscustomobject]@{ Name = $Name; Type = $Type; Connection = $Connection; Address = $Address; Group = $Group })
    if ($Name -eq $script:FailCreateName) {
        throw 'Simulated CreateTag failure.'
    }
    $Hmigo.TagName = $Name
    $Hmigo.TagType = $Type
    $Hmigo.TagConnection = [string]$Connection
    $Hmigo.TagGroupName = [string]$Group
    $Hmigo.TagStart = $null
    $Hmigo.ObjectStateTag = $(if ($Hmigo.StaysClosed) { 2 } else { 3 })
}

function Remove-WinCCComReference {
    param([object]$Value)

    if ($null -ne $Value) {
        $script:Released.Add($Value)
    }
}

function Invoke-OfflineDraft {
    param([hashtable]$Parameters)

    $output = New-Object 'System.Collections.Generic.List[object]'
    $failure = $null
    try {
        & $draft @Parameters | ForEach-Object { $output.Add($_) }
    }
    catch {
        $failure = $_.Exception.Message
    }
    $report = $null
    if ($output.Count -eq 1 -and $output[0] -is [string] -and $output[0].TrimStart().StartsWith('{')) {
        $report = ConvertFrom-Json -InputObject $output[0] -ErrorAction Stop
    }
    [pscustomobject]@{ Output = $output.ToArray(); Error = $failure; Report = $report }
}

function New-TagManifest {
    param([object[]]$Tags, [string]$Project = 'DemoProject')

    return ([pscustomobject]@{ schemaVersion = 1; kind = 'hmigoTags'; project = $Project; tags = $Tags } | ConvertTo-Json -Depth 8 -Compress)
}

function New-Tag {
    param([string]$Name, [string]$Type = 'TAG_SIGNED_32BIT_VALUE')

    return [pscustomobject]@{ name = $Name; type = $Type }
}

$flag = New-Tag 'Motor1_Run' 'TAG_BINARY_TAG'
$flag | Add-Member NoteProperty start 1
$flag | Add-Member NoteProperty group 'Motors'
$speed = New-Tag 'Motor1_Speed'
$speed | Add-Member NoteProperty connection 'PLC1'
$speed | Add-Member NoteProperty address 'DB1,DD0'
$speed | Add-Member NoteProperty group 'Motors'
$temperature = New-Tag 'Motor1_Temp' 'TAG_FLOATINGPOINT_NUMBER_32BIT_IEEE_754'
$batch = New-TagManifest @($flag, $speed, $temperature)
$confirmed = @{ ManifestJson = $batch; ProgId = 'HMIGenObjects.HMIGO.1'; Execute = $true; ConfirmedProject = 'DemoProject'; AcceptUnverifiedHmigo = $true }

Reset-FakeHmigo
$outcome = Invoke-OfflineDraft @{ ManifestJson = $batch }
Assert-Equal $outcome.Error $null 'A valid manifest must validate offline'
Assert-Equal $outcome.Report.Status 'Validated' 'Default mode only validates'
Assert-Equal $outcome.Report.Results.Count 3 'Every tag must appear in the plan'
Assert-Equal $script:Connections 0 'Validation must not create the COM object'

$invalid = [ordered]@{
    'unknown type' = (New-TagManifest @((New-Tag 'A' 'TAG_INT')))
    'type case' = (New-TagManifest @((New-Tag 'A' 'tag_binary_tag')))
    'name starts with digit' = (New-TagManifest @((New-Tag '1A')))
    'name with space' = (New-TagManifest @((New-Tag 'A B')))
    'duplicate ignoring case' = (New-TagManifest @((New-Tag 'Alpha'), (New-Tag 'ALPHA')))
    'empty tags' = (New-TagManifest @())
    'blank project' = (New-TagManifest @((New-Tag 'A')) ' ')
    'wrong schema' = $batch.Replace('"schemaVersion":1', '"schemaVersion":2')
    'wrong kind' = $batch.Replace('hmigoTags', 'tags')
    'unknown field' = $batch.Replace('"project"', '"extra":1,"project"')
    'boolean start on binary' = $batch.Replace('"start":1', '"start":true')
    'binary start two' = $batch.Replace('"start":1', '"start":2')
    'address without connection' = $batch.Replace('"connection":"PLC1",', '')
    'bad group' = $batch.Replace('"group":"Motors"', '"group":"Mo tors"')
    'quote in connection' = $batch.Replace('PLC1', 'PL\"C1')
}
foreach ($label in $invalid.Keys) {
    Reset-FakeHmigo
    $outcome = Invoke-OfflineDraft @{ ManifestJson = $invalid[$label] }
    if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
        throw "An invalid manifest was accepted: $label"
    }
    Assert-Equal $script:Connections 0 "Invalid manifest '$label' must fail before connecting"
}
foreach ($case in @(
    @{ Label = 'start on raw data'; Tag = (New-Tag 'Blob' 'TAG_RAW_DATA_TYPE'); Start = 1 },
    @{ Label = 'number start on text'; Tag = (New-Tag 'Label' 'TAG_TEXT_TAG_8BIT_CHARACTER_SET'); Start = 5 },
    @{ Label = 'text start on number'; Tag = (New-Tag 'Count'); Start = 'x' }
)) {
    Reset-FakeHmigo
    $case.Tag | Add-Member NoteProperty start $case.Start
    $outcome = Invoke-OfflineDraft @{ ManifestJson = (New-TagManifest @($case.Tag)) }
    if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
        throw "A start value of the wrong kind was accepted: $($case.Label)"
    }
}
Reset-FakeHmigo
$textTag = New-Tag 'Label' 'TAG_TEXT_TAG_8BIT_CHARACTER_SET'
$textTag | Add-Member NoteProperty start 'idle'
$outcome = Invoke-OfflineDraft @{ ManifestJson = (New-TagManifest @($textTag)) }
Assert-Equal $outcome.Error $null 'A text start value must validate'

foreach ($parameters in @(
    @{ ManifestJson = $batch; PreflightOnly = $true; Execute = $true; ProgId = 'HMIGenObjects.HMIGO.1' },
    @{ ManifestJson = $batch; PreflightOnly = $true; ProgId = '' },
    @{ ManifestJson = $batch; PreflightOnly = $true; ProgId = 'not a progid' },
    @{ ManifestJson = $batch; PreflightOnly = $true; ProgId = 'HMIGenObjects.HMIGO.1'; AcceptUnverifiedHmigo = $true },
    @{ ManifestJson = $batch; ConfirmedProject = 'DemoProject' },
    @{ ManifestJson = $batch; AcceptUnverifiedHmigo = $true },
    @{ ManifestJson = $batch; ProgId = 'HMIGenObjects.HMIGO.1'; Execute = $true; AcceptUnverifiedHmigo = $true },
    @{ ManifestJson = $batch; ProgId = 'HMIGenObjects.HMIGO.1'; Execute = $true; ConfirmedProject = 'Other'; AcceptUnverifiedHmigo = $true },
    @{ ManifestJson = $batch; ProgId = 'HMIGenObjects.HMIGO.1'; Execute = $true; ConfirmedProject = 'DemoProject' },
    @{ ManifestJson = $batch; Execute = $true; ConfirmedProject = 'DemoProject'; AcceptUnverifiedHmigo = $true; ProgId = '' }
)) {
    Reset-FakeHmigo
    $outcome = Invoke-OfflineDraft $parameters
    if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
        throw "Incompatible or missing mode parameters were accepted: $($parameters.Keys -join ',')"
    }
    Assert-Equal $script:Connections 0 'Mode errors must fail before connecting'
}

Reset-FakeHmigo
$outcome = Invoke-OfflineDraft ($confirmed + @{ WhatIf = $true })
Assert-Equal $outcome.Error $null 'WhatIf must not fail'
Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf must not execute'
Assert-Equal $script:Connections 0 'WhatIf must never connect'
Assert-Equal $script:StudioChecks 0 'WhatIf must not inspect the live environment'

foreach ($mode in @(
    @{ManifestJson = $batch; PreflightOnly = $true},
    $confirmed,
    @{ListTags = $true; ConfirmedProject = 'DemoProject'}
)) {
    Reset-FakeHmigo
    $script:StudioRunning = $false
    $outcome = Invoke-OfflineDraft $mode
    Assert-Like $outcome.Error '*Open Tag Management*' 'Missing configuration studio must give actionable guidance'
    Assert-Equal $script:Connections 0 'Process checks must precede COM creation'
}

Reset-FakeHmigo
$outcome = Invoke-OfflineDraft @{ListTags = $true; ConfirmedProject = 'DemoProject'}
Assert-Equal $outcome.Error $null 'An empty project must be readable'
Assert-Equal $outcome.Report.Status 'Read' 'Listing is not creation'
Assert-Equal @($outcome.Report.Results).Count 0 'An empty list must remain an array'
Assert-Equal $script:ProgIds[0] 'HMIGenObjects.HMIGO' 'The operator-specified ProgID must be the default'

Reset-FakeHmigo
$script:FakeHmigo.Tags['rect_001'] = [pscustomobject]@{Name='rect_001'; Type=6; Connection=''; Group='Rects'; Start=10}
$script:FakeHmigo.Tags['circle_001'] = [pscustomobject]@{Name='circle_001'; Type=6; Connection=''; Group=''; Start=20}
$outcome = Invoke-OfflineDraft @{ListTags = $true; Filter = 'rect_*'; ConfirmedProject = 'DemoProject'}
Assert-Equal $outcome.Error $null 'Existing variables must be readable'
Assert-Equal @($outcome.Report.Results).Count 1 'The filter must select matching names'
Assert-Equal $outcome.Report.Results[0].Name 'rect_001' 'Names must be preserved'
Assert-Equal $outcome.Report.Results[0].Type 6 'Types must be read'
Assert-Equal $outcome.Report.Results[0].Start 10 'Configured start values must be read'
Assert-Equal $outcome.Report.ReadOnly $true 'Listing must report read-only intent'
Assert-Equal $script:CreateCalls.Count 0 'Reading must not create'
Assert-Equal $script:FakeHmigo.Commits 0 'Reading must not commit'
Assert-Equal $script:FakeHmigo.Closes 1 'Opened read handles must close'

Reset-FakeHmigo
$script:FakeHmigo.Tags['Broken'] = [pscustomobject]@{Name='Broken'; Type=6; Connection=''; Group=''; Start=0}
$script:FakeHmigo | Add-Member ScriptMethod GetTag { param($Name) throw 'Simulated GetTag failure.' } -Force
$outcome = Invoke-OfflineDraft @{ListTags = $true; ConfirmedProject = 'DemoProject'}
Assert-Equal $outcome.Report.Status 'Failed' 'Failed details must not be reported as a successful inventory'
Assert-Like $outcome.Report.Results[0].Error '*GetTag failure*' 'The failing tag must retain its read error'
Assert-Equal $script:FakeHmigo.Closes 1 'Read failure must still close the tag handle'
Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeHmigo) }).Count 1 'Read failure must release HMIGO'

Reset-FakeHmigo
$script:ListError = $true
$outcome = Invoke-OfflineDraft @{ListTags = $true; ConfirmedProject = 'DemoProject'}
Assert-Equal $outcome.Report.Status 'Failed' 'List failures must not become empty success'
Assert-Equal $script:CreateCalls.Count 0 'Failed reads must not create'

Reset-FakeHmigo
$script:FakeHmigo.Tags['Existing'] = [pscustomobject]@{ Name = 'Existing'; Type = 6; Connection = ''; Group = ''; Start = $null }
$outcome = Invoke-OfflineDraft @{ ManifestJson = $batch; ProgId = 'HMIGenObjects.HMIGO.1'; PreflightOnly = $true }
Assert-Equal $outcome.Error $null 'A clean preflight must pass'
Assert-Equal $outcome.Report.Status 'Preflighted' 'Preflight must report Preflighted'
Assert-Equal $outcome.Report.ExistingTagCount 1 'Existing tags must be counted'
Assert-Equal @($outcome.Report.Preflight | Where-Object Status -eq 'Ready').Count 3 'All planned tags must be Ready'
Assert-Equal $script:CreateCalls.Count 0 'Preflight must not create tags'
Assert-Equal $script:FakeHmigo.Commits 0 'Preflight must not commit'
Assert-Equal $script:ProgIds[0] 'HMIGenObjects.HMIGO.1' 'The supplied ProgID, not a guess, must be used'
Assert-Equal ($script:RequestedConstants -join ',') 'OBJECT_OPENED,TAG_BINARY_TAG,TAG_CONNECTIONS,TAG_FLOATINGPOINT_NUMBER_32BIT_IEEE_754,TAG_NAMES,TAG_SIGNED_32BIT_VALUE' 'Only the needed enums may be requested'
Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeHmigo) }).Count 1 'The HMIGO object must be released once'

$conflicts = [ordered]@{
    'existing tag (case-insensitive)' = { $script:FakeHmigo.Tags['MOTOR1_RUN'] = [pscustomobject]@{ Name = 'MOTOR1_RUN'; Type = 1; Connection = ''; Group = ''; Start = $null } }
    'missing connection' = { $script:FakeConnections = @('PLC2') }
}
foreach ($label in $conflicts.Keys) {
    Reset-FakeHmigo
    & $conflicts[$label]
    $outcome = Invoke-OfflineDraft @{ ManifestJson = $batch; ProgId = 'HMIGenObjects.HMIGO.1'; PreflightOnly = $true }
    Assert-Equal $outcome.Report.Status 'Failed' "Preflight must reject: $label"
    Assert-Equal $script:CreateCalls.Count 0 "Nothing may be created: $label"
}
foreach ($fault in @('missingEnum', 'listFailure', 'connectFailure')) {
    Reset-FakeHmigo
    if ($fault -eq 'missingEnum') { $script:FakeConstants.Remove('TAG_NAMES') }
    elseif ($fault -eq 'listFailure') { $script:ListError = $true }
    else { $script:ConnectError = $true }
    $outcome = Invoke-OfflineDraft ($confirmed)
    Assert-Equal $outcome.Report.Status 'Failed' "A $fault must stop before any write"
    Assert-Equal $script:CreateCalls.Count 0 "No tag may be created after: $fault"
}

Reset-FakeHmigo
Set-StrictMode -Version 2.0
try {
    $outcome = Invoke-OfflineDraft $confirmed
}
finally {
    Set-StrictMode -Off
}
Assert-Equal $outcome.Error $null 'An acknowledged, confirmed batch must succeed (caller strict mode on)'
Assert-Equal $outcome.Report.Status 'Succeeded' 'The batch must report success'
Assert-Equal @($outcome.Report.Results | Where-Object ReadbackVerified).Count 3 'Every tag must be read back'
Assert-Equal $outcome.Report.NeedsReview $true 'A changed project needs operator review'
Assert-Equal $script:CreateCalls.Count 3 'Exactly one CreateTag per tag'
Assert-Equal "$($script:CreateCalls[0].Type):$($script:CreateCalls[0].Connection):$($script:CreateCalls[0].Group)" '1::Motors' 'An internal grouped tag passes no connection'
Assert-Equal "$($script:CreateCalls[1].Type):$($script:CreateCalls[1].Connection):$($script:CreateCalls[1].Address):$($script:CreateCalls[1].Group)" '6:PLC1:DB1,DD0:Motors' 'An external tag passes connection, address and group'
Assert-Equal "$($script:CreateCalls[2].Connection)$($script:CreateCalls[2].Address)$($script:CreateCalls[2].Group)" '' 'A bare tag passes no optional values'
Assert-Equal $script:FakeHmigo.Commits 3 'Every tag must be committed'
Assert-Equal $script:FakeHmigo.Tags['Motor1_Run'].Start 1 'The binary start value must be the number 1'
Assert-Equal $script:FakeHmigo.Tags['Motor1_Speed'].Connection 'PLC1' 'The connection must be stored'

$failures = [ordered]@{
    'CreateTag fails' = { $script:FailCreateName = 'Motor1_Speed' }
    'tag not left open' = { $script:FakeHmigo.StaysClosed = $true }
    'commit fails' = { $script:FakeHmigo.FailCommit = $true }
    'readback differs' = { $script:FakeHmigo.DriftType = $true }
}
foreach ($label in $failures.Keys) {
    Reset-FakeHmigo
    & $failures[$label]
    $outcome = Invoke-OfflineDraft $confirmed
    Assert-Equal $outcome.Report.Status 'Failed' "A failure must fail the batch: $label"
    Assert-Equal $outcome.Report.MutationAttempted $true "The attempt must be recorded: $label"
    Assert-Equal $outcome.Report.NeedsReview $true "The project needs review: $label"
    Assert-Equal @($outcome.Report.Results | Where-Object Status -eq 'Failed').Count 1 "Exactly one tag fails: $label"
    Assert-Equal @($outcome.Report.Results | Where-Object Status -eq 'NotRun').Count $(if ($label -eq 'CreateTag fails') { 1 } else { 2 }) "Later tags must not run: $label"
    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeHmigo) }).Count 1 "The object must be released: $label"
}
Reset-FakeHmigo
$script:FakeHmigo.FailCommit = $true
$outcome = Invoke-OfflineDraft $confirmed
Assert-Equal $script:FakeHmigo.Closes 1 'A failed tag must be closed best-effort, never deleted'

$guide = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\references\hmigo-tag-batch.md') -Raw -Encoding UTF8
$example = [regex]::Match($guide, '(?s)```json\s*(.*?)```')
Assert-Equal $example.Success $true 'The guide must contain a JSON manifest example'
Reset-FakeHmigo
$outcome = Invoke-OfflineDraft @{ ManifestJson = $example.Groups[1].Value }
Assert-Equal $outcome.Error $null 'The documented tag manifest must validate'
Assert-Equal $script:Connections 0 'Documentation example validation must remain offline'

'PASS: HMIGO tag batch: manifest validation, mode and acknowledgement gates, read-only preflight, conflict rejection, enum evidence, creation arguments, readback, partial failures, cleanup. No WinCC calls were made.'
