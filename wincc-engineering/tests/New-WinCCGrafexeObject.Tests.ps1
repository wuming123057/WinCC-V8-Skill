[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$script:WinCCExecutorLibDir = (Resolve-Path (Join-Path $PSScriptRoot '..\scripts\lib')).Path
$scriptPath = Join-Path $PSScriptRoot '..\scripts\New-WinCCGrafexeObject.ps1'
$source = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}
$backendNames = @('Get-WinCCGrafexeApplication', 'Remove-WinCCComReference', 'Get-WinCCGrafexeConstants')
$backends = @($syntax.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $backendNames
}, $true))
if ($backends.Count -ne 3) {
    throw 'The offline test must replace all three COM backend functions before running the executor.'
}
$attachText = ($backends | Where-Object { $_.Name -eq 'Get-WinCCGrafexeApplication' }).Extent.Text
$processCheck = $attachText.IndexOf("Get-Process -Name 'Grafexe'")
$fallback = $attachText.IndexOf('Interaction]::GetObject')
if ($processCheck -lt 0 -or $fallback -lt 0 -or $processCheck -gt $fallback -or $attachText -notmatch 'no hidden instance is created') {
    throw 'The attach function must refuse to fall back to GetObject (which starts an invisible editor) when no Grafexe process is running.'
}
foreach ($backend in ($backends | Sort-Object { $_.Extent.StartOffset } -Descending)) {
    $source = $source.Remove($backend.Extent.StartOffset, $backend.Extent.EndOffset - $backend.Extent.StartOffset)
}
$executor = [scriptblock]::Create($source)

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

function New-FakeScriptAction {
    param([string]$Language = 'VBS', [string]$Code = '', [bool]$Compiled = $true)

    $body = $Code.Replace("`r`n", "`n").Replace("`r", "`n")
    $storedSource = $(if ($Language -eq 'C') { "`n" + $body + "`n" } else { $body + "`n" })
    $action = [pscustomobject]@{
        ScriptType = $(if ($Language -eq 'VBS') { 0 } else { 1 })
        Prototype = $(if ($Language -eq 'VBS') { 'Sub OnClick(ByVal Item)' } else { 'void OnClick(char* picture, char* object, char* property)' })
        StoredSource = $storedSource
        IsCompiled = $Compiled
        FailAssignment = $false
        FailCompilation = $false
        ReadbackSuffix = ''
    }
    $action | Add-Member ScriptProperty SourceCode { $this.StoredSource } {
        $script:SourceAssignments++
        if ($this.FailAssignment) {
            throw 'Simulated SourceCode setter failure.'
        }
        $body = [string]$args[0]
        $this.StoredSource = $(if ($this.ScriptType -eq 1) { "`r`n" + $body.Replace("`n", "`r`n") + "`r`n" } else { $body + "`n" }) + $this.ReadbackSuffix
        $this.IsCompiled = -not $this.FailCompilation
    }
    $action | Add-Member ScriptProperty Compiled { $this.IsCompiled }
    return $action
}

function New-FakeLink {
    param([bool]$Drift)

    $link = [pscustomobject]@{ Type = 0; StoredObject = ''; AutomationName = ''; Drift = $Drift }
    $link | Add-Member ScriptProperty ObjectName { if ($this.Drift) { $this.StoredObject + '_x' } else { $this.StoredObject } } { $this.StoredObject = $args[0] }
    return $link
}

function New-FakeEvents {
    $items = @{}
    for ($eventType = 1; $eventType -le 5; $eventType++) {
        $actions = [pscustomobject]@{
            Entries = New-Object 'System.Collections.Generic.List[object]'
            AddCalls = New-Object 'System.Collections.Generic.List[int]'
            FailCreate = $false
            ReturnNull = $false
            FailAssignment = $false
            FailCompilation = $false
            WrongLanguage = $false
            LinkDrift = $false
            ReadbackSuffix = ''
        }
        $actions | Add-Member ScriptProperty Count { $this.Entries.Count }
        $actions | Add-Member ScriptMethod Item {
            param($Index)
            if ($Index -isnot [int] -or $Index -lt 1 -or $Index -gt $this.Entries.Count) {
                throw "Invalid fake action index '$Index'."
            }
            return $this.Entries[$Index - 1]
        }
        $actions | Add-Member ScriptMethod AddAction {
            param($CreationType)
            $this.AddCalls.Add([int]$CreationType)
            $script:ActionCreations++
            if ($this.FailCreate) {
                throw 'Simulated AddAction failure.'
            }
            if ($this.ReturnNull) {
                return $null
            }
            if ($CreationType -eq 81) {
                $connection = [pscustomobject]@{ SourceLink = (New-FakeLink $false); DestinationLink = (New-FakeLink $this.LinkDrift) }
                $this.Entries.Add($connection)
                return $connection
            }
            if ($CreationType -eq 47) {
                $language = 'VBS'
            }
            elseif ($CreationType -eq 63) {
                $language = 'C'
            }
            else {
                throw "A guessed creation enum '$CreationType' was used."
            }
            if ($this.WrongLanguage) {
                $language = $(if ($language -eq 'VBS') { 'C' } else { 'VBS' })
            }
            $action = New-FakeScriptAction $language
            $action.FailAssignment = $this.FailAssignment
            $action.FailCompilation = $this.FailCompilation
            $action.ReadbackSuffix = $this.ReadbackSuffix
            $this.Entries.Add($action)
            return $action
        }
        $items[$eventType] = [pscustomobject]@{ EventType = $eventType; EventName = "Event $eventType"; Actions = $actions }
    }
    $events = [pscustomobject]@{ Items = $items; Lookups = 0; BeforeLookup = $null }
    $events | Add-Member ScriptMethod Item {
        param($Index)
        $this.Lookups++
        if ($null -ne $this.BeforeLookup) {
            & $this.BeforeLookup $this
        }
        if ($Index -isnot [int] -or -not $this.Items.ContainsKey($Index)) {
            throw "Unsupported fake event '$Index'."
        }
        return $this.Items[$Index]
    }
    return $events
}

function New-FakeHmiObject {
    param([string]$Name, [string]$Kind)

    $entries = @()
    foreach ($propertyName in @('ObjectName', 'Left', 'Top', 'Width', 'Height', 'Enabled', 'GlobalColorScheme', 'Caption', 'AdaptPicture', 'AdaptSize', 'ScrollBars', 'Visible', 'BackColor', 'Fail')) {
        $property = [pscustomobject]@{ Name = $propertyName; DisplayName = "Display $propertyName"; StoredValue = $(if ($propertyName -eq 'ObjectName') { $Name } else { 10 }) }
        $property | Add-Member NoteProperty TransientFailures 0
        $property | Add-Member NoteProperty TransientKind 'cast'
        $property | Add-Member NoteProperty SetAttempts 0
        $property | Add-Member NoteProperty GetCount 0
        $property | Add-Member NoteProperty DriftOnSet $false
        $property | Add-Member ScriptProperty Value { $this.GetCount++; $this.StoredValue } {
            $this.SetAttempts++
            if ($this.TransientFailures -gt 0) {
                $this.TransientFailures--
                if ($this.TransientKind -eq 'busy') {
                    throw (New-Object System.Runtime.InteropServices.COMException('The server is busy.', -2147417846))
                }
                if ($this.TransientKind -eq 'message') {
                    throw 'Specified cast is not valid.'
                }
                throw (New-Object System.InvalidCastException('Specified cast is not valid.'))
            }
            if ($this.Name -eq 'Fail') {
                throw 'Simulated property setter failure.'
            }
            if ($this.Name -eq 'BackColor') {
                throw 'Specified cast is not valid.'
            }
            $this.StoredValue = $(if ($this.DriftOnSet) { 999 } else { $args[0] })
        }
            $property | Add-Member NoteProperty IsDynamicable ($propertyName -ne 'ObjectName')
            $property | Add-Member NoteProperty DynamicStateType 0
            $property | Add-Member NoteProperty CreateMode ''
        $property | Add-Member NoteProperty LastDynamic $null
            $property | Add-Member ScriptMethod CreateDynamic {
                param($Type, $Source)
                $script:DynamicCreations++
                $script:DynamicCalls.Add([pscustomobject]@{ Property = $this.Name; Type = $Type; Source = $Source })
                if ($this.CreateMode -eq 'throw') {
                    throw 'Simulated CreateDynamic failure.'
                }
                if ($this.CreateMode -eq 'null') {
                    return $null
                }
                $this.DynamicStateType = 1
                if ($Type -in @(10, 11)) {
                    $tagTrigger = [pscustomobject]@{ VarName = $(if ($this.CreateMode -eq 'wrongTag') { 'other' } else { $Source }); CycleType = 0 }
                    $this.LastDynamic = $tagTrigger
                    return $tagTrigger
                }
                if ($Type -notin @(21, 22)) {
                    throw "A guessed dynamic creation enum '$Type' was used."
                }
                $trigger = [pscustomobject]@{ Type = 0; CycleType = 0; Name = '' }
                $declaredType = $(if ($Type -eq 21) { 0 } else { 1 })
                $info = [pscustomobject]@{
                    ScriptType = $(if ($this.CreateMode -eq 'wrongType') { 1 - $declaredType } else { $declaredType })
                    StoredSource = ''
                    IsCompiled = $true
                    CompileOk = ($this.CreateMode -ne 'noCompile')
                    Drift = ($this.CreateMode -eq 'driftSource')
                    Trigger = $trigger
                }
                $info | Add-Member ScriptProperty SourceCode { $this.StoredSource } {
                    $script:SourceAssignments++
                    $text = ([string]$args[0]).Replace("`n", "`r`n")
                    $this.StoredSource = "`r`n" + $text + "`r`n" + $(if ($this.Drift) { 'X' } else { '' })
                    $this.IsCompiled = $this.CompileOk
                }
                $info | Add-Member ScriptProperty Compiled { $this.IsCompiled }
                $this.LastDynamic = $info
                return $info
            }
            $entries += $property
    }
    $properties = [pscustomobject]@{ Count = $entries.Count; Entries = $entries }
    $properties | Add-Member ScriptMethod Item {
        param($Key)
        if ($Key -is [int]) {
            return $this.Entries[$Key - 1]
        }
        foreach ($entry in $this.Entries) {
            if ($entry.Name -eq $Key) {
                return $entry
            }
        }
        throw "Unknown fake property '$Key'."
    }
    $object = [pscustomobject]@{ Name = $Name; ObjectName = $entries[0]; Kind = $Kind; Type = $Kind; Events = New-FakeEvents; Properties = $properties; Text = ''; BorderColor = $null; ColorReadbackDrift = $false; DirectTransientFailures = 0 }
    $object | Add-Member ScriptProperty BackColor { $this.Properties.Item('BackColor') } {
        if ($args[0] -isnot [System.Drawing.Color]) {
            throw 'The direct color setter requires System.Drawing.Color.'
        }
        if ($this.DirectTransientFailures -gt 0) {
            $this.DirectTransientFailures--
            throw (New-Object System.InvalidCastException('Specified cast is not valid.'))
        }
        $this.Properties.Item('BackColor').StoredValue = $(if ($this.ColorReadbackDrift) { 123 } else { $args[0].R + 256 * $args[0].G + 65536 * $args[0].B })
    }
    # Direct members, as in the manual's VBA examples. As on the target, the getter returns the property object and the
    # value is read from its Value; the setter writes through to the same stored value.
    foreach ($member in @('Left', 'Top', 'Width', 'Height', 'GlobalColorScheme', 'Caption', 'AdaptPicture', 'AdaptSize', 'ScrollBars', 'Visible')) {
        $object | Add-Member ScriptProperty $member ([scriptblock]::Create("`$this.Properties.Item('$member')")) ([scriptblock]::Create("`$this.Properties.Item('$member').Value = `$args[0]"))
    }
    return $object
}

function Reset-FakeObservations {
    $script:Connections = 0
    $script:ConstantReads = 0
    $script:ActionCreations = 0
    $script:SourceAssignments = 0
    $script:DynamicCreations = 0
    $script:DynamicCalls = New-Object 'System.Collections.Generic.List[object]'
    $script:RequestedConstants = $null
    $script:Released = New-Object 'System.Collections.Generic.List[object]'
}

function Reset-FakeWinCC {
    Reset-FakeObservations
    $script:ConnectionError = $false
    $script:ConstantsError = $false
    $script:FakeConstants = @{
        hmiActionCreationTypeVBScript = 47; hmiActionCreationTypeCScript = 63; hmiActionCreationTypeDirectConnection = 81
        hmiDynamicCreationTypeVariableDirect = 10; hmiDynamicCreationTypeVariableIndirect = 11
        hmiDynamicCreationTypeVBScript = 21; hmiDynamicCreationTypeCScript = 22
        hmiVariableCycleType_2s = 102; hmiVariableCycleType_10s = 110; hmiCycleType_2s = 202
        hmiTriggerTypeStandardCycle = 301; hmiTriggerTypePictureCycle = 302; hmiTriggerTypeWindowCycle = 303
        hmiSourceTypeProperty = 401; hmiDestTypeProperty = 402
    }
    $objects = [pscustomobject]@{ Items = @{}; Calls = New-Object 'System.Collections.Generic.List[string]'; CreateCastFailure = $false }
    $objects | Add-Member ScriptProperty Count { $this.Items.Count }
    $objects | Add-Member ScriptMethod AddHMIObject {
        param($Name, $Kind)
        $this.Calls.Add("create:$Name")
        if ($this.CreateCastFailure) {
            throw (New-Object System.InvalidCastException('Specified cast is not valid.'))
        }
        if ($this.Items.ContainsKey($Name)) {
            throw "Object '$Name' already exists."
        }
        $item = New-FakeHmiObject $Name $Kind
        $this.Items[$Name] = $item
        return $item
    }
    $objects | Add-Member ScriptMethod AddActiveXControl {
        param($Name, $Kind)
        $item = $this.AddHMIObject($Name, $Kind)
        $this.Calls[$this.Calls.Count - 1] = "activex:$Name"
        return $item
    }
    $objects | Add-Member ScriptMethod Item {
        param($Name)
        if ($Name -is [int]) {
            if ($Name -lt 1 -or $Name -gt $this.Items.Count) {
                throw "Invalid fake object index '$Name'."
            }
            return @($this.Items.Values)[$Name - 1]
        }
        $this.Calls.Add("lookup:$Name")
        if (-not $this.Items.ContainsKey($Name)) {
            throw "Object '$Name' was not found."
        }
        return $this.Items[$Name]
    }
    $doc = [pscustomobject]@{ HMIObjects = $objects }
    $doc | Add-Member NoteProperty Name 'Process.pdl'
    $doc | Add-Member NoteProperty Path ''
    $doc | Add-Member NoteProperty Width 1024
    $doc | Add-Member NoteProperty Height 768
    $doc | Add-Member NoteProperty Modified $true
    $doc | Add-Member NoteProperty Fault ''
    $doc | Add-Member NoteProperty SaveCalls 0
    $doc | Add-Member NoteProperty SaveAsCalls (New-Object 'System.Collections.Generic.List[string]')
    $doc | Add-Member ScriptMethod Save {
        $this.SaveCalls++
        if ($this.Fault -eq 'saveThrows') {
            throw 'Simulated Save failure.'
        }
        # Path is either the folder or, as observed on V8.0 Upd9 for a saved picture, the full file path.
        $file = $(if (Test-Path -LiteralPath $this.Path -PathType Leaf) { $this.Path } else { Join-Path $this.Path $this.Name })
        if ($this.Fault -ne 'unchanged') {
            Set-Content -LiteralPath $file -Value ('saved ' + $this.SaveCalls + ' ' + [guid]::NewGuid().ToString())
            $item = Get-Item -LiteralPath $file
            $item.LastWriteTimeUtc = $item.LastWriteTimeUtc.AddSeconds(5)
        }
        $this.Modified = ($this.Fault -eq 'stillModified')
        if ($this.Fault -eq 'throwsAfterWrite') {
            throw 'Simulated E_FAIL after the file was written.'
        }
    }
    $doc | Add-Member ScriptMethod SaveAs {
        param($FileName)
        $this.SaveAsCalls.Add([string]$FileName)
        if ($this.Fault -eq 'saveAsThrows') {
            throw 'Simulated SaveAs failure.'
        }
        if ($this.Fault -eq 'emptyFile') {
            Set-Content -LiteralPath $FileName -Value $null -NoNewline
        }
        elseif ($this.Fault -ne 'noFile') {
            Set-Content -LiteralPath $FileName -Value ('saved as ' + [guid]::NewGuid().ToString())
            $item = Get-Item -LiteralPath $FileName
            $item.LastWriteTimeUtc = $item.LastWriteTimeUtc.AddSeconds(5)
        }
        if ($this.Fault -ne 'noRename') {
            # As observed on V8.0 Upd9: after SaveAs Document.Name is the name relative to GraCS (NewGR\NewPdl2.Pdl).
            $marker = '\GraCS\'
            $at = $FileName.LastIndexOf($marker, [StringComparison]::OrdinalIgnoreCase)
            $this.Name = $(if ($at -ge 0 -and $this.Fault -ne 'bareName') { $FileName.Substring($at + $marker.Length) } else { Split-Path -Path $FileName -Leaf })
            $this.Path = $FileName
        }
        $this.Modified = ($this.Fault -eq 'stillModified')
        if ($this.Fault -eq 'throwsAfterWrite') {
            throw 'Simulated E_FAIL after the file was written.'
        }
    }
    $documents = [pscustomobject]@{ AddCount = 0; Document = $doc; List = @($doc) }
    # The executor resolves a named picture through this listing (1-based), not through ActiveDocument.
    $documents | Add-Member ScriptProperty Count { @($this.List).Count }
    $documents | Add-Member ScriptMethod Item {
        param($Index)
        if ($Index -isnot [int] -or $Index -lt 1 -or $Index -gt @($this.List).Count) {
            throw "Invalid fake document index '$Index'."
        }
        return @($this.List)[$Index - 1]
    }
    $documents | Add-Member ScriptMethod Add {
        param($Mode)
        if ($Mode -ne 1) {
            throw 'Unexpected Documents.Add argument.'
        }
        $this.AddCount++
        return $this.Document
    }
    $script:FakeApp = [pscustomobject]@{ ActiveDocument = $doc; Documents = $documents; ApplicationDataPath = '' }
}

function Get-WinCCGrafexeApplication {
    $script:Connections++
    if ($script:ConnectionError) {
        throw 'Simulated connection failure.'
    }
    return $script:FakeApp
}

function Get-WinCCGrafexeConstants {
    param([object]$Application, [string[]]$Names)

    $script:ConstantReads++
    $script:RequestedConstants = $Names
    if (-not [object]::ReferenceEquals($Application, $script:FakeApp)) {
        throw 'Enums must be read from the captured application.'
    }
    if ($script:ConstantsError) {
        throw 'Simulated type-library lookup failure.'
    }
    if ($null -eq $Names) {
        return $script:FakeConstants
    }
    $subset = @{}
    foreach ($name in $Names) {
        if ($script:FakeConstants.ContainsKey($name)) {
            $subset[$name] = $script:FakeConstants[$name]
        }
    }
    return $subset
}

function Remove-WinCCComReference {
    param([object]$Value)

    if ($null -ne $Value) {
        $script:Released.Add($Value)
    }
}

function Invoke-OfflineExecutor {
    param([hashtable]$Parameters)

    $output = New-Object 'System.Collections.Generic.List[object]'
    $failure = $null
    try {
        & $executor @Parameters | ForEach-Object { $output.Add($_) }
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

function Assert-ConnectionCleanup {
    Assert-Equal $script:Connections 1 'The batch must connect exactly once'
    foreach ($reference in @($script:FakeApp.ActiveDocument.HMIObjects, $script:FakeApp.ActiveDocument, $script:FakeApp)) {
        $count = @($script:Released | Where-Object { [object]::ReferenceEquals($_, $reference) }).Count
        Assert-Equal $count 1 'A session reference must be released exactly once'
    }
}

$batch = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[{"action":"create","name":"circle","objectType":"HMICircle","properties":{"Height":250,"Enabled":true}},{"action":"create","name":"alarm","activeXProgId":"CCAxAlarmControl.AxAlarmControl.1"},{"action":"update","name":"existing","properties":{"Height":300}}]}'

Reset-FakeWinCC
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ValidateOnly = $true }
Assert-Equal $outcome.Error $null 'A valid manifest must validate'
Assert-Equal $outcome.Report.OperationCount 3 'Validation must include all operations'
Assert-Equal $outcome.Report.Status 'Validated' 'Validation must be structure-only'
Assert-Equal $script:Connections 0 'Validation must not connect'

foreach ($invalid in @(
    ('[' + $batch + ']'),
    '[]',
    '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[]}',
    '{"schemaVersion":1,"picture":{"mode":"active"},"operations":[{"action":"create","name":"circle","objectType":"HMICircle"}]}',
    $batch.Replace('"name":"existing"', '"name":"circle"'),
    $batch.Replace('"Height":250', '"Height":0'),
    $batch.Replace('"Height":250', '"Height":2.5'),
    $batch.Replace('"Enabled":true', '"Enabled":{}'),
    $batch.Replace('"schemaVersion":1', '"schemaVersion":"1"'),
    $batch.Replace('"mode":"active"', '"mode":"new"'),
    $batch.Replace('"Height":300', ''),
    $batch.Replace('"action":"update"', '"action":"delete"'),
    $batch.Replace('"objectType":"HMICircle"', '"objectType":"HMICircle","activeXProgId":"Other.Control"'),
    $batch.Replace('"objectType":"HMICircle"', '"objectTyp":"HMICircle"'),
    $batch.Replace('"objectType":"HMICircle"', '"objectType":"HMICircle","borderColorRgb":[1,2,300]')
)) {
    Reset-FakeWinCC
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $invalid; ValidateOnly = $true }
    if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
        throw "An invalid manifest was accepted: $invalid"
    }
    Assert-Equal $script:Connections 0 'Invalid manifests must fail before connecting'
}

Reset-FakeWinCC
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; WhatIf = $true }
Assert-Equal $outcome.Error $null 'WhatIf must not require active-picture confirmation'
Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf must not execute'
Assert-Equal $script:Connections 0 'WhatIf must not connect'

Reset-FakeWinCC
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Other.pdl' }
if ($outcome.Error -notlike '*Name the open picture with -ConfirmedPictureName*') {
    throw 'A mismatched picture confirmation must be rejected.'
}
Assert-Equal $script:Connections 0 'Picture confirmation must precede connection'

Reset-FakeWinCC
$script:FakeApp.ActiveDocument.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMICircle'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Error $null 'The complete batch must succeed'
Assert-Equal $outcome.Report.Succeeded 3 'All operations must succeed'
Assert-Equal ($script:FakeApp.ActiveDocument.HMIObjects.Calls -join ',') 'create:circle,activex:alarm,lookup:existing' 'Operations must execute in manifest order'
Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'].Properties.Item('Height').Value 300 'Updates must change the requested property'
Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'].Properties.Item('Width').Value 10 'Updates must preserve unspecified properties'

# The target picture is resolved through the Documents listing, not through ActiveDocument (manual p. 2668: the active
# picture is the one with the input focus, and the focus can move when another editor accesses a picture).
function Initialize-TwoPictures {
    Reset-FakeWinCC
    $focused = $script:FakeApp.ActiveDocument
    $focused.Name = 'Focused.pdl'
    Reset-FakeWinCC
    $target = $script:FakeApp.ActiveDocument
    $script:FakeApp.ActiveDocument = $focused
    $script:FakeApp.Documents.List = @($focused, $target)
    $target.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMICircle'
    $focused.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMICircle'
    return [pscustomobject]@{ Focused = $focused; Target = $target }
}
function Assert-Released {
    param([object]$Reference, [int]$Times, [string]$Message)

    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $Reference) }).Count $Times $Message
}

function Test-TargetResolutionThroughDocuments {
$pictures = Initialize-TwoPictures
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Error $null 'A named picture must be edited although another picture has the focus'
Assert-Equal $outcome.Report.TargetConfirmation 'DocumentsListing' 'The report says how the target was found'
Assert-Equal ($pictures.Target.HMIObjects.Calls -join ',') 'create:circle,activex:alarm,lookup:existing' 'The named picture receives the operations'
Assert-Equal $pictures.Focused.HMIObjects.Calls.Count 0 'The picture with the focus must not be touched'
Assert-Released $pictures.Target 1 'The named picture is released exactly once'
Assert-Released $pictures.Focused 1 'The skipped picture reference is released'
Assert-Released $script:FakeApp.Documents 1 'The Documents listing is released'
Assert-Released $script:FakeApp 1 'The application is released'

$pictures = Initialize-TwoPictures
$pictures.Target.Name = 'Process'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Error $null 'An unsaved picture (no extension in Document.Name) must match its .pdl name'
Assert-Equal $pictures.Focused.HMIObjects.Calls.Count 0 'The picture with the focus must not be touched (unsaved name)'

$pictures = Initialize-TwoPictures
$pictures.Target.Name = 'Other.pdl'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'A picture that is not open must fail, not fall back to the focused one'
Assert-Like $outcome.Report.Error '*No open picture is named*Focused.pdl, Other.pdl*' 'The failure lists the open pictures'
Assert-Equal $pictures.Focused.HMIObjects.Calls.Count 0 'Nothing is changed in the focused picture'
Assert-Equal $pictures.Target.HMIObjects.Calls.Count 0 'Nothing is changed in any picture'
Assert-Released $pictures.Focused 1 'Every listed picture reference is released on failure'
Assert-Released $pictures.Target 1 'Every listed picture reference is released on failure (target)'
Assert-Released $script:FakeApp.Documents 1 'The Documents listing is released on failure'

$pictures = Initialize-TwoPictures
$twin = $pictures.Target
$script:FakeApp.Documents.List = @($pictures.Focused, $pictures.Target, $twin)
$twin.Path = 'D:\Other\GraCS\Process.pdl'
$duplicate = [pscustomobject]@{ HMIObjects = $twin.HMIObjects; Name = 'Process.pdl'; Path = 'E:\Else\GraCS\Process.pdl' }
$script:FakeApp.Documents.List = @($pictures.Focused, $pictures.Target, $duplicate)
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'Two pictures with the same name must be refused'
Assert-Like $outcome.Report.Error '*More than one open picture is named*D:\Other\GraCS\Process.pdl*E:\Else\GraCS\Process.pdl*' 'The failure lists both paths'
Assert-Equal $pictures.Target.HMIObjects.Calls.Count 0 'Nothing is changed when the name is ambiguous'
Assert-Released $pictures.Target 1 'The first match is released when the name is ambiguous'
Assert-Released $duplicate 1 'The second match is released when the name is ambiguous'

# -InspectPicture lists the named picture's objects, whichever picture has the focus.
$pictures = Initialize-TwoPictures
$pictures.Focused.HMIObjects.Items['focusedOnly'] = New-FakeHmiObject 'focusedOnly' 'HMICircle'
$outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Report.Status 'Inspected' 'Inspection of a named picture must succeed'
Assert-Equal (@($outcome.Report.Objects | ForEach-Object { $_.Name }) -join ',') 'existing' 'Only the named picture is inspected'
Assert-Equal $outcome.Report.TargetConfirmation 'DocumentsListing' 'Inspection reports how the target was found'
$outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Missing.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'Inspection of a picture that is not open must fail'
Assert-Like $outcome.Report.Error '*No open picture is named*' 'Inspection names the open pictures'

# The legacy single-object flags carry no picture name and keep using the active picture.
$pictures = Initialize-TwoPictures
$script:FakeApp.ActiveDocument = $pictures.Target
$output = & $executor -Name 'existing' -Existing -Height 77
Assert-Equal $pictures.Target.HMIObjects.Items['existing'].Properties.Item('Height').Value 77 'Legacy flags still edit the active picture'
Assert-Equal $pictures.Focused.HMIObjects.Calls.Count 0 'Legacy flags do not touch other pictures'

    # V8: the same picture name can exist in several folders under GraCS, and the editor names a picture
    # "folder\Name.Pdl". The real case: Electronics\Start.Pdl, Electronics\Framework\Start.Pdl and Start.Pdl. A request must
    # reach exactly the named one and never fall back to another folder's picture. Both forms Document.Name may take are
    # covered: the folder in Name, or Name = file name with the folder only in Path.
    foreach ($form in @('NameCarriesFolder', 'BareNameWithPath')) {
        $relativeNames = @('Electronics\Start.Pdl', 'Electronics\Framework\Start.Pdl', 'Start.Pdl')
        $makeFolderPictures = {
            $docs = @()
            foreach ($relative in $relativeNames) {
                Reset-FakeWinCC
                $d = $script:FakeApp.ActiveDocument
                $d.Name = $(if ($form -eq 'NameCarriesFolder') { $relative } else { Split-Path $relative -Leaf })
                $d.Path = 'C:\P\GraCS\' + $relative
                $d.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMICircle'
                $docs += $d
            }
            $script:FakeApp.ActiveDocument = $docs[0]
            $script:FakeApp.Documents.List = $docs
            return , $docs
        }
        $named = { param($relative) $batch.Replace('"name":"Process.pdl"', '"name":"' + $relative.Replace('\', '\\') + '"') }

        for ($pick = 0; $pick -lt 3; $pick++) {
            $docs = & $makeFolderPictures
            $outcome = Invoke-OfflineExecutor @{ ManifestJson = (& $named $relativeNames[$pick]); ConfirmedPictureName = $relativeNames[$pick] }
            Assert-Equal $outcome.Error $null "A picture is reached by its folder-qualified name ($form): $($relativeNames[$pick])"
            for ($other = 0; $other -lt 3; $other++) {
                $expected = $(if ($other -eq $pick) { 3 } else { 0 })
                Assert-Equal $docs[$other].HMIObjects.Calls.Count $expected "Only the named picture is changed ($form): asked $($relativeNames[$pick]), picture $($relativeNames[$other])"
            }
        }

        # Only a subfolder picture is open: a bare name or another folder must not fall back to it.
        foreach ($request in @(@('Start.Pdl', 1), @('Electronics\Start.Pdl', 1), @('Electronics\Framework\Start.Pdl', 0), @('Framework\Start.Pdl', 1))) {
            $docs = & $makeFolderPictures
            $onlyOne = $docs[$request[1]]
            $script:FakeApp.Documents.List = @($onlyOne)
            $outcome = Invoke-OfflineExecutor @{ ManifestJson = (& $named $request[0]); ConfirmedPictureName = $request[0] }
            Assert-Equal $outcome.Report.Status 'Failed' "A picture of another folder is never used instead ($form): asked $($request[0]), open $($relativeNames[$request[1]])"
            Assert-Like $outcome.Report.Error '*No open picture is named*' "The failure names the open pictures ($form): asked $($request[0])"
            Assert-Equal $onlyOne.HMIObjects.Calls.Count 0 "Nothing is changed in the picture of the other folder ($form): asked $($request[0])"
        }

        # Inspection follows the same rule.
        $docs = & $makeFolderPictures
        $docs[1].HMIObjects.Items['onlyInFramework'] = New-FakeHmiObject 'onlyInFramework' 'HMICircle'
        $outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Electronics\Framework\Start.Pdl' }
        Assert-Equal (@($outcome.Report.Objects | ForEach-Object { $_.Name }) -join ',') 'existing,onlyInFramework' "Inspection reads the named folder's picture ($form)"
        $outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Electronics\Start.Pdl' }
        Assert-Equal (@($outcome.Report.Objects | ForEach-Object { $_.Name }) -join ',') 'existing' "Inspection of the other folder's picture does not see it ($form)"
    }
}
Assert-Equal ($script:FakeApp.ActiveDocument.HMIObjects.Items['circle'].Properties.Item('Enabled').Value -is [bool]) $true 'JSON Booleans must retain their type'
Assert-Equal $outcome.Report.Saved $false 'The batch must never claim persistence'
Assert-ConnectionCleanup
Test-TargetResolutionThroughDocuments

foreach ($color in @(0, 5276180, 16777215)) {
    Reset-FakeWinCC
    $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMIRectangle'
    $colorBatch = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[{"action":"update","name":"existing","properties":{"GlobalColorScheme":false,"BackColor":' + $color + '}}]}'
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $colorBatch; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Error $null 'RGB colors must use the typed direct setter'
    Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'].Properties.Item('BackColor').Value $color 'RGB channel layout must survive readback'
    Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'].Properties.Item('GlobalColorScheme').Value $false 'Global colors must be disabled'
    Assert-Equal ($outcome.Report.Results[0].AppliedProperties -join ',') 'GlobalColorScheme,BackColor' 'Color updates must preserve property order'
    Assert-ConnectionCleanup
}

Reset-FakeWinCC
$script:FakeApp.ActiveDocument.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMIRectangle'
$script:FakeApp.ActiveDocument.HMIObjects.Items['existing'].ColorReadbackDrift = $true
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $colorBatch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'A color readback mismatch must fail explicitly'
Assert-Equal ($outcome.Report.Results[0].AppliedProperties -join ',') 'GlobalColorScheme,BackColor' 'A readback failure must retain completed setters'
Assert-ConnectionCleanup

foreach ($invalidColor in @('-1', '16777216', '1.5', 'true', '"black"')) {
    Reset-FakeWinCC
    $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMIRectangle'
    $invalidColorBatch = $colorBatch.Replace('16777215', $invalidColor)
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $invalidColorBatch; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Status 'Failed' 'Invalid RGB values must fail explicitly'
    Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'].Properties.Item('BackColor').Value 10 'Invalid colors must not reach the setter'
    Assert-ConnectionCleanup
}

Reset-FakeWinCC
$partial = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[{"action":"create","name":"partial","objectType":"HMICircle","properties":{"Height":250,"Fail":1}},{"action":"create","name":"later","objectType":"HMICircle"}]}'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $partial; ConfirmedPictureName = 'Process.pdl' }
if ($outcome.Error -notlike '*WinCC batch failed*') {
    throw 'A failed operation must throw after producing its JSON report.'
}
Assert-Equal $outcome.Report.Results[0].Status 'Failed' 'The failed object must be identified'
Assert-Equal $outcome.Report.Results[0].Created $true 'A created object must remain marked after a setter failure'
Assert-Equal ($outcome.Report.Results[0].AppliedProperties -join ',') 'Height' 'Previously applied properties must be reported'
Assert-Equal $outcome.Report.Results[1].Status 'NotRun' 'Later operations must not run after failure'
Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items.ContainsKey('later') $false 'The batch must stop on the first error'
Assert-ConnectionCleanup

Reset-FakeWinCC
$newPicture = '{"schemaVersion":1,"picture":{"mode":"new"},"operations":[{"action":"create","name":"first","objectType":"HMICircle"},{"action":"create","name":"second","objectType":"HMIButton","text":"Start"}]}'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $newPicture }
Assert-Equal $outcome.Error $null 'A new-picture batch must succeed'
Assert-Equal $script:FakeApp.Documents.AddCount 1 'A batch must create only one picture'
Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['second'].Text 'Start' 'Button text must use the existing direct setter'
Assert-Equal $outcome.Report.NewPictureCreated $true 'New-picture creation must be reported'
Assert-Equal $outcome.Report.PictureName 'Process.pdl' 'New-picture batch must populate PictureName from created Document.Name'
$documentCollectionReleases = @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeApp.Documents) }).Count
Assert-Equal $documentCollectionReleases 1 'The new-picture document collection must also be released'
Assert-ConnectionCleanup

# Picture canvas Width and Height support (Schema 1)
Reset-FakeWinCC
$resizeOnly = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl","width":1920,"height":1080},"operations":[]}'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $resizeOnly; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Error $null 'A resize-only Schema 1 batch with empty operations must succeed'
Assert-Equal $outcome.Report.PictureWidth 1920 'Report must record PictureWidth'
Assert-Equal $outcome.Report.PictureHeight 1080 'Report must record PictureHeight'
Assert-Equal $script:FakeApp.ActiveDocument.Width 1920 'Fake Document.Width must be updated to 1920'
Assert-Equal $script:FakeApp.ActiveDocument.Height 1080 'Fake Document.Height must be updated to 1080'
Assert-ConnectionCleanup

$badDim = '{"schemaVersion":1,"picture":{"mode":"new","width":10001},"operations":[]}'
$badDimOutcome = Invoke-OfflineExecutor @{ ManifestJson = $badDim; ValidateOnly = $true }
if ($null -eq $badDimOutcome.Error) {
    throw 'picture.width above 10000 pixels must be rejected.'
}

# Static canvas bounds validation: objects must fit inside picture.width x picture.height when specified
$fitExact = '{"schemaVersion":1,"picture":{"mode":"new","width":1920,"height":1080},"operations":[{"action":"create","name":"botom_win","objectType":"HMIPictureWindow","properties":{"Left":0,"Top":1020,"Width":1920,"Height":60}}]}'
$fitOutcome = Invoke-OfflineExecutor @{ ManifestJson = $fitExact; ValidateOnly = $true }
Assert-Equal $fitOutcome.Error $null 'Object fitting exactly within picture.width x picture.height must validate'

foreach ($badBounds in @(
    '{"schemaVersion":1,"picture":{"mode":"new","width":1920,"height":1080},"operations":[{"action":"create","name":"o1","objectType":"HMIRectangle","properties":{"Left":1800,"Top":0,"Width":200,"Height":50}}]}',
    '{"schemaVersion":1,"picture":{"mode":"new","width":1920,"height":1080},"operations":[{"action":"create","name":"o2","objectType":"HMIRectangle","properties":{"Left":0,"Top":1050,"Width":100,"Height":50}}]}',
    '{"schemaVersion":1,"picture":{"mode":"new","width":1920,"height":1080},"operations":[{"action":"create","name":"o3","objectType":"HMIRectangle","properties":{"Left":-10,"Top":0,"Width":100,"Height":50}}]}'
)) {
    $bo = Invoke-OfflineExecutor @{ ManifestJson = $badBounds; ValidateOnly = $true }
    if ($null -eq $bo.Error) {
        throw "Out-of-bounds object must be rejected by static canvas validation: $badBounds"
    }
}

Reset-FakeWinCC
Set-StrictMode -Version 2.0
try {
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $newPicture; ValidateOnly = $true }
    Assert-Equal $outcome.Error $null 'Optional fields must work with caller strict mode enabled'
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $newPicture }
    Assert-Equal $outcome.Error $null 'Execution must work with caller strict mode enabled'
    Assert-ConnectionCleanup
}
finally {
    Set-StrictMode -Off
}

Reset-FakeWinCC
$script:ConnectionError = $true
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $batch; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'Connection errors must produce a failed report'
Assert-Equal $outcome.Report.Connected $false 'Connection errors must not claim a connection'
Assert-Equal $outcome.Report.NotRun 3 'Connection errors must leave all operations unexecuted'

Reset-FakeWinCC
$outcome = Invoke-OfflineExecutor @{ Name = 'single'; ObjectType = 'HMICircle'; Height = 250 }
Assert-Equal $outcome.Error $null 'The legacy create interface must still work'
Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['single'].Properties.Item('Height').Value 250 'The legacy geometry parameter must still work'
$outcome = Invoke-OfflineExecutor @{ Name = 'single'; Existing = $true; PropertiesJson = '{"Height":275}' }
Assert-Equal $outcome.Error $null 'The legacy update interface must still work'
Assert-Equal $script:FakeApp.ActiveDocument.HMIObjects.Items['single'].Properties.Item('Height').Value 275 'The legacy update must apply JSON values'
$outcome = Invoke-OfflineExecutor @{ Name = 'single'; ListProperties = $true }
Assert-Equal $outcome.Error $null 'The legacy property listing must still work'
Assert-Equal $outcome.Output.Count 14 'Property listing must include identity, color, and window boolean properties'

# ---- Transient property-set failures: bounded retry ----
function New-RetryFixture {
    Reset-FakeWinCC
    $script:FakeApp.ActiveDocument.HMIObjects.Items['existing'] = New-FakeHmiObject 'existing' 'HMIRectangle'
    return $script:FakeApp.ActiveDocument.HMIObjects.Items['existing']
}
function Invoke-RetryBatch {
    param([string]$Properties)

    $json = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[{"action":"update","name":"existing","properties":' + $Properties + '}]}'
    return Invoke-OfflineExecutor @{ ManifestJson = $json; ConfirmedPictureName = 'Process.pdl' }
}

foreach ($kind in @('cast', 'message', 'busy')) {
    # Enabled has no direct member, so it goes through Properties.Item(name).Value with a fresh object per attempt.
    $fixture = New-RetryFixture
    $enabled = $fixture.Properties.Item('Enabled')
    $enabled.TransientFailures = 2
    $enabled.TransientKind = $kind
    $outcome = Invoke-RetryBatch '{"Enabled":true}'
    Assert-Equal $outcome.Error $null "Two transient failures must be retried and succeed: $kind"
    Assert-Equal $enabled.Value $true "The value must be written after the retries: $kind"
    Assert-Equal $enabled.SetAttempts 3 "Two failures and one success: $kind"
    Assert-Equal @($outcome.Report.Results[0].Retries).Count 2 "Every retry must be reported: $kind"
    Assert-Equal $outcome.Report.RetryCount 2 "The report must total the retries: $kind"
    Assert-Equal $outcome.Report.Results[0].Retries[0].Property 'Enabled' "The retried property is named: $kind"
    Assert-Equal $outcome.Report.Results[0].Retries[0].Attempt 1 "Attempts are numbered: $kind"
    $expectedType = $(if ($kind -eq 'busy') { 'System.Runtime.InteropServices.COMException' } elseif ($kind -eq 'cast') { 'System.InvalidCastException' } else { $null })
    if ($expectedType) { Assert-Equal $outcome.Report.Results[0].Retries[0].ExceptionType $expectedType "The exception type must be reported: $kind" }
    if ($kind -eq 'busy') { Assert-Equal $outcome.Report.Results[0].Retries[0].HResult '0x8001010A' 'The HRESULT must be reported' }
    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $enabled) }).Count 3 "Each attempt must use and release a fresh property object: $kind"
    Assert-ConnectionCleanup
}

# Left, Top, Width, Height and GlobalColorScheme are set as direct members, like the VBA examples.
$fixture = New-RetryFixture
$height = $fixture.Properties.Item('Height')
$height.TransientFailures = 2
$outcome = Invoke-RetryBatch '{"Left":5,"Top":6,"Width":7,"Height":300,"GlobalColorScheme":false,"Caption":true,"AdaptPicture":false,"AdaptSize":false,"ScrollBars":true,"Visible":true}'
Assert-Equal $outcome.Error $null 'Direct members must be set, with retries'
Assert-Equal "$($fixture.Properties.Item('Left').Value),$($fixture.Properties.Item('Top').Value),$($fixture.Properties.Item('Width').Value),$($fixture.Properties.Item('Height').Value),$($fixture.Properties.Item('GlobalColorScheme').Value),$($fixture.Properties.Item('Caption').Value),$($fixture.Properties.Item('AdaptPicture').Value),$($fixture.Properties.Item('AdaptSize').Value),$($fixture.Properties.Item('ScrollBars').Value),$($fixture.Properties.Item('Visible').Value)" '5,6,7,300,False,True,False,False,True,True' 'All direct members must reach the object'
Assert-Equal $height.SetAttempts 3 'A transient failure of a direct member is retried'
Assert-Equal (($outcome.Report.Results[0].Retries | ForEach-Object { $_.Property }) -join ',') 'Height,Height' 'The retried direct member is named'
Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $height) }).Count 1 'A direct member acquires and releases a property object only for the readback of the successful attempt'

$fixture = New-RetryFixture
$height = $fixture.Properties.Item('Height')
$height.TransientFailures = 99
$outcome = Invoke-RetryBatch '{"Height":300}'
Assert-Equal $outcome.Report.Status 'Failed' 'Retries must be bounded'
Assert-Equal $height.SetAttempts 6 'One attempt plus five retries'
Assert-Equal @($outcome.Report.Results[0].Retries).Count 5 'The five retries are reported'
Assert-Like $outcome.Report.Results[0].Error '*still failing after 6 attempts*' 'Exhausted retries must say so'
Assert-Equal $outcome.Report.Results[0].ErrorType 'System.InvalidCastException' 'The exception type of the final failure must be reported'
Assert-Equal @($outcome.Report.Results[0].AppliedProperties).Count 0 'A property that never succeeded is not applied'
Assert-ConnectionCleanup

$fixture = New-RetryFixture
$outcome = Invoke-RetryBatch '{"Fail":1}'
Assert-Equal $outcome.Report.Status 'Failed' 'A non-transient failure must fail'
Assert-Equal $fixture.Properties.Item('Fail').SetAttempts 1 'A non-transient failure must not be retried'
Assert-Equal @($outcome.Report.Results[0].Retries).Count 0 'No retry is reported for a non-transient failure'
Assert-Like $outcome.Report.Results[0].Error '*Simulated property setter failure*' 'The original error must stay visible'

$fixture = New-RetryFixture
$fixture.Properties.Item('GlobalColorScheme').TransientFailures = 1
$fixture.DirectTransientFailures = 1
$outcome = Invoke-RetryBatch '{"GlobalColorScheme":false,"BackColor":156772}'
Assert-Equal $outcome.Error $null 'Transient failures of the property setter and of the direct color setter must be retried'
Assert-Equal $fixture.Properties.Item('GlobalColorScheme').Value $false 'GlobalColorScheme must end up false'
Assert-Equal $fixture.Properties.Item('BackColor').Value 156772 'BackColor must end up as the requested RGB'
Assert-Equal (($outcome.Report.Results[0].Retries | ForEach-Object { $_.Property }) -join ',') 'GlobalColorScheme,BackColor' 'Both retried properties are named'
Assert-Equal ($outcome.Report.Results[0].AppliedProperties -join ',') 'GlobalColorScheme,BackColor' 'Retries must not duplicate applied properties'

# Every typed property is read back: a write that was accepted but did not land must fail, and is not retried.
foreach ($member in @('Left', 'Top', 'Width', 'Height', 'GlobalColorScheme')) {
    $fixture = New-RetryFixture
    $entry = $fixture.Properties.Item($member)
    $reads = $entry.GetCount
    $value = $(if ($member -eq 'GlobalColorScheme') { 'false' } else { '7' })
    $outcome = Invoke-RetryBatch ('{"' + $member + '":' + $value + '}')
    Assert-Equal $outcome.Error $null "A correct write must pass its readback: $member"
    if ($entry.GetCount -le $reads) { throw "The $member readback must read the value back." }

    $fixture = New-RetryFixture
    $entry = $fixture.Properties.Item($member)
    $entry.DriftOnSet = $true
    $outcome = Invoke-RetryBatch ('{"' + $member + '":' + $value + '}')
    Assert-Equal $outcome.Report.Status 'Failed' "A readback mismatch must fail: $member"
    Assert-Like $outcome.Report.Results[0].Error '*readback does not match*' "The mismatch must be named: $member"
    Assert-Equal ($outcome.Report.Results[0].AppliedProperties -join ',') $member "The written property stays listed: $member"
    Assert-Equal @($outcome.Report.Results[0].Retries).Count 0 "A readback mismatch is not transient and must not be retried: $member"
    Assert-Equal $entry.SetAttempts 1 "A readback mismatch must not repeat the write: $member"
}

# A create that failed is never retried: the object may already exist.
Reset-FakeWinCC
$script:FakeApp.ActiveDocument.HMIObjects.CreateCastFailure = $true
$createJson = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[{"action":"create","name":"fresh","objectType":"HMIRectangle","properties":{"Height":50}}]}'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $createJson; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'A failed creation must fail the batch'
Assert-Equal ($script:FakeApp.ActiveDocument.HMIObjects.Calls -join ',') 'create:fresh' 'Object creation must never be retried'
Assert-Equal @($outcome.Report.Results[0].Retries).Count 0 'No retry is reported for a creation'

# A retried property inside a create keeps the object: the retry sets the property again, never creates it again.
Reset-FakeWinCC
$script:FakeApp.ActiveDocument.HMIObjects.Items['placeholder'] = New-FakeHmiObject 'placeholder' 'HMIRectangle'
$createWithProperty = '{"schemaVersion":1,"picture":{"mode":"active","name":"Process.pdl"},"operations":[{"action":"create","name":"fresh","objectType":"HMIRectangle","properties":{"Height":50}}]}'
$outcome = Invoke-OfflineExecutor @{ ManifestJson = $createWithProperty; ConfirmedPictureName = 'Process.pdl' }
Assert-Equal $outcome.Error $null 'A plain create must still work'
Assert-Equal @($script:FakeApp.ActiveDocument.HMIObjects.Calls | Where-Object { $_ -like 'create:*' }).Count 1 'Exactly one creation call'

function New-EventManifest {
    param([object[]]$Operations)

    return ([pscustomobject]@{
        schemaVersion = 2
        picture = [pscustomobject]@{ mode = 'active'; name = 'Process.pdl' }
        operations = $Operations
    } | ConvertTo-Json -Depth 10 -Compress)
}

function New-EventOperation {
    param([string]$Name = 'rectA', [string]$Language = 'VBS')

    return [pscustomobject]@{
        action = 'setEvent'
        name = $Name
        expectedType = 'HMIRectangle'
        event = 'mouseClick'
        language = $Language
        sourceCode = $(if ($Language -eq 'VBS') { 'HMIRuntime.Tags("' + $Name + '").Write 1' } else { 'if (!SetTagBit("' + $Name + '", 1)) { printf("write failed\r\n"); }' })
        tagDependencies = @($Name)
        existingActionPolicy = 'preserve'
    }
}

function Initialize-EventObjects {
    Reset-FakeWinCC
    foreach ($name in @('rectA', 'rectB')) {
        $script:FakeApp.ActiveDocument.HMIObjects.Items[$name] = New-FakeHmiObject $name 'HMIRectangle'
    }
}

function Save-OfflinePreflight {
    param([string]$Json)

    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $Json; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Error $null 'A preview used for execution must pass preflight'
    Assert-Equal $outcome.Report.Status 'Preflighted' 'The approved artifact must come from read-only preflight'
    Assert-Equal $script:ActionCreations 0 'Preflight must not call AddAction'
    Assert-Equal $script:SourceAssignments 0 'Preflight must not set source'
    $path = Join-Path $script:FixtureDirectory (([guid]::NewGuid().ToString()) + '.json')
    $outcome.Report | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $path -Encoding UTF8
    Reset-FakeObservations
    return $path
}

function Assert-NoEventMutations {
    Assert-Equal $script:ActionCreations 0 'No event actions may be added'
    Assert-Equal $script:SourceAssignments 0 'No event source may be assigned'
}

$script:FixtureDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('wincc-grafexe-tests-' + [guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory -Path $script:FixtureDirectory)
try {
    $vbsOperation = New-EventOperation 'rectA' 'VBS'
    $cOperation = New-EventOperation 'rectB' 'C'
    $eventBatch = New-EventManifest @($vbsOperation, $cOperation)
    $singleEvent = New-EventManifest @($vbsOperation)

    Initialize-EventObjects
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ValidateOnly = $true }
    Assert-Equal $outcome.Error $null 'VBS and C event bodies must validate offline'
    Assert-Equal $outcome.Report.Results.Count 2 'Both complete body previews must be returned'
    Assert-Equal $outcome.Report.Results[0].SourceCode $vbsOperation.sourceCode 'VBS submission preview must preserve the exact requested body'
    Assert-Equal $outcome.Report.Results[1].SourceCode $cOperation.sourceCode 'C submission preview must preserve the exact requested body'
    Assert-Equal $outcome.Report.Results[0].ExpectedReadbackSourceCode ($vbsOperation.sourceCode + "`n") 'VBS preview must disclose the exact editor terminal newline'
    Assert-Equal $outcome.Report.Results[1].ExpectedReadbackSourceCode ("`n" + $cOperation.sourceCode + "`n") 'C preview must disclose the exact editor boundary newlines'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'NotChecked' 'Offline validation cannot verify tags'
    Assert-Equal $script:Connections 0 'Event structure validation must not connect'
    Assert-NoEventMutations

    foreach ($invalid in @(
        $eventBatch.Replace('"schemaVersion":2', '"schemaVersion":4'),
        $eventBatch.Replace('"mode":"active"', '"mode":"new"'),
        $eventBatch.Replace('"action":"setEvent"', '"action":"create"'),
        $eventBatch.Replace('"name":"rectB"', '"name":"RECTA"'),
        $eventBatch.Replace('"expectedType":"HMIRectangle"', '"expectedType":true'),
        $eventBatch.Replace('"event":"mouseClick"', '"event":"OnClick"'),
        $eventBatch.Replace('"language":"VBS"', '"language":"VBA"'),
        $eventBatch.Replace('"language":"C"', '"language":"c"'),
        $eventBatch.Replace('"sourceCode":', '"sourceCodes":'),
        $eventBatch.Replace('"tagDependencies":', '"unknownDependencies":'),
        $eventBatch.Replace('"existingActionPolicy":"preserve"', '"existingActionPolicy":"append"'),
        $eventBatch.Replace('"existingActionPolicy":"preserve"', '"existingActionPolicy":"replaceSingle"'),
        $eventBatch.Replace('"expectedType":"HMIRectangle"', '"expectedType":"HMIRectangle","properties":{"Height":100}')
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $invalid; ValidateOnly = $true }
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw "An invalid event manifest was accepted: $invalid"
        }
        Assert-Equal $script:Connections 0 'Invalid event plans must fail before connection'
    }
    foreach ($invalidOperation in @(
        [pscustomobject]@{ action = 'setEvent'; name = 'rectA'; expectedType = 'HMIRectangle'; event = 'mouseClick'; language = 'VBS'; sourceCode = 'Sub OnClick(ByVal Item)'; tagDependencies = @() },
        [pscustomobject]@{ action = 'setEvent'; name = 'rectA'; expectedType = 'HMIRectangle'; event = 'mouseClick'; language = 'VBS'; sourceCode = ' '; tagDependencies = @() },
        [pscustomobject]@{ action = 'setEvent'; name = 'rectA'; expectedType = 'HMIRectangle'; event = 'mouseClick'; language = 'VBS'; sourceCode = 'Dim x'; tagDependencies = @('same', 'SAME') },
        [pscustomobject]@{ action = 'setEvent'; name = 'rectA'; expectedType = 'HMIRectangle'; event = 'mouseClick'; language = 'VBS'; sourceCode = 'Dim x'; tagDependencies = 'not-an-array' },
        [pscustomobject]@{ action = 'setEvent'; name = 'rectA'; expectedType = 'HMIRectangle'; event = 'mouseClick'; language = 'VBS'; sourceCode = 'Dim x'; tagDependencies = @(); expectedSourceCode = '' }
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = (New-EventManifest @($invalidOperation)); ValidateOnly = $true }
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw 'Invalid script/dependency/policy fields were accepted.'
        }
        Assert-Equal $script:Connections 0 'Invalid event fields must fail offline'
    }

    foreach ($parameters in @(
        @{ ManifestJson = $eventBatch; WhatIf = $true },
        @{ ManifestJson = $eventBatch; PreflightOnly = $true; WhatIf = $true },
        @{ InspectPicture = $true; WhatIf = $true }
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor $parameters
        Assert-Equal $outcome.Error $null 'WhatIf must not require preview or picture confirmation'
        Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf must remain offline in every new mode'
        Assert-Equal $script:Connections 0 'WhatIf must never connect'
        Assert-NoEventMutations
    }
    foreach ($parameters in @(
        @{ ManifestJson = $eventBatch; ValidateOnly = $true; PreflightOnly = $true },
        @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedTagDependencies = $true },
        @{ ManifestJson = $batch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' },
        @{ InspectPicture = $true; NewPicture = $true }
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor $parameters
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw 'Incompatible inspection/preflight switches were accepted.'
        }
        Assert-Equal $script:Connections 0 'Incompatible mode switches must fail offline'
    }
    foreach ($parameters in @(
        @{ ManifestJson = $eventBatch; PreflightOnly = $true },
        @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedPictureName = 'Other.pdl' },
        @{ InspectPicture = $true }
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor $parameters
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw 'Unconfirmed read-only target was accepted.'
        }
        Assert-Equal $script:Connections 0 'Picture confirmation is required before read-only connection'
    }

    Initialize-EventObjects
    $script:FakeApp.ActiveDocument.HMIObjects.Items['rectB'].Type = 42
    $outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Error $null 'Picture inventory must read object names and actual Types'
    Assert-Equal $outcome.Report.Objects.Count 2 'Inventory must cover top-level objects'
    Assert-Equal $outcome.Report.Scope 'TopLevelObjectsOnly' 'Inventory must not imply group recursion'
    Assert-Equal ($outcome.Report.Objects | Where-Object Name -eq 'rectB').Type 42 'Integer Types must not be guessed or converted to HMI class names'
    Assert-Equal $script:ConstantReads 0 'Inventory needs no action enum lookup'
    Assert-NoEventMutations
    Assert-ConnectionCleanup
    foreach ($hmiObject in $script:FakeApp.ActiveDocument.HMIObjects.Items.Values) {
        Assert-Equal ($hmiObject.ObjectName -is [string]) $false 'The fake must model the property-object name getter'
        foreach ($reference in @($hmiObject.Properties.Item('ObjectName'), $hmiObject.Properties)) {
            Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $reference) }).Count 1 'Identity references must be released once after a successful read'
        }
    }

    foreach ($invalidName in @($null, '', ' ', 123, [pscustomobject]@{ Value = 'rectA' })) {
        Initialize-EventObjects
        $hmiObject = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA']
        $nameProperty = $hmiObject.Properties.Item('ObjectName')
        $nameProperty.StoredValue = $invalidName
        $outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Status 'Failed' 'Invalid name values must fail inspection'
        if ($outcome.Report.Error -notlike 'Object index *: ObjectName.Value must be a nonempty string; received*') {
            throw 'Invalid name diagnostics must identify the object index, value boundary and returned type.'
        }
        foreach ($reference in @($nameProperty, $hmiObject.Properties, $hmiObject)) {
            Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $reference) }).Count 1 'Identity references must be released once after an invalid name'
        }
        Assert-NoEventMutations
        Assert-ConnectionCleanup
    }

    Initialize-EventObjects
    $hmiObject = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA']
    $hmiObject.Properties.Item('ObjectName').StoredValue = 123
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $singleEvent; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    if ($outcome.Report.Preflight[0].Error -notlike "Object 'rectA': ObjectName.Value*'System.Int32'*") {
        throw 'Event identity failures must include the requested object and actual value type.'
    }
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    Initialize-EventObjects
    $hmiObject = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA']
    $nameProperty = $hmiObject.Properties.Item('ObjectName')
    $nameProperty | Add-Member ScriptProperty Value { throw 'Simulated ObjectName value read failure.' } -Force
    $outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Status 'Failed' 'A throwing name getter must fail inspection'
    foreach ($reference in @($nameProperty, $hmiObject.Properties, $hmiObject)) {
        Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $reference) }).Count 1 'Identity references must be released after a throwing getter'
    }
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    Initialize-EventObjects
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Error $null 'A clear VBS/C batch must preflight'
    Assert-Equal $outcome.Report.Status 'Preflighted' 'Preflight must not claim execution success'
    Assert-Equal $outcome.Report.Preflight.Count 2 'Every operation must be checked before any mutation'
    Assert-Equal ($outcome.Report.Preflight.Change -join ',') 'Create,Create' 'The initial action plan must be explicit'
    Assert-Equal $outcome.Report.Preflight[0].Snapshot.EventType 1 'Object mouse-click event must be verified'
    Assert-Equal $script:ConstantReads 1 'Enums must be resolved once per batch'
    Assert-Equal $outcome.Report.ResolvedCreationTypes.hmiActionCreationTypeVBScript 47 'Actual enum values, not screenshot values, must be reported'
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    Initialize-EventObjects
    $approvedPath = Save-OfflinePreflight $eventBatch
    foreach ($parameters in @(
        @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ConfirmedTagDependencies = $true },
        @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $approvedPath },
        @{ ManifestJson = $eventBatch.Replace('rectB', 'rectC'); ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $approvedPath; ConfirmedTagDependencies = $true }
    )) {
        $outcome = Invoke-OfflineExecutor $parameters
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw 'Missing preview, changed manifest, or missing tag confirmation was accepted.'
        }
        Assert-Equal $script:Connections 0 'Missing execution prerequisites must fail before connection'
        Assert-NoEventMutations
    }
    foreach ($extra in @(
        @{ ValidateOnly = $true; AllowUnresolvedTagDependencies = $true },
        @{ PreflightOnly = $true; AllowUnresolvedTagDependencies = $true },
        @{ ConfirmedTagDependencies = $true; AllowUnresolvedTagDependencies = $true }
    )) {
        $arguments = @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl' }
        foreach ($key in $extra.Keys) { $arguments[$key] = $extra[$key] }
        $outcome = Invoke-OfflineExecutor $arguments
        Assert-Equal ([string]::IsNullOrWhiteSpace($outcome.Error)) $false 'Deferred tags are execution-only and cannot also be confirmed'
        Assert-Equal $script:Connections 0 'Invalid dependency flags must fail before connection'
        Assert-NoEventMutations
    }
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $newPicture; AllowUnresolvedTagDependencies = $true }
    Assert-Equal ([string]::IsNullOrWhiteSpace($outcome.Error)) $false 'Schema 1 must reject deferred tag flags'
    Assert-Equal $script:Connections 0 'Schema 1 rejection must precede connection'

    $alteredReport = Get-Content -LiteralPath $approvedPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $alteredReport.ResolvedCreationTypes.hmiActionCreationTypeVBScript = 1
    $alteredPath = Join-Path $script:FixtureDirectory 'altered-preview.json'
    $alteredReport | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $alteredPath -Encoding UTF8
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $alteredPath; ConfirmedTagDependencies = $true }
    if ($outcome.Error -notlike '*snapshot was altered*') {
        throw 'An altered stored snapshot must be rejected.'
    }
    Assert-Equal $script:Connections 0 'Snapshot integrity is checked offline'

    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $approvedPath; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'The approved VBS/C event batch must succeed'
    Assert-Equal $outcome.Report.Succeeded 2 'Both actions must be configured'
    Assert-Equal $outcome.Report.Results[0].ReadbackVerified $true 'VBS source must be read back'
    Assert-Equal $outcome.Report.Results[1].Compiled $true 'C compilation state must be checked'
    Assert-Equal $script:ActionCreations 2 'There must be one AddAction call per empty event'
    Assert-Equal $script:SourceAssignments 2 'Every approved body must be assigned once'
    Assert-Equal ($script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.AddCalls -join ',') '47' 'VBS creation must use the resolved enum'
    Assert-Equal ($script:FakeApp.ActiveDocument.HMIObjects.Items['rectB'].Events.Items[1].Actions.AddCalls -join ',') '63' 'C creation must use the resolved enum'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'OperatorAsserted' 'Manual tag checks must not be described as automatic verification'
    Assert-Equal $outcome.Report.Saved $false 'Event execution must not claim saved persistence'
    Assert-Equal $outcome.Report.RuntimeVerified $false 'Event execution must not claim Runtime validation'
    Assert-ConnectionCleanup

    Reset-FakeObservations
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $approvedPath; ConfirmedTagDependencies = $true }
    if ($outcome.Error -notlike '*changed since the approved preflight*') {
        throw 'A stale preview must not authorize a replay.'
    }
    Assert-Equal $outcome.Report.NotRun 2 'A stale preview must block the whole batch'
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    $freshPath = Save-OfflinePreflight $eventBatch
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $freshPath; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'A freshly reviewed identical batch must succeed without mutation'
    Assert-Equal ($outcome.Report.Results.Change -join ',') 'Unchanged,Unchanged' 'Identical actions must not be appended'
    Assert-Equal $outcome.Report.MutationAttempted $false 'An identical replay must be read-only'
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    foreach ($eventName in @('mouseClick', 'leftButtonDown', 'leftButtonUp', 'rightButtonDown', 'rightButtonUp')) {
        Initialize-EventObjects
        $operation = New-EventOperation
        $operation.event = $eventName
        $operation.tagDependencies = @()
        $operation.sourceCode = 'HMIRuntime.Trace "Click" & vbCrLf'
        $json = New-EventManifest @($operation)
        $path = Save-OfflinePreflight $json
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $json; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path }
        Assert-Equal $outcome.Error $null 'Each documented mouse event must map to its own event'
        Assert-Equal $outcome.Report.Results[0].Event $eventName 'The requested event must not be substituted'
        Assert-Equal $outcome.Report.TagDependenciesVerification 'NoneDeclared' 'No-tag scripts must report declared scope, not verified dependencies'
        Assert-ConnectionCleanup
    }

    foreach ($fault in @('missingObject', 'wrongType', 'wrongEvent', 'missingEvent', 'booleanEvent', 'nullType', 'nullCount')) {
        Initialize-EventObjects
        $objects = $script:FakeApp.ActiveDocument.HMIObjects
        switch ($fault) {
            'missingObject' { $objects.Items.Remove('rectB') }
            'wrongType' { $objects.Items['rectB'].Type = 'HMICircle' }
            'wrongEvent' { $objects.Items['rectB'].Events.Items[1].EventType = 2 }
            'missingEvent' { $objects.Items['rectB'].Events.Items.Remove(1) }
            'booleanEvent' { $objects.Items['rectB'].Events.Items[1].EventType = $true }
            'nullType' { $objects.Items['rectB'].Type = $null }
            'nullCount' { $objects.Items['rectB'].Events.Items[1].Actions | Add-Member ScriptProperty Count { $null } -Force }
        }
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Status 'Failed' "Preflight must reject $fault"
        Assert-Equal $outcome.Report.Preflight.Count 2 'A preflight failure must still identify all planned objects'
        Assert-Equal $outcome.Report.Preflight[0].Status 'Ready' 'Earlier clear objects must remain only preflighted'
        Assert-Equal $outcome.Report.Preflight[1].Status 'Failed' 'The failed object must be identified'
        Assert-Equal $outcome.Report.NotRun 2 'No event mutation may occur when any object fails preflight'
        Assert-NoEventMutations
        Assert-ConnectionCleanup
    }

    foreach ($kind in @('differentBody', 'differentLanguage', 'directConnection', 'multipleActions', 'uncompiled', 'unknownScriptType')) {
        Initialize-EventObjects
        $actions = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions
        switch ($kind) {
            'differentBody' { $actions.Entries.Add((New-FakeScriptAction 'VBS' 'old body')) }
            'differentLanguage' { $actions.Entries.Add((New-FakeScriptAction 'C' $vbsOperation.sourceCode)) }
            'directConnection' { $actions.Entries.Add([pscustomobject]@{ SourceLink = 'untouched' }) }
            'multipleActions' {
                $actions.Entries.Add((New-FakeScriptAction 'VBS' $vbsOperation.sourceCode))
                $actions.Entries.Add((New-FakeScriptAction 'VBS' $vbsOperation.sourceCode))
            }
            'uncompiled' { $actions.Entries.Add((New-FakeScriptAction 'VBS' $vbsOperation.sourceCode $false)) }
            'unknownScriptType' {
                $unknown = New-FakeScriptAction 'VBS' $vbsOperation.sourceCode
                $unknown.ScriptType = 99
                $actions.Entries.Add($unknown)
            }
        }
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $singleEvent; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Preflight[0].Status 'Failed' "Preserve policy must block $kind"
        Assert-NoEventMutations
        Assert-ConnectionCleanup
    }

    Initialize-EventObjects
    $replacement = New-EventOperation
    $replacement.existingActionPolicy = 'replaceSingle'
    $replacement | Add-Member NoteProperty expectedSourceCode "old body`n"
    $replacementJson = New-EventManifest @($replacement)
    $actions = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions
    $oldAction = New-FakeScriptAction 'VBS' 'old body' $false
    $actions.Entries.Add($oldAction)
    $path = Save-OfflinePreflight $replacementJson
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $replacementJson; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'An explicitly reviewed single script may be replaced'
    Assert-Equal $outcome.Report.Results[0].Change 'Replace' 'Replacement must be distinct from creation'
    Assert-Equal $outcome.Report.Results[0].EventActionCreated $false 'Replacement must not call AddAction'
    Assert-Equal $script:ActionCreations 0 'The existing action must be reused'
    Assert-Equal $oldAction.SourceCode ($vbsOperation.sourceCode + "`n") 'Replacement must write the previewed terminal-newline body'
    Assert-Equal $actions.Count 1 'Replacement must preserve the action count'
    Assert-ConnectionCleanup

    foreach ($oldBody in @('different body', 'OLD BODY')) {
        Initialize-EventObjects
        $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.Entries.Add((New-FakeScriptAction 'VBS' $oldBody))
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $replacementJson; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Preflight[0].Status 'Failed' 'Replacement must match the exact reviewed old source'
        Assert-NoEventMutations
    }
    Initialize-EventObjects
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $replacementJson; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Preflight[0].Status 'Failed' 'replaceSingle must not create a missing action'
    Assert-NoEventMutations

    foreach ($fault in @('FailCreate', 'ReturnNull', 'FailAssignment', 'FailCompilation', 'ReadbackSuffix', 'WrongLanguage')) {
        Initialize-EventObjects
        $path = Save-OfflinePreflight $eventBatch
        $actions = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions
        if ($fault -eq 'ReadbackSuffix') {
            $actions.ReadbackSuffix = ' unexpectedly changed'
        }
        else {
            $actions.$fault = $true
        }
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
        Assert-Equal $outcome.Report.Results[0].Status 'Failed' "$fault must surface as an operation failure"
        Assert-Equal $outcome.Report.Results[1].Status 'NotRun' 'Later event operations must stop after a mutation failure'
        Assert-Equal $outcome.Report.MutationAttempted $true 'An attempted setter or AddAction must be reported'
        Assert-Equal $script:ActionCreations 1 'There must be no automatic retry or later AddAction'
        if ($fault -eq 'FailAssignment') {
            Assert-Equal $outcome.Report.Results[0].EventActionCreated $true 'A partial action must remain reported'
            Assert-Equal $outcome.Report.Results[0].SourceAssigned $false 'A failed source setter must not claim completion'
        }
        if ($fault -eq 'FailCompilation') {
            Assert-Equal $outcome.Report.Results[0].SourceAssigned $true 'Assigned source must be reported even if compilation fails'
            Assert-Equal $outcome.Report.Results[0].Compiled $false 'False compilation must not become success'
        }
        if ($fault -in @('ReadbackSuffix', 'WrongLanguage')) {
            Assert-Equal $outcome.Report.Results[0].ReadbackVerified $false 'Wrong language or body must fail readback verification'
            Assert-Equal ([string]::IsNullOrEmpty($outcome.Report.Results[0].ActualSourceCode)) $false 'Readback failures must report the observed source rather than only the requested source'
            Assert-Equal ([string]::IsNullOrEmpty($outcome.Report.Results[0].ActualLanguage)) $false 'Readback failures must report the observed language'
        }
        Assert-ConnectionCleanup
    }

    Initialize-EventObjects
    $actions = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions
    $script:RaceAction = New-FakeScriptAction 'VBS' $vbsOperation.sourceCode
    $actions.Entries.Add($script:RaceAction)
    $path = Save-OfflinePreflight $singleEvent
    $events = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events
    $events.BeforeLookup = {
        param($Events)
        if ($Events.Lookups -eq 3) {
            $script:RaceAction.StoredSource = 'changed after whole-batch preflight'
        }
    }
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $singleEvent; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Report.Results[0].Status 'Failed' 'A change between preflight and an operation must block that operation'
    Assert-Equal $outcome.Report.Results[0].MutationAttempted $false 'A late mismatch must fail before mutation'
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    Initialize-EventObjects
    $multiline = New-EventOperation
    $multiline.sourceCode = "Dim tag`r`nSet tag = HMIRuntime.Tags(""rectA"")`r`ntag.Write 1"
    $lfSource = $multiline.sourceCode.Replace("`r`n", "`n")
    $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.Entries.Add((New-FakeScriptAction 'VBS' $lfSource))
    $multilineJson = New-EventManifest @($multiline)
    $path = Save-OfflinePreflight $multilineJson
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $multilineJson; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'Line-ending normalization must preserve equivalent source bodies'
    Assert-Equal $outcome.Report.Results[0].Change 'Unchanged' 'Line-ending-only differences must not cause replacement'
    Assert-Equal $outcome.Report.Results[0].SourceCode $lfSource 'Preview must use the same canonical source as comparisons'
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    foreach ($language in @('VBS', 'C')) {
        foreach ($ending in @('', "`r`n", "`n`n", ' ')) {
            Initialize-EventObjects
            $operation = New-EventOperation 'rectA' $language
            $operation.sourceCode += $ending
            $body = $operation.sourceCode.Replace("`r`n", "`n")
            $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.Entries.Add((New-FakeScriptAction $language $operation.sourceCode))
            $outcome = Invoke-OfflineExecutor @{ ManifestJson = (New-EventManifest @($operation)); PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
            Assert-Equal $outcome.Error $null 'Exact editor boundary newlines must not create a false conflict'
            Assert-Equal $outcome.Report.Preflight[0].Change 'Unchanged' 'The exact compiled editor body must be retained'
            Assert-Equal $outcome.Report.Results[0].SourceCode $body 'Submission must not add, strip or trim user-provided whitespace'
            $expectedReadback = if ($language -eq 'C') { "`n" + $body + "`n" } else { $body + "`n" }
            Assert-Equal $outcome.Report.Preflight[0].Snapshot.Actions[0].SourceCode $expectedReadback 'The complete canonical readback must be visible in the snapshot'
            Assert-NoEventMutations
            Assert-ConnectionCleanup
        }
    }
    foreach ($suffix in @("`n`n", " `n", "`n ", "`nchanged")) {
        Initialize-EventObjects
        $existingBody = $vbsOperation.sourceCode + $suffix
        $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.Entries.Add((New-FakeScriptAction 'VBS' $existingBody))
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $singleEvent; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Preflight[0].Status 'Failed' 'Extra blank lines, spaces and changed text must remain conflicts'
        Assert-NoEventMutations
        Assert-ConnectionCleanup
    }

    Initialize-EventObjects
    $path = Save-OfflinePreflight $eventBatch
    $capturedDocument = $script:FakeApp.ActiveDocument
    $script:OtherDocument = [pscustomobject]@{ HMIObjects = $null }
    $capturedDocument.HMIObjects.Items['rectA'].Events.BeforeLookup = {
        param($Events)
        if ($Events.Lookups -eq 2) {
            $script:FakeApp.ActiveDocument = $script:OtherDocument
        }
    }
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'Changing the active window must not redirect an already captured batch'
    Assert-Equal $capturedDocument.HMIObjects.Items['rectB'].Events.Items[1].Actions.Count 1 'All operations must remain on the captured document'
    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $capturedDocument) }).Count 1 'The captured document must be released once'
    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:OtherDocument) }).Count 0 'An uncaptured document must not be touched'
    Assert-Equal $script:Connections 1 'Window changes must not cause reconnection'

    Initialize-EventObjects
    $script:FakeApp.ActiveDocument.HMIObjects | Add-Member ScriptProperty Count { $null } -Force
    $outcome = Invoke-OfflineExecutor @{ InspectPicture = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Status 'Failed' 'An invalid inventory Count must not become an empty successful inventory'
    Assert-NoEventMutations
    Assert-ConnectionCleanup

    foreach ($fault in @('missingEnum', 'lookupFailure')) {
        Initialize-EventObjects
        if ($fault -eq 'missingEnum') {
            $script:FakeConstants.Remove('hmiActionCreationTypeCScript')
        }
        else {
            $script:ConstantsError = $true
        }
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Status 'Failed' 'Missing type-library evidence must not fall back to guessed enums'
        Assert-Equal $outcome.Report.NotRun 2 'No action may run without verified creation constants'
        Assert-NoEventMutations
        Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeApp) }).Count 1 'The application must be released after enum failure'
    }

    Initialize-EventObjects
    $integerTypeOperation = New-EventOperation
    $integerTypeOperation.expectedType = 42
    $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Type = 42
    $integerJson = New-EventManifest @($integerTypeOperation)
    $path = Save-OfflinePreflight $integerJson
    Set-StrictMode -Version 2.0
    try {
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $integerJson; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
        Assert-Equal $outcome.Error $null 'Event execution must support integer Types and caller strict mode'
        Assert-ConnectionCleanup
    }
    finally {
        Set-StrictMode -Off
    }

    Reset-FakeWinCC
    $manyOperations = @()
    for ($number = 1; $number -le 100; $number++) {
        $name = "rect_$number"
        $script:FakeApp.ActiveDocument.HMIObjects.Items[$name] = New-FakeHmiObject $name 'HMIRectangle'
        $manyOperations += New-EventOperation $name 'VBS'
    }
    $manyJson = New-EventManifest $manyOperations
    $path = Save-OfflinePreflight $manyJson
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $manyJson; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; ConfirmedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'A complete 100-object event batch must succeed'
    Assert-Equal $outcome.Report.OperationCount 100 'The batch must include exactly 100 named objects'
    Assert-Equal $outcome.Report.Preflight.Count 100 'All 100 objects must be preflighted'
    Assert-Equal $outcome.Report.Succeeded 100 'All 100 event actions must be verified'
    Assert-Equal $script:ActionCreations 100 'Exactly one action per empty event must be created'
    Assert-Equal $script:SourceAssignments 100 'Each body must be assigned exactly once'
    Assert-Equal $script:ConstantReads 1 'A 100-object batch must resolve constants once'
    Assert-ConnectionCleanup

    Reset-FakeWinCC
    $documentation = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\references\event-actions.md') -Raw -Encoding UTF8
    $example = [regex]::Match($documentation, '(?s)```json\s*(.*?)```')
    Assert-Equal $example.Success $true 'The event documentation must contain a JSON example'
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $example.Groups[1].Value; ValidateOnly = $true }
    Assert-Equal $outcome.Error $null 'The actual documented JSON example must validate'
    Assert-Equal $outcome.Report.Results.Count 2 'The documented example must preview both VBS and C'
    Assert-Equal $script:Connections 0 'Documentation example validation must remain offline'
    Assert-NoEventMutations

    # Schema 2 resolves its target through the Documents listing too: the focused picture has no rectA/rectB.
    $pictures = Initialize-TwoPictures
    foreach ($name in @('rectA', 'rectB')) {
        $pictures.Target.HMIObjects.Items[$name] = New-FakeHmiObject $name 'HMIRectangle'
    }
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Error $null 'A schema 2 preflight must read the named picture, not the focused one'
    Assert-Equal $outcome.Report.Status 'Preflighted' 'The schema 2 preflight succeeds on the named picture'
    Assert-Equal $outcome.Report.TargetConfirmation 'DocumentsListing' 'The schema 2 report says how the target was found'
    Assert-Equal $pictures.Focused.HMIObjects.Calls.Count 0 'The focused picture is not read by a schema 2 preflight'
    $pictures.Target.Name = 'Other.pdl'
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Status 'Failed' 'A schema 2 batch for a picture that is not open must fail'
    Assert-Like $outcome.Report.Error '*No open picture is named*' 'Schema 2 names the open pictures'
    Assert-NoEventMutations

    # ---- Schema 3: property dynamics, script triggers and direct connections ----
    function New-DynamicManifest {
        param([object[]]$Operations, [int]$Schema = 3)

        return ([pscustomobject]@{
            schemaVersion = $Schema
            picture = [pscustomobject]@{ mode = 'active'; name = 'Process.pdl' }
            operations = $Operations
        } | ConvertTo-Json -Depth 10 -Compress)
    }

    function New-TagDynamic {
        param([string]$Name = 'rectA', [string]$Property = 'Top', [string]$Kind = 'tag', [string]$Tag = 'Otto')

        return [pscustomobject]@{
            action = 'setDynamic'; name = $Name; expectedType = 'HMIRectangle'; property = $Property
            dynamic = [pscustomobject]@{ kind = $Kind; tag = $Tag; cycle = '2s' }
        }
    }

    function New-ScriptDynamic {
        param([string]$Name = 'rectB', [string]$Property = 'Height', [string]$Language = 'VBS', [string]$TriggerType = 'standardCycle', [string[]]$Tags = @())

        $trigger = [pscustomobject]@{ type = $TriggerType; name = 'Trigger1' }
        if ($TriggerType -eq 'standardCycle') {
            $trigger | Add-Member NoteProperty cycle '2s'
        }
        return [pscustomobject]@{
            action = 'setDynamic'; name = $Name; expectedType = 'HMIRectangle'; property = $Property
            dynamic = [pscustomobject]@{
                kind = 'script'; language = $Language
                sourceCode = $(if ($Language -eq 'VBS') { "Dim item`r`nSet item = HMIRuntime.ActiveScreen.ScreenItems(""$Name"")`r`nitem.Height = item.Height + 5" } else { "long h;`r`nh = 5;`r`nreturn h;" })
                trigger = $trigger; tagDependencies = $Tags
            }
        }
    }

    function New-DirectConnection {
        param([string]$Name = 'rectA', [string]$Event = 'mouseClick')

        return [pscustomobject]@{
            action = 'setDirectConnection'; name = $Name; expectedType = 'HMIRectangle'; event = $Event
            source = [pscustomobject]@{ type = 'property'; object = 'rectA'; property = 'Top' }
            destination = [pscustomobject]@{ type = 'property'; object = 'rectB'; property = 'Left' }
        }
    }

    function Get-FakeProperty {
        param([string]$Name, [string]$Property)

        return $script:FakeApp.ActiveDocument.HMIObjects.Items[$Name].Properties.Item($Property)
    }

    function Assert-NoDynamicMutations {
        Assert-Equal $script:DynamicCreations 0 'No dynamic may be created'
        Assert-NoEventMutations
    }

    # Schema 3 resolves its target through the Documents listing too.
    $pictures = Initialize-TwoPictures
    foreach ($name in @('rectA', 'rectB')) {
        $pictures.Target.HMIObjects.Items[$name] = New-FakeHmiObject $name 'HMIRectangle'
    }
    $dynamicByName = New-DynamicManifest @((New-TagDynamic 'rectA' 'Top'))
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicByName; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Status 'Preflighted' 'A schema 3 preflight must read the named picture, not the focused one'
    Assert-Equal $outcome.Report.TargetConfirmation 'DocumentsListing' 'The schema 3 report says how the target was found'
    Assert-Equal $pictures.Focused.HMIObjects.Calls.Count 0 'The focused picture is not read by a schema 3 preflight'
    $pictures.Target.Name = 'Other.pdl'
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicByName; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Report.Status 'Failed' 'A schema 3 batch for a picture that is not open must fail'
    Assert-Like $outcome.Report.Error '*No open picture is named*' 'Schema 3 names the open pictures'
    Assert-NoDynamicMutations

    function Save-DynamicPreflight {
        param([string]$Json)

        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $Json; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Error $null 'A schema 3 preview used for execution must pass preflight'
        Assert-Equal $outcome.Report.Status 'Preflighted' 'The approved artifact must come from read-only preflight'
        Assert-NoDynamicMutations
        $path = Join-Path $script:FixtureDirectory (([guid]::NewGuid().ToString()) + '.json')
        $outcome.Report | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $path -Encoding UTF8
        Reset-FakeObservations
        return $path
    }

    function Invoke-DynamicExecution {
        param([string]$Json, [string]$ApprovedPath, [switch]$SkipTags, [switch]$SkipAcknowledgement)

        $parameters = @{ ManifestJson = $Json; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $ApprovedPath }
        if (-not $SkipTags) { $parameters.ConfirmedTagDependencies = $true }
        if (-not $SkipAcknowledgement) { $parameters.AcceptUnverifiedDynamics = $true }
        return Invoke-OfflineExecutor $parameters
    }

    $allOperations = @(
        (New-TagDynamic 'rectA' 'Top' 'tag' 'Otto'),
        (New-TagDynamic 'rectA' 'Left' 'tagIndirect' 'Anton'),
        (New-ScriptDynamic 'rectB' 'Height' 'VBS' 'standardCycle' @('rectB_tag')),
        (New-ScriptDynamic 'rectB' 'Width' 'C' 'pictureCycle'),
        (New-DirectConnection 'rectA' 'mouseClick')
    )
    $dynamicBatch = New-DynamicManifest $allOperations

    Initialize-EventObjects
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicBatch; ValidateOnly = $true }
    Assert-Equal $outcome.Error $null 'All schema 3 operation kinds must validate offline'
    Assert-Equal $outcome.Report.SchemaVersion 3 'The report must declare schema 3'
    Assert-Equal $outcome.Report.Results.Count 5 'Every operation preview must be returned'
    Assert-Equal $outcome.Report.Results[0].Kind 'tag' 'The tag preview must name its kind'
    Assert-Equal $outcome.Report.Results[4].Kind 'directConnection' 'The connection preview must name its kind'
    Assert-Equal $outcome.Report.Results[2].SourceCode $allOperations[2].dynamic.sourceCode.Replace("`r`n", "`n") 'The script preview must preserve the requested body'
    Assert-Equal $outcome.Report.UnverifiedAcknowledged $false 'Validation must not acknowledge the unverified status'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'NotChecked' 'Offline validation cannot verify tags'
    Assert-Equal ($outcome.Report.ManifestHash -cmatch '^[0-9a-f]{64}$') $true 'Schema 3 must report a manifest hash'
    Assert-Equal $script:Connections 0 'Schema 3 validation must not connect'
    Assert-NoDynamicMutations

    $badOperations = [ordered]@{
        'unknown kind' = { $o = New-TagDynamic; $o.dynamic.kind = 'tagDirect'; $o }
        'tag missing' = { $o = New-TagDynamic; [void]$o.dynamic.PSObject.Properties.Remove('tag'); $o }
        'tag with quote' = { New-TagDynamic 'rectA' 'Top' 'tag' 'Ot"to' }
        'cycle with space' = { $o = New-TagDynamic; $o.dynamic.cycle = '2 s'; $o }
        'cycle missing' = { $o = New-TagDynamic; [void]$o.dynamic.PSObject.Properties.Remove('cycle'); $o }
        'property path' = { New-TagDynamic 'rectA' 'Top.Left' }
        'event on dynamic' = { $o = New-TagDynamic; $o | Add-Member NoteProperty event 'mouseClick'; $o }
        'unknown dynamic field' = { $o = New-TagDynamic; $o.dynamic | Add-Member NoteProperty extra 1; $o }
        'script without trigger' = { $o = New-ScriptDynamic; [void]$o.dynamic.PSObject.Properties.Remove('trigger'); $o }
        'standardCycle without cycle' = { $o = New-ScriptDynamic; [void]$o.dynamic.trigger.PSObject.Properties.Remove('cycle'); $o }
        'pictureCycle with cycle' = { $o = New-ScriptDynamic 'rectB' 'Height' 'VBS' 'pictureCycle'; $o.dynamic.trigger | Add-Member NoteProperty cycle '2s'; $o }
        'tag trigger' = { $o = New-ScriptDynamic; $o.dynamic.trigger.type = 'tag'; $o }
        'trigger without name' = { $o = New-ScriptDynamic; [void]$o.dynamic.trigger.PSObject.Properties.Remove('name'); $o }
        'VBS wrapper' = { $o = New-ScriptDynamic; $o.dynamic.sourceCode = "Sub Calc()`r`nEnd Sub"; $o }
        'blank body' = { $o = New-ScriptDynamic; $o.dynamic.sourceCode = ' '; $o }
        'language case' = { $o = New-ScriptDynamic; $o.dynamic.language = 'vbs'; $o }
        'tagDependencies not array' = { $o = New-ScriptDynamic; $o.dynamic.tagDependencies = 'x'; $o }
        'duplicate dependency' = { New-ScriptDynamic 'rectB' 'Height' 'VBS' 'standardCycle' @('a', 'A') }
        'expectedType boolean' = { $o = New-TagDynamic; $o.expectedType = $true; $o }
        'connection with property' = { $o = New-DirectConnection; $o | Add-Member NoteProperty property 'Top'; $o }
        'connection bad event' = { New-DirectConnection 'rectA' 'OnClick' }
        'connection tag source' = { $o = New-DirectConnection; $o.source.type = 'tag'; $o }
        'connection self copy' = { $o = New-DirectConnection; $o.destination.object = 'rectA'; $o.destination.property = 'Top'; $o }
        'connection missing destination' = { $o = New-DirectConnection; [void]$o.PSObject.Properties.Remove('destination'); $o }
        'unsupported action' = { $o = New-TagDynamic; $o.action = 'setEvent'; $o }
    }
    foreach ($label in $badOperations.Keys) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = (New-DynamicManifest @(& $badOperations[$label])); ValidateOnly = $true }
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw "An invalid schema 3 operation was accepted: $label"
        }
        Assert-Equal $script:Connections 0 "Invalid schema 3 plan '$label' must fail before connection"
    }
    foreach ($invalid in @(
        $dynamicBatch.Replace('"mode":"active"', '"mode":"new"'),
        (New-DynamicManifest @((New-TagDynamic), (New-TagDynamic))),
        (New-DynamicManifest @((New-DirectConnection), (New-DirectConnection))),
        (New-DynamicManifest @())
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $invalid; ValidateOnly = $true }
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw "An invalid schema 3 batch was accepted: $invalid"
        }
        Assert-Equal $script:Connections 0 'Invalid schema 3 batches must fail before connection'
    }

    foreach ($parameters in @(
        @{ ManifestJson = $dynamicBatch; WhatIf = $true },
        @{ ManifestJson = $dynamicBatch; PreflightOnly = $true; WhatIf = $true }
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor $parameters
        Assert-Equal $outcome.Error $null 'WhatIf must stay offline for schema 3'
        Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf must not run schema 3'
        Assert-Equal $script:Connections 0 'WhatIf must never connect'
        Assert-NoDynamicMutations
    }
    foreach ($parameters in @(
        @{ ManifestJson = $dynamicBatch; ValidateOnly = $true; AcceptUnverifiedDynamics = $true },
        @{ ManifestJson = $dynamicBatch; PreflightOnly = $true; AcceptUnverifiedDynamics = $true; ConfirmedPictureName = 'Process.pdl' },
        @{ ManifestJson = $eventBatch; AcceptUnverifiedDynamics = $true; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = 'x.json' },
        @{ ManifestJson = $batch; AcceptUnverifiedDynamics = $true; ConfirmedPictureName = 'Process.pdl' }
    )) {
        Reset-FakeWinCC
        $outcome = Invoke-OfflineExecutor $parameters
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw 'Misplaced -AcceptUnverifiedDynamics was accepted.'
        }
        Assert-Equal $script:Connections 0 'Misplaced acknowledgement must fail before connection'
    }

    Initialize-EventObjects
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
    Assert-Equal $outcome.Error $null 'A clean schema 3 preflight must pass'
    Assert-Equal $outcome.Report.Status 'Preflighted' 'Preflight must report Preflighted'
    Assert-Equal @($outcome.Report.Preflight | Where-Object Status -eq 'Ready').Count 5 'All five operations must be Ready'
    Assert-Equal $outcome.Report.Preflight[0].Change 'Create' 'A clean property must plan a Create'
    Assert-Equal ($outcome.Report.SnapshotHash -cmatch '^[0-9a-f]{64}$') $true 'Preflight must hash the snapshot'
    Assert-Equal $outcome.Report.ResolvedEnums.hmiDynamicCreationTypeVBScript 21 'Actual enum values must be reported'
    Assert-Equal $script:ConstantReads 1 'Enums must be resolved once per batch'
    Assert-Equal ($script:RequestedConstants -contains 'hmiTriggerTypePictureCycle') $true 'Only enums needed by the plan are requested'
    Assert-Equal ($script:RequestedConstants -contains 'hmiTriggerTypeWindowCycle') $false 'Unneeded enums must not be required'
    Assert-Equal $script:RequestedConstants.Count 11 'The plan must request exactly its enums'
    Assert-NoDynamicMutations
    Assert-ConnectionCleanup
    $topProperty = Get-FakeProperty 'rectA' 'Top'
    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $topProperty) }).Count 2 'Each looked-up Property reference must be released once per use'

    $conflicts = [ordered]@{
        'already dynamic' = { (Get-FakeProperty 'rectA' 'Top').DynamicStateType = 3 }
        'not dynamicable' = { (Get-FakeProperty 'rectA' 'Top').IsDynamicable = $false }
        'type mismatch' = { $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Type = 'HMICircle' }
        'object missing' = { $script:FakeApp.ActiveDocument.HMIObjects.Items.Remove('rectB') }
        'event already used' = { [void]$script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.AddAction(47); Reset-FakeObservations }
    }
    foreach ($label in $conflicts.Keys) {
        Initialize-EventObjects
        & $conflicts[$label]
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Status 'Failed' "Preflight must reject: $label"
        Assert-Equal $outcome.Report.Succeeded 0 "Nothing may succeed when preflight rejects: $label"
        Assert-NoDynamicMutations
        Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeApp) }).Count 1 "The application must be released after: $label"
    }
    foreach ($case in @(
        @{ Label = 'unknown property'; Operation = (New-TagDynamic 'rectA' 'NoSuchProperty'); Message = '*NoSuchProperty*' },
        @{ Label = 'missing source object'; Operation = (New-DirectConnection 'rectB'); Mutate = { $o = $script:FakeApp.ActiveDocument.HMIObjects; $o.Items.Remove('rectA'); $o.Items['rectC'] = New-FakeHmiObject 'rectC' 'HMIRectangle' }; Message = '*rectA*' }
    )) {
        Initialize-EventObjects
        if ($case.ContainsKey('Mutate')) { & $case.Mutate }
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = (New-DynamicManifest @($case.Operation)); PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Status 'Failed' "Preflight must reject: $($case.Label)"
        Assert-Like $outcome.Report.Preflight[0].Error $case.Message "The conflict must name the cause: $($case.Label)"
        Assert-NoDynamicMutations
    }
    foreach ($fault in @('missingEnum', 'lookupFailure', 'nonIntegerEnum')) {
        Initialize-EventObjects
        if ($fault -eq 'missingEnum') { $script:FakeConstants.Remove('hmiTriggerTypePictureCycle') }
        elseif ($fault -eq 'nonIntegerEnum') { $script:FakeConstants['hmiTriggerTypePictureCycle'] = '302' }
        else { $script:ConstantsError = $true }
        $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicBatch; PreflightOnly = $true; ConfirmedPictureName = 'Process.pdl' }
        Assert-Equal $outcome.Report.Status 'Failed' 'Missing type-library evidence must not fall back to guessed enums'
        Assert-Equal $outcome.Report.NotRun 5 'No operation may run without verified enums'
        Assert-NoDynamicMutations
    }

    Initialize-EventObjects
    $path = Save-DynamicPreflight $dynamicBatch
    foreach ($gate in @(
        @{ Label = 'acknowledgement'; Arguments = @{ SkipAcknowledgement = $true }; Message = '*never run against a live*' },
        @{ Label = 'tag confirmation'; Arguments = @{ SkipTags = $true }; Message = '*ConfirmedTagDependencies*' }
    )) {
        Reset-FakeObservations
        $gateArguments = $gate.Arguments
        $outcome = Invoke-DynamicExecution -Json $dynamicBatch -ApprovedPath $path @gateArguments
        Assert-Like $outcome.Error $gate.Message "Execution must demand the $($gate.Label)"
        Assert-Equal $script:Connections 0 "A missing $($gate.Label) must fail before connection"
        Assert-NoDynamicMutations
    }
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $dynamicBatch; ConfirmedPictureName = 'Process.pdl'; AcceptUnverifiedDynamics = $true; ConfirmedTagDependencies = $true }
    Assert-Like $outcome.Error '*ApprovedPreflightPath*' 'Execution must require an approved preflight'
    Assert-NoDynamicMutations
    $otherBatch = New-DynamicManifest @((New-TagDynamic 'rectA' 'Top' 'tag' 'Different'))
    $outcome = Invoke-DynamicExecution -Json $otherBatch -ApprovedPath $path
    Assert-Like $outcome.Error '*exact manifest*' 'A preflight for another manifest must be rejected'
    Assert-NoDynamicMutations
    $altered = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
    $altered.ResolvedEnums.hmiDynamicCreationTypeVBScript = 1
    $alteredPath = Join-Path $script:FixtureDirectory 'altered3.json'
    $altered | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $alteredPath -Encoding UTF8
    $outcome = Invoke-DynamicExecution -Json $dynamicBatch -ApprovedPath $alteredPath
    Assert-Like $outcome.Error '*altered*' 'A hand-edited approved snapshot must be rejected'
    Assert-NoDynamicMutations
    $eventPath = Save-OfflinePreflight $eventBatch
    $outcome = Invoke-DynamicExecution -Json $dynamicBatch -ApprovedPath $eventPath
    Assert-Like $outcome.Error '*exact manifest*' 'A schema 2 preflight must not approve a schema 3 batch'
    Assert-NoDynamicMutations
    (Get-FakeProperty 'rectA' 'Top').DynamicStateType = 2
    $outcome = Invoke-DynamicExecution -Json $dynamicBatch -ApprovedPath $path
    Assert-Equal $outcome.Report.Status 'Failed' 'State drift after approval must stop the run'
    Assert-Like $outcome.Report.Error '*no operations were applied*' 'Drift must be caught by the execution-time preflight'
    Assert-NoDynamicMutations

    Initialize-EventObjects
    $path = Save-DynamicPreflight $dynamicBatch
    Set-StrictMode -Version 2.0
    try {
        $outcome = Invoke-DynamicExecution -Json $dynamicBatch -ApprovedPath $path
    }
    finally {
        Set-StrictMode -Off
    }
    Assert-Equal $outcome.Error $null 'An approved, acknowledged schema 3 batch must succeed (caller strict mode on)'
    Assert-Equal $outcome.Report.Status 'Succeeded' 'The batch must report success'
    Assert-Equal $outcome.Report.Succeeded 5 'All five operations must be verified'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'OperatorAsserted' 'Tag confirmation is an operator assertion'
    Assert-Equal $outcome.Report.UnverifiedAcknowledged $true 'The report must record the acknowledgement'
    Assert-Equal $outcome.Report.NeedsReview $true 'A mutated picture needs operator review'
    Assert-Equal $outcome.Report.Saved $false 'Schema 3 must never save'
    Assert-Equal $script:DynamicCreations 4 'Exactly four dynamics must be created'
    Assert-Equal $script:ActionCreations 1 'Exactly one direct connection must be created'
    Assert-Equal $script:SourceAssignments 2 'Each script body is assigned exactly once'
    Assert-Equal $script:ConstantReads 1 'Enums must be resolved once per run'
    $calls = $script:DynamicCalls.ToArray()
    Assert-Equal "$($calls[0].Property):$($calls[0].Type):$($calls[0].Source)" 'Top:10:Otto' 'Direct tag dynamic must use the resolved direct enum and tag'
    Assert-Equal "$($calls[1].Property):$($calls[1].Type):$($calls[1].Source)" 'Left:11:Anton' 'Indirect tag dynamic must use the resolved indirect enum'
    Assert-Equal "$($calls[2].Property):$($calls[2].Type)" 'Height:21' 'VBS dynamic must use the resolved VBS enum'
    Assert-Equal $calls[2].Source $null 'Script dynamics must not pass SourceCode to CreateDynamic'
    Assert-Equal "$($calls[3].Property):$($calls[3].Type)" 'Width:22' 'C dynamic must use the resolved C enum'
    Assert-Equal (Get-FakeProperty 'rectA' 'Top').LastDynamic.CycleType 102 'Tag cycle must use the resolved variable-cycle enum'
    $vbsDynamic = (Get-FakeProperty 'rectB' 'Height').LastDynamic
    Assert-Equal $vbsDynamic.Trigger.Type 301 'Standard-cycle trigger enum'
    Assert-Equal $vbsDynamic.Trigger.CycleType 202 'Trigger cycle enum'
    Assert-Equal $vbsDynamic.Trigger.Name 'Trigger1' 'Trigger name'
    Assert-Equal $outcome.Report.Results[2].Compiled $true 'Compiled must be reported'
    Assert-Equal $outcome.Report.Results[2].ReadbackVerified $true 'Script readback must be verified'
    $pictureTrigger = (Get-FakeProperty 'rectB' 'Width').LastDynamic.Trigger
    Assert-Equal $pictureTrigger.Type 302 'Picture-cycle trigger enum'
    Assert-Equal $pictureTrigger.CycleType 0 'A picture cycle must not set a cycle time'
    $connection = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.Entries[0]
    Assert-Equal "$($connection.SourceLink.Type):$($connection.SourceLink.ObjectName):$($connection.SourceLink.AutomationName)" '401:rectA:Top' 'Source link'
    Assert-Equal "$($connection.DestinationLink.Type):$($connection.DestinationLink.ObjectName):$($connection.DestinationLink.AutomationName)" '402:rectB:Left' 'Destination link'
    Assert-ConnectionCleanup
    $stateTypes = @('Top', 'Left') | ForEach-Object { (Get-FakeProperty 'rectA' $_).DynamicStateType }
    Assert-Equal ($stateTypes -join ',') '1,1' 'Both tag properties must now report a dynamic'

    Initialize-EventObjects
    $deferredBatch = New-DynamicManifest @((New-TagDynamic 'rectA' 'Left' 'tag' 'NotCreatedYet'))
    $path = Save-DynamicPreflight $deferredBatch
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $deferredBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; AllowUnresolvedTagDependencies = $true; AcceptUnverifiedDynamics = $true }
    Assert-Equal $outcome.Error $null 'An explicit deferred dependency must permit configuration'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'DeferredByOperator' 'Deferred tags must never be described as verified'
    Assert-Equal $outcome.Report.RuntimeVerified $false 'Deferred configuration is not Runtime verification'
    Assert-Equal $outcome.Report.Results[0].ReadbackVerified $true 'Deferred dependencies must not bypass readback'
    Assert-Equal (Get-FakeProperty 'rectA' 'Left').LastDynamic.VarName 'NotCreatedYet' 'The requested unresolved tag name must be retained'
    Assert-ConnectionCleanup
    Reset-FakeObservations
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $deferredBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $path; AllowUnresolvedTagDependencies = $true; AcceptUnverifiedDynamics = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'Deferred tags must not bypass stale-snapshot protection'
    Assert-NoDynamicMutations

    Initialize-EventObjects
    $eventPath = Save-OfflinePreflight $eventBatch
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $eventBatch; ConfirmedPictureName = 'Process.pdl'; ApprovedPreflightPath = $eventPath; AllowUnresolvedTagDependencies = $true }
    Assert-Equal $outcome.Error $null 'Schema 2 must also support explicit deferred dependencies'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'DeferredByOperator' 'Schema 2 must report deferred dependencies honestly'
    Assert-Equal $outcome.Report.Succeeded 2 'Deferred event configuration must still verify both actions'
    Assert-ConnectionCleanup

    Initialize-EventObjects
    $noTagBatch = New-DynamicManifest @((New-ScriptDynamic 'rectB' 'Height' 'C' 'windowCycle'))
    $path = Save-DynamicPreflight $noTagBatch
    $outcome = Invoke-DynamicExecution -Json $noTagBatch -ApprovedPath $path -SkipTags
    Assert-Equal $outcome.Error $null 'A tag-free batch must not need tag confirmation'
    Assert-Equal $outcome.Report.TagDependenciesVerification 'NoneDeclared' 'A tag-free batch declares no tags'
    Assert-Equal $script:DynamicCreations 1 'A tag-free C dynamic must be created once'

    $failures = [ordered]@{
        'CreateDynamic throws' = @{ Mode = 'throw'; Operation = (New-TagDynamic 'rectA' 'Top'); Message = '*Simulated CreateDynamic failure*'; Created = $false }
        'CreateDynamic returns null' = @{ Mode = 'null'; Operation = (New-TagDynamic 'rectA' 'Top'); Message = '*did not return the tag trigger*'; Created = $false }
        'tag readback differs' = @{ Mode = 'wrongTag'; Operation = (New-TagDynamic 'rectA' 'Top'); Message = '*VarName*'; Created = $true }
        'script not compiled' = @{ Mode = 'noCompile'; Operation = (New-ScriptDynamic 'rectA' 'Top'); Message = '*Compiled=False*'; Created = $true }
        'wrong script language' = @{ Mode = 'wrongType'; Operation = (New-ScriptDynamic 'rectA' 'Top'); Message = '*ScriptType*'; Created = $true }
        'source readback differs' = @{ Mode = 'driftSource'; Operation = (New-ScriptDynamic 'rectA' 'Top'); Message = '*SourceCode differs*'; Created = $true }
    }
    foreach ($label in $failures.Keys) {
        $case = $failures[$label]
        Initialize-EventObjects
        $failBatch = New-DynamicManifest @($case.Operation, (New-TagDynamic 'rectB' 'Top' 'tag' 'Later'))
        (Get-FakeProperty 'rectA' 'Top').CreateMode = $case.Mode
        $path = Save-DynamicPreflight $failBatch
        $outcome = Invoke-DynamicExecution -Json $failBatch -ApprovedPath $path
        Assert-Equal $outcome.Report.Status 'Failed' "A dynamic failure must fail the batch: $label"
        Assert-Like $outcome.Report.Results[0].Error $case.Message "The failure must be reported: $label"
        Assert-Equal $outcome.Report.Results[0].MutationAttempted $true "A failed write must be flagged as attempted: $label"
        Assert-Equal $outcome.Report.Results[0].DynamicCreated $case.Created "DynamicCreated must reflect what WinCC returned: $label"
        Assert-Equal $outcome.Report.Results[1].Status 'NotRun' "Later operations must not run after a failure: $label"
        Assert-Equal $outcome.Report.NeedsReview $true "A failed write needs operator review: $label"
        Assert-Equal $script:DynamicCreations 1 "No second dynamic may be created after a failure: $label"
        Assert-ConnectionCleanup
    }
    foreach ($fault in @('ReturnNull', 'FailCreate', 'LinkDrift')) {
        Initialize-EventObjects
        $connectionBatch = New-DynamicManifest @((New-DirectConnection))
        $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events.Items[1].Actions.$fault = $true
        $path = Save-DynamicPreflight $connectionBatch
        $outcome = Invoke-DynamicExecution -Json $connectionBatch -ApprovedPath $path
        Assert-Equal $outcome.Report.Status 'Failed' "A direct-connection fault must fail the batch: $fault"
        Assert-Equal $outcome.Report.Results[0].MutationAttempted $true "The attempt must be recorded: $fault"
        Assert-Equal $outcome.Report.NeedsReview $true "The picture needs review: $fault"
    }

    Initialize-EventObjects
    $connectionBatch = New-DynamicManifest @((New-DirectConnection))
    $path = Save-DynamicPreflight $connectionBatch
    $racedEvents = $script:FakeApp.ActiveDocument.HMIObjects.Items['rectA'].Events
    $racedEvents.BeforeLookup = {
        param($events)
        if ($events.Lookups -eq 3) {
            [void]$events.Items[1].Actions.AddAction(47)
        }
    }
    $outcome = Invoke-DynamicExecution -Json $connectionBatch -ApprovedPath $path
    Assert-Equal $outcome.Report.Status 'Failed' 'A change between the execution preflight and the write must stop the operation'
    Assert-Like $outcome.Report.Results[0].Error '*changed after preflight*' 'The per-operation drift check must name the cause'
    Assert-Equal $outcome.Report.Results[0].MutationAttempted $false 'No write may follow a detected change'
    Assert-Equal $script:ActionCreations 1 'Only the simulated concurrent action may exist'

    Reset-FakeWinCC
    $documentation = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\references\dynamics-connections.md') -Raw -Encoding UTF8
    $example = [regex]::Match($documentation, '(?s)```json\s*(.*?)```')
    Assert-Equal $example.Success $true 'The schema 3 documentation must contain a JSON example'
    $outcome = Invoke-OfflineExecutor @{ ManifestJson = $example.Groups[1].Value; ValidateOnly = $true }
    Assert-Equal $outcome.Error $null 'The actual documented schema 3 example must validate'
    Assert-Equal $script:Connections 0 'Documentation example validation must remain offline'

    # ---- Picture save: -SavePicture ----
    $saveFolder = Join-Path $script:FixtureDirectory 'GraCS'
    [void](New-Item -ItemType Directory -Path $saveFolder)
    $savedFile = Join-Path $saveFolder 'Process.pdl'

    function Initialize-SaveFixture {
        param([string]$Fault = '', [object]$Modified = $true)

        Reset-FakeWinCC
        Set-Content -LiteralPath $savedFile -Value 'original'
        $document = $script:FakeApp.ActiveDocument
        $document.Name = 'Process.pdl'
        $document.Path = $saveFolder
        $script:FakeApp.ApplicationDataPath = $saveFolder + '\'
        $document.Modified = $Modified
        $document.Fault = $Fault
        $original = Get-Item -LiteralPath $savedFile
        $original.LastWriteTimeUtc = [datetime]::UtcNow.AddMinutes(-10)
        foreach ($leftover in @('NewOne.pdl', 'Existing.pdl')) {
            Remove-Item -LiteralPath (Join-Path $saveFolder $leftover) -Force -ErrorAction SilentlyContinue
        }
    }

    function Invoke-SavePicture {
        param([hashtable]$Parameters)

        $base = @{ SavePicture = $true; ConfirmedPictureName = 'Process.pdl' }
        foreach ($key in $Parameters.Keys) { $base[$key] = $Parameters[$key] }
        return Invoke-OfflineExecutor $base
    }

    function Assert-SaveCleanup {
        $document = $script:FakeApp.ActiveDocument
        foreach ($reference in @($document, $script:FakeApp)) {
            $count = @($script:Released | Where-Object { [object]::ReferenceEquals($_, $reference) }).Count
            Assert-Equal $count 1 'The save session must release the document and application once each'
        }
    }

    Initialize-SaveFixture
    foreach ($parameters in @(
        @{ WhatIf = $true },
        @{ WhatIf = $true; SavePath = (Join-Path $saveFolder 'Process.pdl') },
        @{ WhatIf = $true; ConfirmedPictureName = $null }
    )) {
        $outcome = Invoke-SavePicture $parameters
        Assert-Equal $outcome.Error $null 'WhatIf must not fail or require confirmation'
        Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf must not save'
        Assert-Equal $script:Connections 0 'WhatIf must never connect'
        Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 0 'WhatIf must not call Save'
    }

    $invalidSaves = [ordered]@{
        'missing picture name' = @{ ConfirmedPictureName = $null; AcceptUnverifiedSave = $true }
        'picture name with ..' = @{ ConfirmedPictureName = '..\Process.pdl'; AcceptUnverifiedSave = $true }
        'picture name with a wildcard' = @{ ConfirmedPictureName = 'Sub\Pro*.pdl'; AcceptUnverifiedSave = $true }
        'picture name that ends in a folder separator' = @{ ConfirmedPictureName = 'Sub\'; AcceptUnverifiedSave = $true }
        'relative path with ..' = @{ SavePath = '..\Process.pdl'; AcceptUnverifiedSave = $true }
        'relative path with a dot segment' = @{ SavePath = '.\Process.pdl'; AcceptUnverifiedSave = $true }
        'relative path with an empty segment' = @{ SavePath = 'Sub\\Process.pdl'; AcceptUnverifiedSave = $true }
        'relative path with a drive letter' = @{ SavePath = 'C:Process.pdl'; AcceptUnverifiedSave = $true }
        'relative path with a wildcard' = @{ SavePath = 'Sub\Pro*.pdl'; AcceptUnverifiedSave = $true }
        'relative path with another extension' = @{ SavePath = 'Sub\Process.txt'; AcceptUnverifiedSave = $true }
        'relative path without a file name' = @{ SavePath = 'Sub\'; AcceptUnverifiedSave = $true }
        'drive-relative path' = @{ SavePath = '\GraCS\Process.pdl'; AcceptUnverifiedSave = $true }
        'server without share' = @{ SavePath = '\\server\Process.pdl'; AcceptUnverifiedSave = $true }
        'wrong extension' = @{ SavePath = (Join-Path $saveFolder 'Process.txt'); AcceptUnverifiedSave = $true }
        'wildcard' = @{ SavePath = (Join-Path $saveFolder 'Pro*.pdl'); AcceptUnverifiedSave = $true }
        'empty save path' = @{ SavePath = ''; AcceptUnverifiedSave = $true }
        'acknowledgement on preflight' = @{ PreflightOnly = $true; AcceptUnverifiedSave = $true }
        'no acknowledgement' = @{}
        'property parameter' = @{ Properties = @{ Height = 10 }; AcceptUnverifiedSave = $true }
        'manifest parameter' = @{ ManifestJson = $batch; AcceptUnverifiedSave = $true }
    }
    foreach ($label in $invalidSaves.Keys) {
        Initialize-SaveFixture
        $outcome = Invoke-SavePicture $invalidSaves[$label]
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) {
            throw "An invalid save request was accepted: $label"
        }
        Assert-Equal $script:Connections 0 "Invalid save request '$label' must fail before connecting"
        Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 0 "Invalid save request '$label' must not save"
    }

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ PreflightOnly = $true }
    Assert-Equal $outcome.Error $null 'A clean in-place preflight must pass'
    Assert-Equal $outcome.Report.Status 'Preflighted' 'Preflight must report Preflighted'
    Assert-Equal $outcome.Report.SaveMode 'Save' 'No -SavePath saves under the current name'
    Assert-Equal $outcome.Report.TargetPath $savedFile 'The target is the picture file in its own folder'
    Assert-Equal $outcome.Report.TargetExistedBefore $true 'The existing file is reported'
    Assert-Equal $outcome.Report.DocumentName 'Process.pdl' 'The document name is shown for review'
    Assert-Equal $outcome.Report.ModifiedBefore $true 'The modified flag is shown for review'
    Assert-Equal $outcome.Report.Saved $false 'Preflight must not claim a save'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 0 'Preflight must not call Save'
    Assert-Equal (Get-Content -LiteralPath $savedFile -Raw).Trim() 'original' 'Preflight must not touch the file'
    Assert-SaveCleanup

    Initialize-SaveFixture
    Set-StrictMode -Version 2.0
    try {
        $outcome = Invoke-SavePicture @{ AcceptUnverifiedSave = $true }
    }
    finally {
        Set-StrictMode -Off
    }
    Assert-Equal $outcome.Error $null 'An acknowledged in-place save must succeed (caller strict mode on)'
    Assert-Equal $outcome.Report.Status 'Saved' 'The save must report Saved'
    Assert-Equal $outcome.Report.Saved $true 'Saved is true only after the file is verified'
    Assert-Equal $outcome.Report.FileVerified $true 'The file on disk must be verified'
    Assert-Equal $outcome.Report.ModifiedAfter $false 'The picture must no longer be modified'
    Assert-Equal $outcome.Report.IdentityReadback $true 'The name and folder read back unchanged'
    Assert-Equal $outcome.Report.NeedsReview $true 'A write needs operator review'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 1 'Exactly one Save call'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 'In-place saving never calls SaveAs'
    if ((Get-Content -LiteralPath $savedFile -Raw).Trim() -eq 'original') {
        throw 'The in-place save must rewrite the file.'
    }
    Assert-Equal ([string]::IsNullOrWhiteSpace($outcome.Report.BackupPath)) $false 'In-place save must record a BackupPath'
    Assert-Equal (Test-Path -LiteralPath $outcome.Report.BackupPath) $true 'Pre-modification backup file must exist'
    Assert-Equal (Get-Content -LiteralPath $outcome.Report.BackupPath -Raw).Trim() 'original' 'Pre-modification backup must contain original content'
    Assert-Equal $script:Connections 1 'One attachment per save'
    Assert-SaveCleanup

    $inPlaceRefusals = [ordered]@{
        'other picture is open under that name' = @{ Setup = { $script:FakeApp.ActiveDocument.Name = 'Other.pdl' }; Message = '*No open picture is named*' }
        'document has no folder' = @{ Setup = { $script:FakeApp.ActiveDocument.Path = '' }; Message = '*no stored location*' }
        'unsaved picture reports only its name' = @{ Setup = { $script:FakeApp.ActiveDocument.Name = 'Process'; $script:FakeApp.ActiveDocument.Path = 'Process' }; Message = '*no stored location*' }
        'file does not exist' = @{ Setup = { Remove-Item -LiteralPath $savedFile -Force }; Message = '*does not exist*' }
    }
    foreach ($label in $inPlaceRefusals.Keys) {
        Initialize-SaveFixture
        & $inPlaceRefusals[$label].Setup
        $outcome = Invoke-SavePicture @{ AcceptUnverifiedSave = $true }
        Assert-Equal $outcome.Report.Status 'Failed' "An in-place save must be refused: $label"
        Assert-Like $outcome.Report.Error $inPlaceRefusals[$label].Message "The refusal must name the cause: $label"
        Assert-Equal $outcome.Report.MutationAttempted $false "No write may be attempted: $label"
        Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 0 "Save must not be called: $label"
        Assert-SaveCleanup
    }
    Initialize-SaveFixture
    $script:FakeApp.Documents.List = @()
    $outcome = Invoke-SavePicture @{ AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A picture that is not open must fail'
    Assert-Like $outcome.Report.Error '*No open picture is named*' 'The failure must say the picture is not open'
    Assert-Equal @($script:Released | Where-Object { [object]::ReferenceEquals($_, $script:FakeApp) }).Count 1 'The application must be released'

    $newFile = Join-Path $saveFolder 'NewOne.pdl'
    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = $newFile; PreflightOnly = $true }
    Assert-Equal $outcome.Report.Status 'Preflighted' 'A SaveAs preflight to a free name must pass'
    Assert-Equal $outcome.Report.SaveMode 'SaveAs' 'A -SavePath saves under a new name'
    Assert-Equal $outcome.Report.TargetExistedBefore $false 'A free target is reported'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 'Preflight must not call SaveAs'
    Assert-Equal (Test-Path -LiteralPath $newFile) $false 'Preflight must not create the file'

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = $newFile; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'A SaveAs to a free name must succeed'
    Assert-Equal $outcome.Report.Status 'Saved' 'The SaveAs must report Saved'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 1 'Exactly one SaveAs call'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls[0] $newFile 'SaveAs receives the absolute path, not a bare name'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 0 'SaveAs never calls Save'
    Assert-Equal (Test-Path -LiteralPath $newFile) $true 'The new file must exist'
    Assert-Equal $outcome.Report.IdentityReadback $true 'The document must read back under its new name and folder'
    Assert-Equal (Get-Content -LiteralPath $savedFile -Raw).Trim() 'original' 'The original picture file must stay untouched'
    Assert-SaveCleanup

    Initialize-SaveFixture
    Set-Content -LiteralPath (Join-Path $saveFolder 'Existing.pdl') -Value 'keep me'
    $existingPath = Join-Path $saveFolder 'Existing.pdl'
    foreach ($mode in @('preflight', 'execute')) {
        $parameters = @{ SavePath = $existingPath }
        if ($mode -eq 'preflight') { $parameters.PreflightOnly = $true } else { $parameters.AcceptUnverifiedSave = $true }
        $outcome = Invoke-SavePicture $parameters
        Assert-Equal $outcome.Report.Status 'Failed' "An existing target must be refused without -AllowOverwrite: $mode"
        Assert-Like $outcome.Report.Error '*already exists*' "The refusal must name the cause: $mode"
        Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 "SaveAs must not be called: $mode"
        Assert-Equal (Get-Content -LiteralPath $existingPath -Raw).Trim() 'keep me' "The existing file must be untouched: $mode"
        Initialize-SaveFixture
        Set-Content -LiteralPath $existingPath -Value 'keep me'
    }
    $outcome = Invoke-SavePicture @{ SavePath = $existingPath; AllowOverwrite = $true; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'An explicit overwrite must succeed'
    Assert-Equal $outcome.Report.TargetExistedBefore $true 'The overwritten file is reported'
    Assert-Equal $outcome.Report.OverwriteAllowed $true 'The overwrite switch is reported'
    if ((Get-Content -LiteralPath $existingPath -Raw).Trim() -eq 'keep me') {
        throw 'An allowed overwrite must replace the file.'
    }
    Assert-Equal ([string]::IsNullOrWhiteSpace($outcome.Report.BackupPath)) $false 'Overwritten file must record a BackupPath'
    Assert-Equal (Test-Path -LiteralPath $outcome.Report.BackupPath) $true 'Pre-overwrite backup file must exist'
    Assert-Equal (Get-Content -LiteralPath $outcome.Report.BackupPath -Raw).Trim() 'keep me' 'Pre-overwrite backup must contain original content'

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = (Join-Path $saveFolder 'nope\X.pdl'); AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A missing folder must be refused'
    Assert-Like $outcome.Report.Error '*not created automatically*' 'The refusal must say folders are not created'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 'SaveAs must not be called for a missing folder'

    Initialize-SaveFixture
    $script:FakeApp.ActiveDocument.Name = 'NewPdl1'
    $script:FakeApp.ActiveDocument.Path = ''
    $outcome = Invoke-SavePicture @{ ConfirmedPictureName = 'NewPdl1'; SavePath = $newFile; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'A new unsaved picture without a folder must be savable with -SavePath'
    Assert-Equal $outcome.Report.DocumentName 'NewPdl1' 'The previous name is reported'
    Assert-Equal $outcome.Report.IdentityReadback $true 'The new picture must read back under its saved name'

    $saveFailures = [ordered]@{
        'Save throws' = @{ Fault = 'saveThrows'; Parameters = @{}; Message = '*Simulated Save failure*' }
        'SaveAs throws' = @{ Fault = 'saveAsThrows'; Parameters = @{ SavePath = $newFile }; Message = '*Simulated SaveAs failure*' }
        'no file written' = @{ Fault = 'noFile'; Parameters = @{ SavePath = $newFile }; Message = '*does not exist or is empty*' }
        'empty file written' = @{ Fault = 'emptyFile'; Parameters = @{ SavePath = $newFile }; Message = '*does not exist or is empty*' }
        'still modified' = @{ Fault = 'stillModified'; Parameters = @{}; Message = '*still reports Modified*' }
        'file unchanged' = @{ Fault = 'unchanged'; Parameters = @{}; Message = '*did not change*' }
    }
    foreach ($label in $saveFailures.Keys) {
        $case = $saveFailures[$label]
        Initialize-SaveFixture -Fault $case.Fault
        $parameters = @{ AcceptUnverifiedSave = $true }
        foreach ($key in $case.Parameters.Keys) { $parameters[$key] = $case.Parameters[$key] }
        $outcome = Invoke-SavePicture $parameters
        Assert-Equal $outcome.Report.Status 'Failed' "A save failure must fail the run: $label"
        Assert-Like $outcome.Report.Error $case.Message "The failure must be reported: $label"
        Assert-Equal $outcome.Report.MutationAttempted $true "The attempt must be recorded: $label"
        Assert-Equal $outcome.Report.NeedsReview $true "The operator must review: $label"
        Assert-Equal $outcome.Report.Saved $false "A failed save must never claim Saved: $label"
        Assert-SaveCleanup
    }

    Initialize-SaveFixture -Fault 'unchanged' -Modified $false
    $outcome = Invoke-SavePicture @{ AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'An unmodified picture whose file stays the same is not an error'
    Assert-Equal $outcome.Report.Saved $true 'An unchanged file of an unmodified picture still verifies'

    Initialize-SaveFixture -Fault 'noRename'
    $outcome = Invoke-SavePicture @{ SavePath = $newFile; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Saved' 'The file on disk decides success'
    Assert-Equal $outcome.Report.IdentityReadback $false 'A document that does not report the new name must be flagged for review'

    # Observed on V8.0 Upd9: Document.Path is the full file path of a saved picture.
    Initialize-SaveFixture
    $script:FakeApp.ActiveDocument.Path = $savedFile
    $outcome = Invoke-SavePicture @{ AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'An in-place save must work when Path is the picture file itself'
    Assert-Equal $outcome.Report.TargetPath $savedFile 'The target is the file named by Path, not Path\Name'
    Assert-Equal $outcome.Report.Saved $true 'The save is verified on disk'
    Assert-Equal $outcome.Report.IdentityReadback $true 'A Path equal to the target file counts as the same location'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 1 'Exactly one Save call'

    # Observed: SaveAs returned E_FAIL although the file was written.
    foreach ($case in @(
        @{ Label = 'SaveAs'; Parameters = @{ SavePath = $newFile } },
        @{ Label = 'Save'; Parameters = @{} }
    )) {
        Initialize-SaveFixture -Fault 'throwsAfterWrite'
        $parameters = @{ AcceptUnverifiedSave = $true }
        foreach ($key in $case.Parameters.Keys) { $parameters[$key] = $case.Parameters[$key] }
        $outcome = Invoke-SavePicture $parameters
        Assert-Equal $outcome.Report.Status 'Failed' "A COM error is never reported as success: $($case.Label)"
        Assert-Equal $outcome.Report.Saved $false "Saved stays false after a COM error: $($case.Label)"
        Assert-Equal $outcome.Report.FileFoundAfterError $true "The disk must be checked after a COM error: $($case.Label)"
        Assert-Like $outcome.Report.Error '*may have written it*' "The report must say the file exists: $($case.Label)"
        Assert-Like $outcome.Report.Error '*Simulated E_FAIL*' "The original COM error must stay visible: $($case.Label)"
    }
    Initialize-SaveFixture -Fault 'saveAsThrows'
    $outcome = Invoke-SavePicture @{ SavePath = $newFile; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.FileFoundAfterError $false 'A COM error without a file must say so'
    Assert-Like $outcome.Report.Error '*does not exist afterwards*' 'The report must say no file was written'

    # A name relative to GraCS (folder\Name.Pdl): no absolute path is passed; the executor completes it with the GraCS folder
    # of the editor (Application.ApplicationDataPath, observed to return the project's local GraCS folder).
    $subFolder = Join-Path $saveFolder 'Sub'
    [void](New-Item -ItemType Directory -Path $subFolder -Force)
    foreach ($leftover in @((Join-Path $saveFolder 'NewRel.pdl'), (Join-Path $subFolder 'NewRel.pdl'))) { Remove-Item -LiteralPath $leftover -Force -ErrorAction SilentlyContinue }

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'Sub/NewRel.pdl'; PreflightOnly = $true }
    Assert-Equal $outcome.Report.Status 'Preflighted' 'A relative SaveAs preflight must pass'
    Assert-Equal $outcome.Report.SaveMode 'SaveAs' 'A relative -SavePath is a SaveAs'
    Assert-Equal $outcome.Report.TargetName 'Sub\NewRel.pdl' 'The relative name is normalized to backslashes'
    Assert-Equal $outcome.Report.PictureFolder ($saveFolder + '\') 'The GraCS folder is read from the editor'
    Assert-Equal $outcome.Report.TargetPath (Join-Path $subFolder 'NewRel.pdl') 'The full target path is shown for review'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 'Preflight must not call SaveAs'

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'Sub\NewRel.pdl'; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'A SaveAs by a name relative to GraCS must succeed'
    Assert-Equal $outcome.Report.Status 'Saved' 'The relative SaveAs must report Saved'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 1 'Exactly one SaveAs call'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls[0] (Join-Path $subFolder 'NewRel.pdl') 'SaveAs receives the completed full local path'
    Assert-Equal (Test-Path -LiteralPath (Join-Path $subFolder 'NewRel.pdl')) $true 'The file is in the named subfolder of GraCS'
    Assert-Equal $outcome.Report.IdentityReadback $true 'The document reads back under the new file'
    Assert-Equal $outcome.Report.FileVerified $true 'The file is verified on disk'
    Assert-Equal $outcome.Report.DocumentNameAfter 'Sub\NewRel.pdl' 'After SaveAs Document.Name carries the folder, as observed on the target'

    # A document that reads back with the bare file name does not match a target in a subfolder: flagged, not trusted.
    Remove-Item -LiteralPath (Join-Path $subFolder 'NewRel.pdl') -Force -ErrorAction SilentlyContinue
    Initialize-SaveFixture -Fault 'bareName'
    $outcome = Invoke-SavePicture @{ SavePath = 'Sub\NewRel.pdl'; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Saved' 'The file on disk decides success'
    Assert-Equal $outcome.Report.IdentityReadback $false 'A name that lost its folder must be flagged for review'
    Remove-Item -LiteralPath (Join-Path $subFolder 'NewRel.pdl') -Force -ErrorAction SilentlyContinue
    Initialize-SaveFixture

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewRel.pdl'; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Saved' 'A bare relative name is a picture directly in GraCS'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls[0] (Join-Path $saveFolder 'NewRel.pdl') 'A bare name lands directly in the GraCS folder'

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NoSuchFolder\NewRel.pdl'; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A missing subfolder must be refused'
    Assert-Like $outcome.Report.Error '*not created automatically*' 'The refusal says folders are not created'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 'SaveAs must not be called for a missing subfolder'

    foreach ($mode in @('refused', 'allowed')) {
        Initialize-SaveFixture
        Set-Content -LiteralPath (Join-Path $subFolder 'NewRel.pdl') -Value 'keep me'
        $parameters = @{ SavePath = 'Sub\NewRel.pdl'; AcceptUnverifiedSave = $true }
        if ($mode -eq 'allowed') { $parameters.AllowOverwrite = $true }
        $outcome = Invoke-SavePicture $parameters
        if ($mode -eq 'refused') {
            Assert-Equal $outcome.Report.Status 'Failed' 'An existing relative target must be refused without -AllowOverwrite'
            Assert-Like $outcome.Report.Error '*already exists*' 'The refusal names the cause'
            Assert-Equal (Get-Content -LiteralPath (Join-Path $subFolder 'NewRel.pdl') -Raw).Trim() 'keep me' 'The existing file is untouched'
        }
        else {
            Assert-Equal $outcome.Report.Status 'Saved' 'An explicit overwrite of a relative target succeeds'
            Assert-Equal $outcome.Report.TargetExistedBefore $true 'The overwritten file is reported'
        }
    }
    Remove-Item -LiteralPath (Join-Path $subFolder 'NewRel.pdl') -Force -ErrorAction SilentlyContinue

    # No usable GraCS folder from the editor: nothing is guessed and nothing is written.
    foreach ($bad in @('', 'GraCS', 'C:\Project\GraCS\Process.pdl')) {
        Initialize-SaveFixture
        $script:FakeApp.ApplicationDataPath = $bad
        $outcome = Invoke-SavePicture @{ SavePath = 'NewRel.pdl'; AcceptUnverifiedSave = $true }
        Assert-Equal $outcome.Report.Status 'Failed' "An unusable ApplicationDataPath must fail: '$bad'"
        Assert-Like $outcome.Report.Error '*ApplicationDataPath*absolute -SavePath*' "The failure says what to do: '$bad'"
        Assert-Equal $outcome.Report.MutationAttempted $false "Nothing is written: '$bad'"
        Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls.Count 0 "SaveAs is not called: '$bad'"
    }
    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'Sub\NewRel.pdl'; WhatIf = $true }
    Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf with a relative name must not run'
    Assert-Equal $outcome.Report.TargetName 'Sub\NewRel.pdl' 'WhatIf shows the relative name'
    Assert-Equal $script:Connections 0 'WhatIf must not connect'

    # -CreateFolder: only the missing folders of a name relative to GraCS, only inside GraCS, only when asked.
    $newDeep = Join-Path $saveFolder 'NewGR'
    Remove-Item -LiteralPath $newDeep -Recurse -Force -ErrorAction SilentlyContinue
    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture1.pdl'; PreflightOnly = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A missing folder is refused without -CreateFolder (preflight)'
    Assert-Like $outcome.Report.Error '*-CreateFolder*' 'The refusal names the switch'
    Assert-Equal (Test-Path -LiteralPath $newDeep) $false 'Nothing is created without -CreateFolder'

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture1.pdl'; PreflightOnly = $true; CreateFolder = $true }
    Assert-Equal $outcome.Report.Status 'Preflighted' 'The preflight accepts a missing folder when -CreateFolder is given'
    Assert-Equal $outcome.Report.FolderMissing $true 'The preflight reports that the folder is missing'
    Assert-Equal $outcome.Report.FolderCreated $false 'A preflight creates nothing'
    Assert-Equal $outcome.Report.CreateFolderAllowed $true 'The switch is reported'
    Assert-Equal (Test-Path -LiteralPath $newDeep) $false 'The preflight leaves the file system alone'
    Assert-Equal $outcome.Report.MutationAttempted $false 'A preflight attempts no mutation'

    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture1.pdl'; CreateFolder = $true; ConfirmSave = $true }
    Assert-Equal $outcome.Error $null 'A SaveAs into a new folder must succeed with -CreateFolder'
    Assert-Equal $outcome.Report.Status 'Saved' 'The save reports Saved'
    Assert-Equal $outcome.Report.FolderCreated $true 'The created folder is reported'
    Assert-Equal $outcome.Report.NeedsReview $true 'A created folder needs review'
    Assert-Equal (Test-Path -LiteralPath $newDeep -PathType Container) $true 'The folder exists'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveAsCalls[0] (Join-Path $newDeep 'Picture1.pdl') 'SaveAs gets the file in the new folder'
    Assert-Equal (Test-Path -LiteralPath (Join-Path $newDeep 'Picture1.pdl')) $true 'The file is in the new folder'

    # An existing folder is not "created": no change reported.
    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture2.pdl'; CreateFolder = $true; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Saved' 'Saving into an existing folder works with -CreateFolder'
    Assert-Equal $outcome.Report.FolderMissing $false 'The folder was not missing'
    Assert-Equal $outcome.Report.FolderCreated $false 'Nothing was created'

    # Several levels.
    Remove-Item -LiteralPath $newDeep -Recurse -Force
    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Level2\Level3\Deep.pdl'; CreateFolder = $true; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Saved' 'Several missing levels are created'
    Assert-Equal (Test-Path -LiteralPath (Join-Path $newDeep 'Level2\Level3\Deep.pdl')) $true 'The file is at the deepest level'
    Remove-Item -LiteralPath $newDeep -Recurse -Force

    # The folder is created before SaveAs, so a failing SaveAs leaves it: it is reported.
    Initialize-SaveFixture -Fault 'saveAsThrows'
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture3.pdl'; CreateFolder = $true; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A failing SaveAs fails the run'
    Assert-Equal $outcome.Report.FolderCreated $true 'The folder that was created is still reported'
    Assert-Equal $outcome.Report.NeedsReview $true 'The operator must review the leftover folder'
    Remove-Item -LiteralPath $newDeep -Recurse -Force -ErrorAction SilentlyContinue

    # The GraCS folder itself is never created.
    Initialize-SaveFixture
    $script:FakeApp.ApplicationDataPath = Join-Path $script:FixtureDirectory 'NoGraCS\'
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture4.pdl'; CreateFolder = $true; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A missing GraCS folder is refused'
    Assert-Like $outcome.Report.Error '*GraCS folder*does not exist*never created*' 'The refusal names the GraCS folder'
    Assert-Equal (Test-Path -LiteralPath (Join-Path $script:FixtureDirectory 'NoGraCS')) $false 'The GraCS folder is not created'

    # -CreateFolder only goes with a relative -SavePath.
    foreach ($parameters in @(
        @{ CreateFolder = $true; AcceptUnverifiedSave = $true },
        @{ CreateFolder = $true; SavePath = (Join-Path $saveFolder 'Absolute.pdl'); AcceptUnverifiedSave = $true }
    )) {
        Initialize-SaveFixture
        $outcome = Invoke-SavePicture $parameters
        if ([string]::IsNullOrWhiteSpace($outcome.Error)) { throw '-CreateFolder without a relative -SavePath must be refused.' }
        Assert-Equal $script:Connections 0 '-CreateFolder misuse must fail before connecting'
    }
    Initialize-SaveFixture
    $outcome = Invoke-SavePicture @{ SavePath = 'NewGR\Picture1.pdl'; CreateFolder = $true; WhatIf = $true }
    Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf with -CreateFolder must not run'
    Assert-Equal (Test-Path -LiteralPath $newDeep) $false 'WhatIf creates nothing'

    # A folder-qualified picture name works for in-place saving and SaveAs (V8: the same name can exist in several folders).
    Initialize-SaveFixture
    $script:FakeApp.ActiveDocument.Name = 'Sub\Process.pdl'
    $script:FakeApp.ActiveDocument.Path = $savedFile
    $outcome = Invoke-SavePicture @{ ConfirmedPictureName = 'Sub\Process.pdl'; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Error $null 'An in-place save by a folder-qualified name must succeed'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 1 'Exactly one Save call'
    Initialize-SaveFixture
    $script:FakeApp.ActiveDocument.Name = 'Sub\Process.pdl'
    $outcome = Invoke-SavePicture @{ ConfirmedPictureName = 'Process.pdl'; AcceptUnverifiedSave = $true }
    Assert-Equal $outcome.Report.Status 'Failed' 'A bare name must not save a picture that lives in a subfolder'
    Assert-Equal $script:FakeApp.ActiveDocument.SaveCalls 0 'Nothing is saved for the wrong folder'

    if (-not ('WinCCGrafexe.TypeLibraryReader' -as [type])) {
        Add-Type -Path (Join-Path $PSScriptRoot '..\scripts\GrafexeTypeLibrary.cs')
    }
    $interopFailed = $false
    try {
        [void][WinCCGrafexe.TypeLibraryReader]::ReadConstants((New-Object object), @('hmiActionCreationTypeVBScript'))
    }
    catch {
        if ($_.Exception.GetBaseException() -isnot [System.InvalidCastException]) {
            throw
        }
        $interopFailed = $true
    }
    Assert-Equal $interopFailed $true 'The compiled helper must reject non-COM objects, not return invented constants'
}
finally {
    Remove-Item -LiteralPath $script:FixtureDirectory -Recurse -Force
}

'PASS: original schema 1/legacy regressions plus VBS/C event previews, inspection, approval, whole-batch preflight, conflict policies, replay protection, enum evidence, readback, partial failures, cleanup, and a 100-object single-connection batch; schema 3 property dynamics, script triggers and direct connections (validation, preflight, approval gates, execution, readback, drift and partial failures); picture save (-SavePicture: validation, preflight, in-place Save, SaveAs, overwrite refusal, disk verification, failures, cleanup); bounded retry of transient property-set errors (cast, message, busy; reporting; exhaustion; no retry for other errors or creation). No WinCC calls were made.'
