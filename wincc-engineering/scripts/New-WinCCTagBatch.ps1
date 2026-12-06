<#
Supported skill entry point for tag configuration; live WinCC compatibility is not yet verified.

Creates tags in WinCC Tag Management through the HMIGO class (manual pp. 3213-3230).
The operator-specified default ProgID is HMIGenObjects.HMIGO. Live compatibility remains unverified.

Modes
  (default)       Validate the manifest offline. No COM object is created.
  -PreflightOnly  Create the HMIGO object, resolve enums, list existing tags and connections. Creates nothing.
  -Execute        Preflight, then create the tags. Requires -ConfirmedProject and -AcceptUnverifiedHmigo.
  -ListTags       Read existing definitions. Requires -ConfirmedProject; optional -Filter.

Never deletes, overwrites or modifies an existing tag.
#>
[CmdletBinding(DefaultParameterSetName = 'File', SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'File')]
    [ValidateNotNullOrEmpty()]
    [string]$ManifestPath,

    [Parameter(Mandatory = $true, ParameterSetName = 'Json')]
    [ValidateNotNullOrEmpty()]
    [string]$ManifestJson,

    [Parameter(Mandatory = $true, ParameterSetName = 'List')]
    [switch]$ListTags,

    [Parameter(ParameterSetName = 'List')]
    [ValidateNotNullOrEmpty()]
    [string]$Filter = '*',

    [string]$ProgId = 'HMIGenObjects.HMIGO',
    [switch]$PreflightOnly,
    [switch]$Execute,
    [string]$ConfirmedProject,
    [switch]$AcceptUnverifiedHmigo
)

# Data types printed for CreateTag, p. 3224. The target type library is still the authority.
$script:TagTypes = @(
    'TAG_BINARY_TAG', 'TAG_SIGNED_8BIT_VALUE', 'TAG_UNSIGNED_8BIT_VALUE', 'TAG_SIGNED_16BIT_VALUE',
    'TAG_UNSIGNED_16BIT_VALUE', 'TAG_SIGNED_32BIT_VALUE', 'TAG_UNSIGNED_32BIT_VALUE',
    'TAG_FLOATINGPOINT_NUMBER_32BIT_IEEE_754', 'TAG_FLOATINGPOINT_NUMBER_64BIT_IEEE_754',
    'TAG_TEXT_TAG_8BIT_CHARACTER_SET', 'TAG_TEXT_TAG_16BIT_CHARACTER_SET', 'TAG_RAW_DATA_TYPE',
    'TAG_TEXT_REFERENCE', 'TAG_DATE_TIME'
)
$script:NumericTypes = @(
    'TAG_SIGNED_8BIT_VALUE', 'TAG_UNSIGNED_8BIT_VALUE', 'TAG_SIGNED_16BIT_VALUE', 'TAG_UNSIGNED_16BIT_VALUE',
    'TAG_SIGNED_32BIT_VALUE', 'TAG_UNSIGNED_32BIT_VALUE', 'TAG_FLOATINGPOINT_NUMBER_32BIT_IEEE_754',
    'TAG_FLOATINGPOINT_NUMBER_64BIT_IEEE_754'
)
$script:TextTypes = @('TAG_TEXT_TAG_8BIT_CHARACTER_SET', 'TAG_TEXT_TAG_16BIT_CHARACTER_SET')

function Assert-WinCCJsonFields {
    param([object]$Value, [string[]]$Allowed, [string]$Context)

    if ($null -eq $Value -or $Value -isnot [pscustomobject]) {
        throw "$Context must be a JSON object."
    }
    foreach ($field in $Value.PSObject.Properties) {
        if ($field.Name -notin $Allowed) {
            throw "Unknown field '$($field.Name)' in $Context."
        }
    }
}

function Assert-TagText {
    param([object]$Value, [string]$Description, [string]$Pattern)

    if ($Value -isnot [string] -or $Value -cnotmatch $Pattern) {
        throw "$Description is invalid."
    }
}

function ConvertTo-WinCCTagPlan {
    param([string]$Json)

    if (-not $Json.TrimStart().StartsWith('{')) {
        throw 'manifest must be a JSON object.'
    }
    $manifest = ConvertFrom-Json -InputObject $Json -ErrorAction Stop
    Assert-WinCCJsonFields $manifest @('schemaVersion', 'kind', 'project', 'tags') 'manifest'
    if ($manifest.schemaVersion -isnot [int] -or $manifest.schemaVersion -ne 1 -or $manifest.kind -cne 'hmigoTags') {
        throw "A tag manifest needs schemaVersion 1 and kind 'hmigoTags'."
    }
    # The name pattern is deliberately conservative; the manual does not list the characters WinCC forbids.
    Assert-TagText $manifest.project 'project' '^\S.{0,127}$'
    if ($manifest.tags -isnot [array] -or $manifest.tags.Count -eq 0) {
        throw 'tags must be a nonempty JSON array.'
    }
    $names = @{}
    $enums = @{ OBJECT_OPENED = $true; TAG_NAMES = $true }
    $tags = New-Object 'System.Collections.Generic.List[object]'
    foreach ($entry in $manifest.tags) {
        Assert-WinCCJsonFields $entry @('name', 'type', 'connection', 'address', 'group', 'start') 'tag'
        Assert-TagText $entry.name 'tag name' '^[A-Za-z_][A-Za-z0-9_]{0,127}$'
        if ($names.ContainsKey($entry.name)) {
            throw "Duplicate tag name '$($entry.name)' in the batch."
        }
        $names[$entry.name] = $true
        if ($entry.type -isnot [string] -or $entry.type -cnotin $script:TagTypes) {
            throw "type for '$($entry.name)' must be one of the HMIGO_TAG_TYPE names printed on p. 3224."
        }
        $connection = $null
        $address = $null
        $group = $null
        if ($null -ne $entry.PSObject.Properties['connection']) {
            Assert-TagText $entry.connection "connection for '$($entry.name)'" '^[^\x00-\x1F"'']{1,128}$'
            $connection = $entry.connection
            $enums['TAG_CONNECTIONS'] = $true
        }
        if ($null -ne $entry.PSObject.Properties['address']) {
            if ($null -eq $connection) {
                throw "address for '$($entry.name)' needs a connection; an internal tag has no PLC address."
            }
            Assert-TagText $entry.address "address for '$($entry.name)'" '^[^\x00-\x1F"'']{1,128}$'
            $address = $entry.address
        }
        if ($null -ne $entry.PSObject.Properties['group']) {
            Assert-TagText $entry.group "group for '$($entry.name)'" '^[A-Za-z_][A-Za-z0-9_]{0,127}$'
            $group = $entry.group
        }
        $hasStart = $null -ne $entry.PSObject.Properties['start']
        $start = $null
        if ($hasStart) {
            $start = $entry.start
            if ($entry.type -ceq 'TAG_BINARY_TAG') {
                if (($start -isnot [int] -and $start -isnot [long]) -or $start -notin @(0, 1)) {
                    throw "start for binary tag '$($entry.name)' must be the number 0 or 1 (not true/false, p. 3216)."
                }
            }
            elseif ($entry.type -cin $script:NumericTypes) {
                if ($start -isnot [int] -and $start -isnot [long] -and $start -isnot [double] -and $start -isnot [decimal]) {
                    throw "start for '$($entry.name)' must be a number."
                }
                if ($start -is [decimal]) {
                    $start = [double]$start
                }
            }
            elseif ($entry.type -cin $script:TextTypes) {
                if ($start -isnot [string]) {
                    throw "start for '$($entry.name)' must be a string."
                }
            }
            else {
                throw "start is not supported for type $($entry.type) ('$($entry.name)')."
            }
        }
        $enums[$entry.type] = $true
        $tags.Add([pscustomobject]@{
            Name = $entry.name; Type = $entry.type; Connection = $connection; Address = $address
            Group = $group; HasStart = $hasStart; Start = $start
        })
    }
    $required = [string[]]@($enums.Keys)
    [System.Array]::Sort($required, [System.StringComparer]::Ordinal)
    [pscustomobject]@{ Project = $manifest.project; RequiredEnums = $required; Tags = $tags.ToArray() }
}

# ---- COM backends: replaced by fakes in the offline test ----

function Assert-WinCCConfigurationStudioRunning {
    $processes = @(Get-Process -ErrorAction Stop | Where-Object {
        $_.ProcessName -in @('CCConfigStudio', 'CCConfigStudio_x64')
    })
    if ($processes.Count -eq 0) {
        throw 'CCConfigStudio.exe or CCConfigStudio_x64.exe is not running. Open Tag Management in the intended WinCC project, then retry.'
    }
}

function New-WinCCHmigoObject {
    param([string]$ProgId)

    if ($PSVersionTable.PSEdition -ne 'Desktop' -or [System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
        throw 'COM execution requires Windows PowerShell: powershell.exe -NoProfile -STA -File <script> ...'
    }
    try {
        $type = [System.Type]::GetTypeFromProgID($ProgId, $true)
        return [System.Activator]::CreateInstance($type)
    }
    catch {
        # Check if 32-bit / 64-bit mismatch (ProgID registered under WOW6432Node only)
        if ([Environment]::Is64BitProcess) {
            $wow64ClsidPath = 'HKLM:\SOFTWARE\Classes\WOW6432Node\CLSID'
            $foundIn32Bit = $false
            if (Test-Path $wow64ClsidPath) {
                $match = Get-ChildItem -Path $wow64ClsidPath -ErrorAction SilentlyContinue | Where-Object {
                    $p = Get-ItemProperty -Path $_.PSPath -ErrorAction SilentlyContinue
                    $s = Get-ItemProperty -Path (Join-Path $_.PSPath 'InprocServer32') -ErrorAction SilentlyContinue
                    ($p -and $p.ProgID -ieq $ProgId) -or ($s -and "$($s.'(default)')" -like '*HMIGenObjects*')
                } | Select-Object -First 1
                if ($match) { $foundIn32Bit = $true }
            }
            if ($foundIn32Bit) {
                throw "ProgID '$ProgId' was found only in 32-bit registry (WOW6432Node), but current PowerShell process is 64-bit. Please launch 32-bit Windows PowerShell: 'C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -STA -File ...'. Original error: $($_.Exception.Message)"
            }
        }
        throw
    }
}

function Get-WinCCHmigoConstants {
    param([object]$Hmigo, [string[]]$Names)

    if (-not ('WinCCGrafexe.TypeLibraryReader' -as [type])) {
        Add-Type -Path (Join-Path $PSScriptRoot 'GrafexeTypeLibrary.cs') -ErrorAction Stop
    }
    $values = [WinCCGrafexe.TypeLibraryReader]::ReadConstants($Hmigo, $Names)
    $constants = @{}
    foreach ($name in $Names) {
        $constants[$name] = $values[$name]
    }
    return $constants
}

function Get-WinCCHmigoList {
    param([object]$Hmigo, [int]$ListType, [string]$Filter)

    $list = $null
    [void]$Hmigo.ListTag($ListType, [ref]$list, $Filter)
    return @($list | ForEach-Object { [string]$_ })
}

function Invoke-WinCCHmigoCreateTag {
    param([object]$Hmigo, [string]$Name, [int]$Type, [object]$Connection, [object]$Address, [object]$Group)

    $arguments = New-Object 'System.Collections.Generic.List[object]'
    $arguments.Add($Name)
    $arguments.Add($Type)
    $optional = @($Connection, $Address, $Group)
    $last = -1
    for ($index = 0; $index -lt 3; $index++) {
        if ($null -ne $optional[$index]) { $last = $index }
    }
    for ($index = 0; $index -le $last; $index++) {
        $arguments.Add($(if ($null -eq $optional[$index]) { [System.Type]::Missing } else { $optional[$index] }))
    }

    try {
        # Primary strategy: InvokeMember using [System.Type]::Missing for omitted optional parameters
        [void][System.__ComObject].InvokeMember('CreateTag', [System.Reflection.BindingFlags]::InvokeMethod, $null, $Hmigo, $arguments.ToArray())
    }
    catch [System.Reflection.TargetInvocationException] {
        $inner = $_.Exception.InnerException
        $isTypeMismatch = ($inner -is [System.Runtime.InteropServices.COMException] -and [int]$inner.HResult -eq -2147352571) -or ($inner.Message -like '*DISP_E_TYPEMISMATCH*')

        # Fallback for internal tags: if [Type]::Missing was rejected with DISP_E_TYPEMISMATCH,
        # retry passing 5 full arguments with empty strings for omitted connection, address, and group.
        if ($isTypeMismatch -and $last -lt 0) {
            try {
                $fallbackArgs = @($Name, $Type, '', '', '')
                [void][System.__ComObject].InvokeMember('CreateTag', [System.Reflection.BindingFlags]::InvokeMethod, $null, $Hmigo, $fallbackArgs)
                return
            }
            catch {}
        }
        throw
    }
}

function Remove-WinCCComReference {
    param(
        [object]$Value,
        [switch]$Final
    )

    if ($null -ne $Value -and [System.Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        if ($Final) {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
        }
        else {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
        }
    }
}

function Test-ListContains {
    param([string[]]$List, [string]$Name)

    return @($List | Where-Object { $_ -ieq $Name }).Count -gt 0
}

function Invoke-WinCCTagBatch {
    param([object]$Plan, [object]$Report, [string]$ProgId, [switch]$ReadOnly)

    $hmigo = $null
    try {
        $hmigo = New-WinCCHmigoObject -ProgId $ProgId
        if ($null -eq $hmigo) {
            throw "ProgID '$ProgId' did not return an HMIGO object."
        }
        $Report.Connected = $true
        $constants = Get-WinCCHmigoConstants -Hmigo $hmigo -Names $Plan.RequiredEnums
        foreach ($name in $Plan.RequiredEnums) {
            if ($null -eq $constants -or -not $constants.ContainsKey($name) -or $constants[$name] -isnot [int]) {
                throw "The HMIGO type library did not supply the integer enum '$name'; no numeric fallback is allowed."
            }
        }
        $existing = @(Get-WinCCHmigoList -Hmigo $hmigo -ListType $constants['TAG_NAMES'] -Filter '*')
        $connections = @()
        if ($constants.ContainsKey('TAG_CONNECTIONS')) {
            $connections = @(Get-WinCCHmigoList -Hmigo $hmigo -ListType $constants['TAG_CONNECTIONS'] -Filter '*')
        }
        $Report.ExistingTagCount = $existing.Count
        if ($ListTags) {
            foreach ($name in @($existing | Where-Object { $_ -like $Filter } | Sort-Object)) {
                $entry = [pscustomobject]@{ Name = $name; Type = $null; Connection = $null; Group = $null; Start = $null; Error = $null; CloseError = $null }
                try {
                    [void]$hmigo.GetTag($name)
                    if ($hmigo.ObjectStateTag -ne $constants['OBJECT_OPENED']) {
                        throw "GetTag did not open '$name'."
                    }
                    $entry.Type = $hmigo.TagType
                    $entry.Connection = $hmigo.TagConnection
                    $entry.Group = $hmigo.TagGroupName
                    $entry.Start = $hmigo.TagStart
                }
                catch {
                    $entry.Error = $_.Exception.Message
                }
                finally {
                    try { [void]$hmigo.CloseTag() } catch { $entry.CloseError = $_.Exception.Message }
                }
                $Report.Results += $entry
                if ($entry.Error -or $entry.CloseError) {
                    throw "Could not read tag '$name': $($entry.Error) $($entry.CloseError)"
                }
            }
            $Report.Status = 'Read'
            return
        }
        $preflight = foreach ($tag in $Plan.Tags) {
            $problem = $null
            if (Test-ListContains $existing $tag.Name) {
                $problem = "Tag '$($tag.Name)' already exists; this script never modifies an existing tag."
            }
            elseif ($null -ne $tag.Connection -and -not (Test-ListContains $connections $tag.Connection)) {
                $problem = "Connection '$($tag.Connection)' does not exist; CreateTag cannot create the tag (p. 3225)."
            }
            [pscustomobject]@{ Name = $tag.Name; Status = $(if ($problem) { 'Failed' } else { 'Ready' }); Error = $problem }
        }
        $Report.Preflight = @($preflight)
        if (@($Report.Preflight | Where-Object Status -eq 'Failed').Count -gt 0) {
            throw 'Preflight found conflicts; no tag was created.'
        }
        if ($ReadOnly) {
            $Report.Status = 'Preflighted'
            return
        }

        for ($index = 0; $index -lt $Plan.Tags.Count; $index++) {
            $tag = $Plan.Tags[$index]
            $result = $Report.Results[$index]
            $result.Status = 'Failed'
            $Report.MutationAttempted = $true
            $Report.NeedsReview = $true
            try {
                Invoke-WinCCHmigoCreateTag -Hmigo $hmigo -Name $tag.Name -Type $constants[$tag.Type] -Connection $tag.Connection -Address $tag.Address -Group $tag.Group
                $result.Created = $true
                if ($hmigo.ObjectStateTag -ne $constants['OBJECT_OPENED']) {
                    throw "ObjectStateTag is '$($hmigo.ObjectStateTag)' after CreateTag; expected OBJECT_OPENED."
                }
                if ($tag.HasStart) {
                    $hmigo.TagStart = $tag.Start
                }
                [void]$hmigo.CommitTag()
                $result.Committed = $true
                [void]$hmigo.CloseTag()
                [void]$hmigo.GetTag($tag.Name)
                $problems = New-Object 'System.Collections.Generic.List[string]'
                if ($hmigo.TagName -cne $tag.Name) { $problems.Add("TagName is '$($hmigo.TagName)'") }
                if ($hmigo.TagType -ne $constants[$tag.Type]) { $problems.Add("TagType is '$($hmigo.TagType)'") }
                if ($null -ne $tag.Connection -and $hmigo.TagConnection -ine $tag.Connection) { $problems.Add("TagConnection is '$($hmigo.TagConnection)'") }
                if ($null -ne $tag.Group -and $hmigo.TagGroupName -ine $tag.Group) { $problems.Add("TagGroupName is '$($hmigo.TagGroupName)'") }
                if ($tag.HasStart -and $hmigo.TagStart -ne $tag.Start) { $problems.Add("TagStart is '$($hmigo.TagStart)'") }
                [void]$hmigo.CloseTag()
                if ($problems.Count -gt 0) {
                    throw "Readback mismatch: $($problems -join '; ')."
                }
                $result.ReadbackVerified = $true
                $result.Status = 'Succeeded'
            }
            catch {
                $result.Error = $_.Exception.Message
                try { [void]$hmigo.CloseTag() } catch { $result.CloseAfterFailure = $_.Exception.Message }
                throw "Tag '$($tag.Name)': $($result.Error)"
            }
        }
        $Report.Status = 'Succeeded'
    }
    catch {
        $Report.Status = 'Failed'
        $Report.Error = $_.Exception.Message
    }
    finally {
        Remove-WinCCComReference $hmigo -Final
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        [System.GC]::Collect()
    }
}

if ($ListTags) {
    if ($PreflightOnly -or $Execute -or $AcceptUnverifiedHmigo -or [string]::IsNullOrWhiteSpace($ConfirmedProject)) {
        throw '-ListTags requires -ConfirmedProject and cannot be combined with creation modes or acknowledgement.'
    }
    $plan = [pscustomobject]@{Project = $ConfirmedProject; RequiredEnums = @('OBJECT_OPENED', 'TAG_NAMES'); Tags = @()}
}
else {
    $json = if ($PSCmdlet.ParameterSetName -eq 'File') { Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 -ErrorAction Stop } else { $ManifestJson }
    $plan = ConvertTo-WinCCTagPlan -Json $json
}
if ($PreflightOnly -and $Execute) {
    throw '-PreflightOnly and -Execute are separate modes.'
}
$connects = $PreflightOnly -or $Execute -or $ListTags
if ($connects -and [string]::IsNullOrWhiteSpace($ProgId)) {
    throw 'A confirmed -ProgId is required to connect. Discover it read-only first (references/hmigo-tag-batch.md).'
}
if ($connects -and $ProgId -cnotmatch '^[A-Za-z][A-Za-z0-9_]*(\.[A-Za-z0-9_]+)+$') {
    throw '-ProgId must look like Vendor.Class.Version.'
}
if ((-not $Execute) -and (-not $ListTags) -and ($PSBoundParameters.ContainsKey('ConfirmedProject') -or $AcceptUnverifiedHmigo)) {
    throw '-ConfirmedProject and -AcceptUnverifiedHmigo belong to -Execute.'
}

$report = [pscustomobject]@{
    Status = 'Validated'
    Evidence = 'Manual-confirmed contract (pp. 3213-3230); operator-specified ProgID; offline-tested; live compatibility unverified'
    Project = $plan.Project
    ProgId = $ProgId
    Connected = $false
    ReadOnly = [bool]($PreflightOnly -or $ListTags)
    ExistingTagCount = $null
    MutationAttempted = $false
    NeedsReview = $false
    Preflight = @()
    Results = @($plan.Tags | ForEach-Object {
        [pscustomobject]@{ Name = $_.Name; Type = $_.Type; Status = 'NotRun'; Created = $false; Committed = $false; ReadbackVerified = $false; CloseAfterFailure = $null; Error = $null }
    })
    Error = $null
}
if (-not $connects) {
    $report | ConvertTo-Json -Depth 8
    return
}
if ($Execute) {
    if ($ConfirmedProject -cne $plan.Project) {
        throw "Manually verify the open WinCC project, then pass -ConfirmedProject '$($plan.Project)'. This is an operator assertion."
    }
    if (-not $AcceptUnverifiedHmigo) {
        throw 'Live WinCC compatibility is not yet verified. Review the preflight report, then supply -AcceptUnverifiedHmigo.'
    }
}
if (-not $PSCmdlet.ShouldProcess($plan.Project, "$(if ($ListTags) { 'Read existing tags' } elseif ($Execute) { "Create $($plan.Tags.Count) tag(s)" } else { "Preflight $($plan.Tags.Count) tag(s)" })")) {
    $report.Status = 'NotExecuted'
    $report | ConvertTo-Json -Depth 8
    return
}
Assert-WinCCConfigurationStudioRunning
Invoke-WinCCTagBatch -Plan $plan -Report $report -ProgId $ProgId -ReadOnly:$PreflightOnly
$report | ConvertTo-Json -Depth 8
if ($report.Status -eq 'Failed') {
    throw "WinCC tag batch failed: $($report.Error) Inspect the report and Tag Management for partial results before retrying."
}
