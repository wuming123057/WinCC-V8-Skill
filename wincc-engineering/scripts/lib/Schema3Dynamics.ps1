# ---- Schema 3: property dynamics, script triggers and direct connections ----
# Evidence: manual-confirmed (VBA58/59/61/62/65, pp. 2158-2170) and offline-tested only.
# No part of schema 3 has run against a live WinCC instance.

function Assert-WinCCText {
    param([object]$Value, [string]$Description)

    if ($Value -isnot [string] -or [string]::IsNullOrWhiteSpace($Value) -or $Value -cmatch '[\x00-\x1F"'']') {
        throw "$Description must be a nonempty string without control characters or quotes."
    }
}

function Assert-WinCCIdentifier {
    param([object]$Value, [string]$Description)

    if ($Value -isnot [string] -or $Value -cnotmatch '^[A-Za-z][A-Za-z0-9_]{0,63}$') {
        throw "$Description must be an automation name such as 'Top' (letters, digits, underscore)."
    }
}

function ConvertTo-WinCCComparableSource {
    param([string]$Text)

    return (ConvertTo-WinCCSourceText $Text).Trim("`n")
}

function ConvertTo-WinCCDynamicPlan {
    param([object]$Manifest)

    Assert-WinCCActiveBatch $Manifest 'Dynamic'
    $eventTypes = Get-WinCCMouseEventTypes
    $keys = @{}
    $enumNames = @{}
    $operations = New-Object 'System.Collections.Generic.List[object]'
    foreach ($entry in $Manifest.operations) {
        Assert-WinCCJsonFields $entry @('action', 'name', 'expectedType', 'property', 'dynamic', 'event', 'source', 'destination') 'dynamic operation' -Required @('action', 'name', 'expectedType')
        if ($entry.action -isnot [string] -or $entry.action -cnotin @('setDynamic', 'setDirectConnection')) {
            throw "Schema 3 supports only 'setDynamic' and 'setDirectConnection'."
        }
        Assert-WinCCText $entry.name 'Every dynamic operation name'
        Assert-WinCCExpectedType $entry.expectedType $entry.name
        $operation = [ordered]@{
            Action = $entry.action
            Name = $entry.name
            ExpectedType = $entry.expectedType
            Property = $null
            DynamicKind = $null
            Tag = $null
            Cycle = $null
            Language = $null
            SourceCode = $null
            ComparableSource = $null
            TriggerType = $null
            TriggerCycle = $null
            TriggerName = $null
            Event = $null
            EventType = $null
            SourceObject = $null
            SourceProperty = $null
            DestinationObject = $null
            DestinationProperty = $null
            TagDependencies = @()
            Enums = [ordered]@{}
        }

        if ($entry.action -ceq 'setDynamic') {
            Assert-WinCCJsonFields $entry @('action', 'name', 'expectedType', 'property', 'dynamic') 'setDynamic operation' -Required @('property', 'dynamic')
            Assert-WinCCIdentifier $entry.property "property for '$($entry.name)'"
            $dynamic = $entry.dynamic
            Assert-WinCCJsonFields $dynamic @('kind', 'tag', 'cycle', 'language', 'sourceCode', 'trigger', 'tagDependencies') 'dynamic' -Required @('kind')
            if ($dynamic.kind -isnot [string] -or $dynamic.kind -cnotin @('tag', 'tagIndirect', 'script')) {
                throw "dynamic.kind for '$($entry.name)' must be 'tag', 'tagIndirect' or 'script'."
            }
            $operation.Property = $entry.property
            $operation.DynamicKind = $dynamic.kind
            $key = "dynamic|$($entry.name)|$($entry.property)"
            if ($dynamic.kind -cin @('tag', 'tagIndirect')) {
                Assert-WinCCJsonFields $dynamic @('kind', 'tag', 'cycle') 'dynamic' -Required @('kind', 'tag', 'cycle')
                Assert-WinCCText $dynamic.tag "dynamic.tag for '$($entry.name)'"
                if ($dynamic.cycle -isnot [string] -or $dynamic.cycle -cnotmatch '^[A-Za-z0-9]{1,12}$') {
                    throw "dynamic.cycle for '$($entry.name)' must be the enum suffix such as '2s' (resolved as hmiVariableCycleType_<cycle>)."
                }
                $operation.Tag = $dynamic.tag
                $operation.Cycle = $dynamic.cycle
                $operation.TagDependencies = @($dynamic.tag)
                $operation.Enums['creation'] = $(if ($dynamic.kind -ceq 'tag') { 'hmiDynamicCreationTypeVariableDirect' } else { 'hmiDynamicCreationTypeVariableIndirect' })
                $operation.Enums['cycle'] = 'hmiVariableCycleType_' + $dynamic.cycle
            }
            else {
                Assert-WinCCJsonFields $dynamic @('kind', 'language', 'sourceCode', 'trigger', 'tagDependencies') 'dynamic' -Required @('kind', 'language', 'sourceCode', 'trigger', 'tagDependencies')
                if ($dynamic.language -isnot [string] -or $dynamic.language -cnotin @('VBS', 'C')) {
                    throw "dynamic.language for '$($entry.name)' must be 'VBS' or 'C'."
                }
                if ($dynamic.sourceCode -isnot [string] -or [string]::IsNullOrWhiteSpace($dynamic.sourceCode)) {
                    throw "dynamic.sourceCode for '$($entry.name)' must contain a reviewed script body."
                }
                if ($dynamic.language -ceq 'VBS' -and (Test-WinCCVbsWrapper $dynamic.sourceCode)) {
                    throw "VBS dynamic.sourceCode for '$($entry.name)' must omit the Sub/Function wrapper."
                }
                Assert-WinCCTagDependencies $dynamic.tagDependencies "dynamic.tagDependencies for '$($entry.name)'"
                $trigger = $dynamic.trigger
                Assert-WinCCJsonFields $trigger @('type', 'cycle', 'name') 'dynamic.trigger' -Required @('type', 'name')
                if ($trigger.type -isnot [string] -or $trigger.type -cnotin @('standardCycle', 'pictureCycle', 'windowCycle')) {
                    throw "dynamic.trigger.type for '$($entry.name)' must be 'standardCycle', 'pictureCycle' or 'windowCycle'; tag triggers are not supported."
                }
                Assert-WinCCText $trigger.name "dynamic.trigger.name for '$($entry.name)'"
                $hasCycle = $null -ne $trigger.PSObject.Properties['cycle']
                if ($trigger.type -ceq 'standardCycle') {
                    if (-not $hasCycle -or $trigger.cycle -isnot [string] -or $trigger.cycle -cnotmatch '^[A-Za-z0-9]{1,12}$') {
                        throw "A standardCycle trigger on '$($entry.name)' requires cycle such as '2s' (resolved as hmiCycleType_<cycle>)."
                    }
                    $operation.TriggerCycle = $trigger.cycle
                    $operation.Enums['triggerCycle'] = 'hmiCycleType_' + $trigger.cycle
                }
                elseif ($hasCycle) {
                    throw "Only a standardCycle trigger takes a cycle ('$($entry.name)')."
                }
                $operation.Language = $dynamic.language
                $operation.SourceCode = ConvertTo-WinCCSourceText $dynamic.sourceCode
                $operation.ComparableSource = ConvertTo-WinCCComparableSource $dynamic.sourceCode
                $operation.TriggerType = $trigger.type
                $operation.TriggerName = $trigger.name
                $operation.TagDependencies = @($dynamic.tagDependencies)
                $operation.Enums['creation'] = $(if ($dynamic.language -ceq 'VBS') { 'hmiDynamicCreationTypeVBScript' } else { 'hmiDynamicCreationTypeCScript' })
                $operation.Enums['triggerType'] = 'hmiTriggerType' + $trigger.type.Substring(0, 1).ToUpperInvariant() + $trigger.type.Substring(1)
            }
        }
        else {
            Assert-WinCCJsonFields $entry @('action', 'name', 'expectedType', 'event', 'source', 'destination') 'setDirectConnection operation' -Required @('event', 'source', 'destination')
            if ($entry.event -isnot [string] -or $entry.event -cnotin @($eventTypes.Keys)) {
                throw "Unsupported mouse event for '$($entry.name)'."
            }
            $ends = @{}
            foreach ($role in @('source', 'destination')) {
                $end = $entry.$role
                Assert-WinCCJsonFields $end @('type', 'object', 'property') $role -Required @('type', 'object', 'property')
                if ($end.type -isnot [string] -or $end.type -cne 'property') {
                    throw "$role.type for '$($entry.name)' must be 'property'; other direct-connection types are not supported."
                }
                Assert-WinCCText $end.object "$role.object for '$($entry.name)'"
                Assert-WinCCIdentifier $end.property "$role.property for '$($entry.name)'"
                $ends[$role] = $end
            }
            if ($ends.source.object -ceq $ends.destination.object -and $ends.source.property -ceq $ends.destination.property) {
                throw "A direct connection on '$($entry.name)' cannot copy a property onto itself."
            }
            $operation.Event = $entry.event
            $operation.EventType = $eventTypes[$entry.event]
            $operation.SourceObject = $ends.source.object
            $operation.SourceProperty = $ends.source.property
            $operation.DestinationObject = $ends.destination.object
            $operation.DestinationProperty = $ends.destination.property
            $operation.Enums['creation'] = 'hmiActionCreationTypeDirectConnection'
            $operation.Enums['sourceType'] = 'hmiSourceTypeProperty'
            $operation.Enums['destinationType'] = 'hmiDestTypeProperty'
            $key = "connection|$($entry.name)|$($entry.event)"
        }

        if ($keys.ContainsKey($key)) {
            throw "Duplicate operation '$key' in the dynamic batch."
        }
        $keys[$key] = $true
        foreach ($enumName in $operation.Enums.Values) {
            $enumNames[$enumName] = $true
        }
        $operations.Add([pscustomobject]$operation)
    }
    $required = [string[]]@($enumNames.Keys)
    [System.Array]::Sort($required, [System.StringComparer]::Ordinal)
    [pscustomobject]@{
        SchemaVersion = 3
        PictureMode = 'active'
        PictureName = $Manifest.picture.name
        RequiredEnums = $required
        Operations = $operations.ToArray()
    }
}

function New-WinCCDynamicResult {
    param([object]$Operation)

    return [pscustomobject]@{
        Action = $Operation.Action
        Name = $Operation.Name
        Kind = $(if ($Operation.Action -ceq 'setDynamic') { $Operation.DynamicKind } else { 'directConnection' })
        ExpectedType = $Operation.ExpectedType
        Property = $Operation.Property
        Event = $Operation.Event
        Language = $Operation.Language
        SourceCode = $Operation.SourceCode
        ExpectedComparableSource = $Operation.ComparableSource
        ActualSourceCode = $null
        TagDependencies = $Operation.TagDependencies
        Status = 'NotRun'
        Change = $null
        Created = $false
        AppliedProperties = @()
        MutationAttempted = $false
        DynamicCreated = $false
        ReadbackVerified = $false
        Compiled = $null
        Error = $null
    }
}

function Get-WinCCDynamicContext {
    param([object]$ObjectCollection, [object]$Operation)

    $context = New-WinCCContext
    try {
        $target = Get-WinCCVerifiedObject -ObjectCollection $ObjectCollection -Name $Operation.Name -ExpectedType $Operation.ExpectedType -Context $context -Role 'Object'
        if ($Operation.Action -ceq 'setDynamic') {
            $property = (Get-WinCCObjectProperty -HmiObject $target.Object -PropertyName $Operation.Property -Context $context -Description "Object '$($Operation.Name)'").Property
            $isDynamicable = $property.IsDynamicable
            $stateType = $property.DynamicStateType
            if ($isDynamicable -isnot [bool] -or -not (Test-WinCCIntegerLike $stateType)) {
                throw "Property '$($Operation.Property)' did not return valid IsDynamicable and DynamicStateType values."
            }
            $context.Property = $property
            $context.Snapshot = [pscustomobject]@{
                Name = $target.Identity.Name
                ObjectType = $target.Identity.Type
                Property = $Operation.Property
                IsDynamicable = $isDynamicable
                DynamicStateType = [int]$stateType
            }
            return $context
        }

        $slot = Get-WinCCEventSlot -Target $target.Object -Operation $Operation -Context $context
        $context.Actions = $slot.Actions
        $source = Get-WinCCVerifiedObject -ObjectCollection $ObjectCollection -Name $Operation.SourceObject -ExpectedType $null -Context $context -Role 'Source object'
        [void](Get-WinCCObjectProperty -HmiObject $source.Object -PropertyName $Operation.SourceProperty -Context $context -Description "Source object '$($Operation.SourceObject)'")
        $destination = Get-WinCCVerifiedObject -ObjectCollection $ObjectCollection -Name $Operation.DestinationObject -ExpectedType $null -Context $context -Role 'Destination object'
        [void](Get-WinCCObjectProperty -HmiObject $destination.Object -PropertyName $Operation.DestinationProperty -Context $context -Description "Destination object '$($Operation.DestinationObject)'")
        $context.Snapshot = [pscustomobject]@{
            Name = $target.Identity.Name
            ObjectType = $target.Identity.Type
            EventName = $slot.EventName
            EventType = $slot.EventType
            ActionCount = $slot.ActionCount
            SourceObject = $Operation.SourceObject
            SourceObjectType = $source.Identity.Type
            SourceProperty = $Operation.SourceProperty
            DestinationObject = $Operation.DestinationObject
            DestinationObjectType = $destination.Identity.Type
            DestinationProperty = $Operation.DestinationProperty
        }
        return $context
    }
    catch {
        Close-WinCCContext $context
        throw
    }
}

function Get-WinCCDynamicChange {
    param([object]$Operation, [object]$Snapshot)

    if ($Operation.Action -ceq 'setDynamic') {
        if (-not $Snapshot.IsDynamicable) {
            throw "Property '$($Operation.Property)' on '$($Operation.Name)' cannot be made dynamic."
        }
        if ($Snapshot.DynamicStateType -ne 0) {
            throw "Property '$($Operation.Property)' on '$($Operation.Name)' already has a dynamic (DynamicStateType=$($Snapshot.DynamicStateType)); schema 3 never overwrites or deletes dynamics."
        }
    }
    elseif ($Snapshot.ActionCount -ne 0) {
        throw "Event '$($Operation.Event)' on '$($Operation.Name)' already has $($Snapshot.ActionCount) action(s); schema 3 only adds a direct connection to an empty event."
    }
    return 'Create'
}

function Test-WinCCEnumEqual {
    param([object]$Actual, [object]$Expected)

    return (Test-WinCCIntegerLike $Actual) -and $Actual -eq $Expected
}

function Test-WinCCStringEqual {
    param([object]$Actual, [string]$Expected)

    return $Actual -is [string] -and $Actual -ceq $Expected
}

function Assert-WinCCReadback {
    param([bool]$Condition, [string]$Message)

    if (-not $Condition) {
        throw "Readback mismatch: $Message"
    }
}

function Invoke-WinCCPropertyDynamicWrite {
    param([object]$Context, [object]$Operation, [object]$Enums, [object]$Result)

    $property = $Context.Property
    $creation = $Enums[$Operation.Enums['creation']]
    $Result.MutationAttempted = $true
    if ($Operation.DynamicKind -cin @('tag', 'tagIndirect')) {
        $trigger = $property.CreateDynamic($creation, $Operation.Tag)
        if ($null -eq $trigger) {
            throw 'WinCC did not return the tag trigger.'
        }
        [void]$Context.Refs.Add($trigger)
        $Result.DynamicCreated = $true
        $trigger.CycleType = $Enums[$Operation.Enums['cycle']]
        $Result.AppliedProperties = @('CycleType')
        $actualTag = $trigger.VarName
        $actualCycle = $trigger.CycleType
        $state = $property.DynamicStateType
        Assert-WinCCReadback (Test-WinCCStringEqual $actualTag $Operation.Tag) "VarName is '$actualTag', expected '$($Operation.Tag)'."
        Assert-WinCCReadback (Test-WinCCEnumEqual $actualCycle $Enums[$Operation.Enums['cycle']]) "CycleType is '$actualCycle'."
        Assert-WinCCReadback ((Test-WinCCIntegerLike $state) -and $state -ne 0) 'the property still reports no dynamic.'
        $Result.ReadbackVerified = $true
        return
    }

    $info = $property.CreateDynamic($creation)
    if ($null -eq $info) {
        throw 'WinCC did not return the script dynamic.'
    }
    [void]$Context.Refs.Add($info)
    $Result.DynamicCreated = $true
    $info.SourceCode = $Operation.SourceCode
    $trigger = $info.Trigger
    if ($null -eq $trigger) {
        throw 'The script dynamic did not return its Trigger.'
    }
    [void]$Context.Refs.Add($trigger)
    $trigger.Type = $Enums[$Operation.Enums['triggerType']]
    if ($Operation.TriggerType -ceq 'standardCycle') {
        $trigger.CycleType = $Enums[$Operation.Enums['triggerCycle']]
    }
    $trigger.Name = $Operation.TriggerName
    $Result.AppliedProperties = @('SourceCode', 'Trigger')

    $scriptType = $info.ScriptType
    $source = $info.SourceCode
    $compiled = $info.Compiled
    $triggerType = $trigger.Type
    $triggerName = $trigger.Name
    Assert-WinCCReadback (Test-WinCCEnumEqual $scriptType $(if ($Operation.Language -ceq 'VBS') { 0 } else { 1 })) "ScriptType is '$scriptType', expected $($Operation.Language)."
    Assert-WinCCReadback ($source -is [string]) 'SourceCode was not returned as a string.'
    $Result.ActualSourceCode = ConvertTo-WinCCSourceText $source
    Assert-WinCCReadback ((ConvertTo-WinCCComparableSource $source) -ceq $Operation.ComparableSource) 'SourceCode differs from the approved body.'
    Assert-WinCCReadback (Test-WinCCEnumEqual $triggerType $Enums[$Operation.Enums['triggerType']]) "Trigger.Type is '$triggerType'."
    if ($Operation.TriggerType -ceq 'standardCycle') {
        $triggerCycle = $trigger.CycleType
        Assert-WinCCReadback (Test-WinCCEnumEqual $triggerCycle $Enums[$Operation.Enums['triggerCycle']]) "Trigger.CycleType is '$triggerCycle'."
    }
    Assert-WinCCReadback (Test-WinCCStringEqual $triggerName $Operation.TriggerName) "Trigger.Name is '$triggerName'."
    $Result.ReadbackVerified = $true
    if ($compiled -isnot [bool]) {
        throw 'The script dynamic did not return a Compiled value.'
    }
    $Result.Compiled = $compiled
    if (-not $compiled) {
        throw 'WinCC reports Compiled=False; inspect the partial dynamic and its editor diagnostics.'
    }
}

function Invoke-WinCCDirectConnectionWrite {
    param([object]$Context, [object]$Operation, [object]$Enums, [object]$Result)

    $Result.MutationAttempted = $true
    $connection = $Context.Actions.AddAction($Enums[$Operation.Enums['creation']])
    if ($null -eq $connection) {
        throw 'WinCC did not return the direct connection.'
    }
    [void]$Context.Refs.Add($connection)
    $Result.DynamicCreated = $true
    $links = @(
        @{ Member = 'SourceLink'; Type = $Enums[$Operation.Enums['sourceType']]; Object = $Operation.SourceObject; Property = $Operation.SourceProperty }
        @{ Member = 'DestinationLink'; Type = $Enums[$Operation.Enums['destinationType']]; Object = $Operation.DestinationObject; Property = $Operation.DestinationProperty }
    )
    $linkObjects = @{}
    foreach ($link in $links) {
        $linkObject = $connection.($link.Member)
        if ($null -eq $linkObject) {
            throw "The direct connection did not return its $($link.Member)."
        }
        [void]$Context.Refs.Add($linkObject)
        $linkObject.Type = $link.Type
        $linkObject.ObjectName = $link.Object
        $linkObject.AutomationName = $link.Property
        $linkObjects[$link.Member] = $linkObject
    }
    $Result.AppliedProperties = @('SourceLink', 'DestinationLink')
    foreach ($link in $links) {
        $linkObject = $linkObjects[$link.Member]
        Assert-WinCCReadback (Test-WinCCEnumEqual $linkObject.Type $link.Type) "$($link.Member).Type is '$($linkObject.Type)'."
        Assert-WinCCReadback (Test-WinCCStringEqual $linkObject.ObjectName $link.Object) "$($link.Member).ObjectName is '$($linkObject.ObjectName)'."
        Assert-WinCCReadback (Test-WinCCStringEqual $linkObject.AutomationName $link.Property) "$($link.Member).AutomationName is '$($linkObject.AutomationName)'."
    }
    Assert-WinCCReadback ((Get-WinCCCollectionCount $Context.Actions 'Actions') -eq 1) 'the event does not hold exactly the new connection.'
    $Result.ReadbackVerified = $true
}

function Invoke-WinCCDynamicOperation {
    param([object]$ObjectCollection, [object]$Operation, [object]$Preflight, [object]$Enums)

    $result = New-WinCCDynamicResult $Operation
    $result.Status = 'Failed'
    $context = $null
    try {
        $context = Get-WinCCDynamicContext -ObjectCollection $ObjectCollection -Operation $Operation
        if ((Get-WinCCJsonHash $context.Snapshot) -cne (Get-WinCCJsonHash $Preflight.Snapshot)) {
            throw 'Object/property/event state changed after preflight; inspect and approve a new preview.'
        }
        $result.Change = Get-WinCCDynamicChange -Operation $Operation -Snapshot $context.Snapshot
        if ($Operation.Action -ceq 'setDynamic') {
            Invoke-WinCCPropertyDynamicWrite -Context $context -Operation $Operation -Enums $Enums -Result $result
        }
        else {
            Invoke-WinCCDirectConnectionWrite -Context $context -Operation $Operation -Enums $Enums -Result $result
        }
        $result.Created = $true
        $result.Status = 'Succeeded'
    }
    catch {
        $result.Error = $_.Exception.Message
    }
    finally {
        Close-WinCCContext $context
    }
    return $result
}

function Invoke-WinCCDynamicBatch {
    param([object]$Plan, [object]$Report, [switch]$ReadOnly, [string]$ApprovedPath, [switch]$TagsConfirmed, [switch]$AllowUnresolvedTags, [switch]$Unverified)

    $approved = $null
    if (-not $ReadOnly) {
        if (-not $Unverified) {
            throw 'Schema 3 has never run against a live WinCC instance. Review the preflight report, then supply -AcceptUnverifiedDynamics to execute.'
        }
        $approved = Assert-WinCCApprovedPreflight -Plan $Plan -Report $Report -ApprovedPath $ApprovedPath -TagsConfirmed ([bool]$TagsConfirmed) -AllowUnresolvedTags ([bool]$AllowUnresolvedTags) `
            -SchemaVersion 3 -ResolvedLabel 'ResolvedEnums' -Label 'Dynamic'
        $Report.UnverifiedAcknowledged = $true
    }

    $session = $null
    try {
        $session = Open-WinCCPictureSession $Report
        $enums = Resolve-WinCCEnums -Application $session.App -Names $Plan.RequiredEnums
        $constants = $enums.Constants
        $Report.ResolvedEnums = $enums.Resolved
        Open-WinCCTargetPictureObjects $session -PictureName $Plan.PictureName
        $Report.Preflight = @(Invoke-WinCCBatchPreflight -Plan $Plan -ObjectCollection $session.Objects -Kind dynamic)
        if (@($Report.Preflight | Where-Object Status -eq 'Failed').Count -gt 0) {
            throw 'Read-only preflight found conflicts or unsupported objects/properties/events; no operations were applied.'
        }
        $Report.SnapshotHash = Get-WinCCSnapshotHash -Preflight $Report.Preflight -Resolved $Report.ResolvedEnums -ResolvedLabel 'ResolvedEnums'
        $Report.Validation = 'ReadOnlyPreflight'
        if ($ReadOnly) {
            $Report.Status = 'Preflighted'
        }
        else {
            if ($Report.SnapshotHash -cne $approved.SnapshotHash) {
                throw 'Picture state or resolved enums changed since the approved preflight; no operations were applied.'
            }
            $Report.Validation = 'ApprovedPreflightAndReadback'
            for ($index = 0; $index -lt $Plan.Operations.Count; $index++) {
                $result = Invoke-WinCCDynamicOperation -ObjectCollection $session.Objects -Operation $Plan.Operations[$index] -Preflight $Report.Preflight[$index] -Enums $constants
                $Report.Results[$index] = $result
                $Report.MutationAttempted = $Report.MutationAttempted -or $result.MutationAttempted
                if ($result.Status -eq 'Failed') {
                    throw "Operation '$($result.Name)' ($($result.Kind)): $($result.Error)"
                }
            }
            $Report.Status = 'Succeeded'
            $Report.NeedsReview = $Report.MutationAttempted
        }
    }
    catch {
        $Report.Status = 'Failed'
        $Report.Error = $_.Exception.Message
        $Report.NeedsReview = $Report.Connected
    }
    finally {
        Close-WinCCPictureSession $session
    }
    Complete-WinCCBatchReport -Report $Report -Label 'dynamic'
}

