[CmdletBinding(DefaultParameterSetName = 'HMI', SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'HMI')]
    [Parameter(Mandatory = $true, ParameterSetName = 'ActiveX')]
    [Parameter(Mandatory = $true, ParameterSetName = 'List')]
    [Parameter(Mandatory = $true, ParameterSetName = 'Existing')]
    [ValidateNotNullOrEmpty()]
    [string]$Name,

    [Parameter(Mandatory = $true, ParameterSetName = 'HMI')]
    [ValidateNotNullOrEmpty()]
    [string]$ObjectType,

    [Parameter(Mandatory = $true, ParameterSetName = 'ActiveX')]
    [ValidateNotNullOrEmpty()]
    [string]$ActiveXProgId,

    [Parameter(Mandatory = $true, ParameterSetName = 'List')]
    [switch]$ListProperties,

    [Parameter(Mandatory = $true, ParameterSetName = 'Existing')]
    [switch]$Existing,

    [Parameter(Mandatory = $true, ParameterSetName = 'BatchFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ManifestPath,

    [Parameter(Mandatory = $true, ParameterSetName = 'BatchJson')]
    [ValidateNotNullOrEmpty()]
    [string]$ManifestJson,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [switch]$ValidateOnly,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [Parameter(ParameterSetName = 'Save')]
    [switch]$PreflightOnly,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [string]$ApprovedPreflightPath,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [switch]$ConfirmedTagDependencies,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [switch]$AllowUnresolvedTagDependencies,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [switch]$AcceptUnverifiedDynamics,

    [Parameter(Mandatory = $true, ParameterSetName = 'Inspect')]
    [switch]$InspectPicture,

    [Parameter(Mandatory = $true, ParameterSetName = 'Save')]
    [switch]$SavePicture,

    [Parameter(Mandatory = $true, ParameterSetName = 'ListPictures')]
    [switch]$ListPictures,

    [Parameter(Mandatory = $true, ParameterSetName = 'ActivatePicture')]
    [ValidateNotNullOrEmpty()]
    [string]$ActivatePicture,

    [Parameter(Mandatory = $true, ParameterSetName = 'OpenPicture')]
    [ValidateNotNullOrEmpty()]
    [string]$OpenPicture,

    [Parameter(ParameterSetName = 'Save')]
    [string]$SavePath,

    [Parameter(ParameterSetName = 'Save')]
    [switch]$AllowOverwrite,

    [Parameter(ParameterSetName = 'Save')]
    [Alias('AcceptUnverifiedSave')]
    [switch]$ConfirmSave,

    # Creates the missing folders of a -SavePath that is relative to GraCS (and only inside GraCS). Without it a missing folder is refused.
    [Parameter(ParameterSetName = 'Save')]
    [switch]$CreateFolder,

    [Parameter(ParameterSetName = 'BatchFile')]
    [Parameter(ParameterSetName = 'BatchJson')]
    [Parameter(ParameterSetName = 'Inspect')]
    [Parameter(ParameterSetName = 'Save')]
    [string]$ConfirmedPictureName,

    [switch]$NewPicture,
    [Nullable[int]]$Left,
    [Nullable[int]]$Top,
    [Nullable[int]]$Width,
    [Nullable[int]]$Height,
    [hashtable]$Properties = @{},
    [string]$PropertiesJson,
    [Parameter(ParameterSetName = 'HMI')]
    [string]$Text,
    [int[]]$BorderColorRgb
)

function Assert-WinCCJsonFields {
    param([object]$Value, [string[]]$Allowed, [string]$Context, [string[]]$Required = @())

    if ($null -eq $Value -or $Value -isnot [pscustomobject]) {
        throw "$Context must be a JSON object."
    }
    foreach ($field in $Value.PSObject.Properties) {
        if ($field.Name -notin $Allowed) {
            throw "Unknown field '$($field.Name)' in $Context."
        }
    }
    # Required fields are checked here so later reads stay safe under the caller's strict mode.
    foreach ($name in $Required) {
        if ($null -eq $Value.PSObject.Properties[$name]) {
            throw "Missing required field '$name' in $Context."
        }
    }
}

function Test-WinCCIntegerLike {
    param([object]$Value)

    return $Value -is [int16] -or $Value -is [int] -or $Value -is [long] -or $Value -is [System.Enum]
}

# ---- Manifest entry point and schema 1 (create/update objects) ----

function ConvertTo-WinCCBatchPlan {
    param([string]$Json)

    if (-not $Json.TrimStart().StartsWith('{')) {
        throw 'manifest must be a JSON object.'
    }
    $manifest = ConvertFrom-Json -InputObject $Json -ErrorAction Stop
    Assert-WinCCJsonFields $manifest @('schemaVersion', 'picture', 'operations') 'manifest' -Required @('schemaVersion', 'picture', 'operations')
    if (($manifest.schemaVersion -isnot [int] -and $manifest.schemaVersion -isnot [long]) -or $manifest.schemaVersion -notin @(1, 2, 3)) {
        throw 'schemaVersion must be the integer 1, 2 or 3.'
    }
    if ($manifest.schemaVersion -eq 2) {
        return ConvertTo-WinCCEventPlan -Manifest $manifest
    }
    if ($manifest.schemaVersion -eq 3) {
        return ConvertTo-WinCCDynamicPlan -Manifest $manifest
    }
    Assert-WinCCJsonFields $manifest.picture @('mode', 'name', 'width', 'height') 'picture' -Required @('mode')
    if ($manifest.picture.mode -isnot [string] -or $manifest.picture.mode -notin @('active', 'new')) {
        throw "picture.mode must be 'active' or 'new'."
    }
    if ($manifest.picture.mode -eq 'active') {
        if ($manifest.picture.name -isnot [string] -or [string]::IsNullOrWhiteSpace($manifest.picture.name)) {
            throw 'An active picture requires picture.name for operator confirmation.'
        }
    }
    elseif ($null -ne $manifest.picture.PSObject.Properties['name']) {
        throw 'A new picture is unsaved; do not supply picture.name.'
    }
    $pictureWidth = $null
    if ($null -ne $manifest.picture.PSObject.Properties['width']) {
        if (-not (Test-WinCCIntegerLike $manifest.picture.width) -or [int]$manifest.picture.width -lt 1 -or [int]$manifest.picture.width -gt 10000) {
            throw 'picture.width must be an integer in 1..10000 pixels.'
        }
        $pictureWidth = [int]$manifest.picture.width
    }
    $pictureHeight = $null
    if ($null -ne $manifest.picture.PSObject.Properties['height']) {
        if (-not (Test-WinCCIntegerLike $manifest.picture.height) -or [int]$manifest.picture.height -lt 1 -or [int]$manifest.picture.height -gt 10000) {
            throw 'picture.height must be an integer in 1..10000 pixels.'
        }
        $pictureHeight = [int]$manifest.picture.height
    }
    if ($manifest.operations -isnot [array] -or ($manifest.operations.Count -eq 0 -and $null -eq $pictureWidth -and $null -eq $pictureHeight)) {
        throw 'operations must be a nonempty JSON array (unless picture.width or picture.height is specified).'
    }

    $names = @{}
    $operations = New-Object 'System.Collections.Generic.List[object]'
    foreach ($entry in $manifest.operations) {
        Assert-WinCCJsonFields $entry @('action', 'name', 'objectType', 'activeXProgId', 'properties', 'text', 'borderColorRgb') 'operation' -Required @('action', 'name')
        if ($entry.action -isnot [string] -or $entry.action -notin @('create', 'update')) {
            throw "An operation action must be 'create' or 'update'."
        }
        if ($entry.name -isnot [string] -or [string]::IsNullOrWhiteSpace($entry.name)) {
            throw 'Every operation requires a nonempty name.'
        }
        if ($names.ContainsKey($entry.name)) {
            throw "Duplicate object name '$($entry.name)' in the batch."
        }
        $names[$entry.name] = $true

        $hasObjectType = $null -ne $entry.PSObject.Properties['objectType']
        $hasActiveX = $null -ne $entry.PSObject.Properties['activeXProgId']
        if ($entry.action -eq 'create') {
            if ($hasObjectType -eq $hasActiveX) {
                throw "Create '$($entry.name)' requires exactly one of objectType or activeXProgId."
            }
            $kind = if ($hasObjectType) { $entry.objectType } else { $entry.activeXProgId }
            if ($kind -isnot [string] -or [string]::IsNullOrWhiteSpace($kind)) {
                throw "The type or ProgID for '$($entry.name)' must be a nonempty string."
            }
        }
        elseif ($hasObjectType -or $hasActiveX -or $manifest.picture.mode -eq 'new') {
            throw "Update '$($entry.name)' requires an active picture and cannot specify a type or ProgID."
        }

        $values = [ordered]@{}
        if ($null -ne $entry.PSObject.Properties['properties']) {
            if ($entry.properties -isnot [pscustomobject]) {
                throw "properties for '$($entry.name)' must be a JSON object."
            }
            foreach ($field in $entry.properties.PSObject.Properties) {
                $value = $field.Value
                if ([string]::IsNullOrWhiteSpace($field.Name) -or ($value -isnot [string] -and $value -isnot [bool] -and $value -isnot [int] -and $value -isnot [long] -and $value -isnot [double] -and $value -isnot [decimal])) {
                    throw "Property '$($field.Name)' on '$($entry.name)' requires a string, number, or Boolean value."
                }
                if ($field.Name -in @('Left', 'Top', 'Width', 'Height')) {
                    if (($value -isnot [int] -and $value -isnot [long]) -or $value -lt [int]::MinValue -or $value -gt [int]::MaxValue) {
                        throw "Geometry '$($field.Name)' on '$($entry.name)' must be a 32-bit integer."
                    }
                    if ($field.Name -in @('Width', 'Height') -and $value -le 0) {
                        throw "Geometry '$($field.Name)' on '$($entry.name)' must be positive."
                    }
                }
                $values[$field.Name] = $value
            }
        }

        if ($null -ne $pictureWidth) {
            if ($values.Contains('Left') -and [long]$values['Left'] -lt 0) {
                throw "Object '$($entry.name)': Left ($($values['Left'])) cannot be negative when picture.width ($pictureWidth) is specified."
            }
            if ($values.Contains('Left') -and $values.Contains('Width') -and ([long]$values['Left'] + [long]$values['Width']) -gt $pictureWidth) {
                throw "Object '$($entry.name)': Left + Width ($($values['Left']) + $($values['Width']) = $([long]$values['Left'] + [long]$values['Width'])) exceeds picture.width ($pictureWidth)."
            }
            elseif ($values.Contains('Width') -and [long]$values['Width'] -gt $pictureWidth) {
                throw "Object '$($entry.name)': Width ($($values['Width'])) exceeds picture.width ($pictureWidth)."
            }
        }
        if ($null -ne $pictureHeight) {
            if ($values.Contains('Top') -and [long]$values['Top'] -lt 0) {
                throw "Object '$($entry.name)': Top ($($values['Top'])) cannot be negative when picture.height ($pictureHeight) is specified."
            }
            if ($values.Contains('Top') -and $values.Contains('Height') -and ([long]$values['Top'] + [long]$values['Height']) -gt $pictureHeight) {
                throw "Object '$($entry.name)': Top + Height ($($values['Top']) + $($values['Height']) = $([long]$values['Top'] + [long]$values['Height'])) exceeds picture.height ($pictureHeight)."
            }
            elseif ($values.Contains('Height') -and [long]$values['Height'] -gt $pictureHeight) {
                throw "Object '$($entry.name)': Height ($($values['Height'])) exceeds picture.height ($pictureHeight)."
            }
        }

        $hasText = $null -ne $entry.PSObject.Properties['text']
        if ($hasText -and ($entry.text -isnot [string] -or $hasActiveX)) {
            throw "text for '$($entry.name)' must be a string on an HMI object."
        }
        $rgb = $null
        if ($null -ne $entry.PSObject.Properties['borderColorRgb']) {
            $rgb = $entry.borderColorRgb
            if ($rgb -isnot [array] -or $rgb.Count -ne 3) {
                throw "borderColorRgb for '$($entry.name)' must contain three integers in 0..255."
            }
            foreach ($component in $rgb) {
                if (($component -isnot [int] -and $component -isnot [long]) -or $component -lt 0 -or $component -gt 255) {
                    throw "borderColorRgb for '$($entry.name)' must contain three integers in 0..255."
                }
            }
            $rgb = [int[]]$rgb
        }
        if ($entry.action -eq 'update' -and $values.Count -eq 0 -and -not $hasText -and $null -eq $rgb) {
            throw "Update '$($entry.name)' requires at least one value."
        }

        $operations.Add([pscustomobject]@{
            Action = $entry.action
            Name = $entry.name
            ObjectType = $(if ($hasObjectType) { $entry.objectType } else { $null })
            ActiveXProgId = $(if ($hasActiveX) { $entry.activeXProgId } else { $null })
            Properties = $values
            HasText = $hasText
            Text = $(if ($hasText) { $entry.text } else { $null })
            BorderColorRgb = $rgb
        })
    }
    [pscustomobject]@{
        SchemaVersion = 1
        PictureMode = $manifest.picture.mode
        PictureName = $(if ($manifest.picture.mode -eq 'active') { $manifest.picture.name } else { $null })
        PictureWidth = $pictureWidth
        PictureHeight = $pictureHeight
        Operations = $operations.ToArray()
    }
}

function ConvertTo-WinCCSourceText {
    param([string]$Text)

    return $Text.Replace("`r`n", "`n").Replace("`r", "`n")
}

# ---- Shared manifest validation (schemas 2 and 3) ----

function Get-WinCCMouseEventTypes {
    return @{ mouseClick = 1; leftButtonDown = 2; leftButtonUp = 3; rightButtonDown = 4; rightButtonUp = 5 }
}

function Assert-WinCCActiveBatch {
    param([object]$Manifest, [string]$Label)

    Assert-WinCCJsonFields $Manifest.picture @('mode', 'name') 'picture' -Required @('mode')
    if ($Manifest.picture.mode -cne 'active' -or $Manifest.picture.name -isnot [string] -or [string]::IsNullOrWhiteSpace($Manifest.picture.name)) {
        throw "$Label batches require an active picture with picture.name."
    }
    if ($Manifest.operations -isnot [array] -or $Manifest.operations.Count -eq 0) {
        throw 'operations must be a nonempty JSON array.'
    }
}

function Assert-WinCCExpectedType {
    param([object]$Value, [string]$Name)

    if (($Value -isnot [string] -and $Value -isnot [int] -and $Value -isnot [long]) -or
        ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value))) {
        throw "expectedType for '$Name' must be the string or integer observed during picture inspection."
    }
}

function Assert-WinCCTagDependencies {
    param([object]$Value, [string]$Context)

    if ($Value -isnot [array]) {
        throw "$Context must be an explicit array (empty only when the body uses no tags)."
    }
    $tagNames = @{}
    foreach ($tag in $Value) {
        if ($tag -isnot [string] -or [string]::IsNullOrWhiteSpace($tag) -or $tagNames.ContainsKey($tag)) {
            throw "$Context must contain unique nonempty tag names."
        }
        $tagNames[$tag] = $true
    }
}

function Test-WinCCVbsWrapper {
    param([string]$Code)

    return $Code -match '(?im)^\s*(?:(?:Public|Private)\s+)?(?:Sub|Function|End\s+Sub|End\s+Function)\b'
}

# ---- Schema 2: VBS/C mouse-event actions ----

function ConvertTo-WinCCEventPlan {
    param([object]$Manifest)

    Assert-WinCCActiveBatch $Manifest 'Event'
    $eventTypes = Get-WinCCMouseEventTypes
    $names = @{}
    $operations = New-Object 'System.Collections.Generic.List[object]'
    foreach ($entry in $Manifest.operations) {
        Assert-WinCCJsonFields $entry @('action', 'name', 'expectedType', 'event', 'language', 'sourceCode', 'tagDependencies', 'existingActionPolicy', 'expectedSourceCode') 'event operation' `
            -Required @('action', 'name', 'expectedType', 'event', 'language', 'sourceCode', 'tagDependencies')
        if ($entry.action -cne 'setEvent') {
            throw "Schema 2 supports only 'setEvent'; keep creation/property changes in a schema 1 batch."
        }
        if ($entry.name -isnot [string] -or [string]::IsNullOrWhiteSpace($entry.name)) {
            throw 'Every event operation requires a nonempty name.'
        }
        if ($names.ContainsKey($entry.name)) {
            throw "Duplicate object name '$($entry.name)' in the event batch."
        }
        $names[$entry.name] = $true
        Assert-WinCCExpectedType $entry.expectedType $entry.name
        if ($entry.event -isnot [string] -or $entry.event -cnotin @($eventTypes.Keys)) {
            throw "Unsupported mouse event for '$($entry.name)'."
        }
        if ($entry.language -isnot [string] -or $entry.language -cnotin @('VBS', 'C')) {
            throw "language for '$($entry.name)' must be 'VBS' or 'C'."
        }
        if ($entry.sourceCode -isnot [string] -or [string]::IsNullOrWhiteSpace($entry.sourceCode)) {
            throw "sourceCode for '$($entry.name)' must contain a reviewed script body."
        }
        if ($entry.language -eq 'VBS' -and (Test-WinCCVbsWrapper $entry.sourceCode)) {
            throw "VBS sourceCode for '$($entry.name)' must omit the Sub/Function wrapper."
        }
        Assert-WinCCTagDependencies $entry.tagDependencies "tagDependencies for '$($entry.name)'"
        $policy = 'preserve'
        if ($null -ne $entry.PSObject.Properties['existingActionPolicy']) {
            $policy = $entry.existingActionPolicy
        }
        if ($policy -isnot [string] -or $policy -cnotin @('preserve', 'replaceSingle')) {
            throw "existingActionPolicy for '$($entry.name)' must be 'preserve' or 'replaceSingle'."
        }
        $hasExpectedSource = $null -ne $entry.PSObject.Properties['expectedSourceCode']
        if (($policy -eq 'replaceSingle' -and (-not $hasExpectedSource -or $entry.expectedSourceCode -isnot [string])) -or
            ($policy -eq 'preserve' -and $hasExpectedSource)) {
            throw "Only replaceSingle requires expectedSourceCode for '$($entry.name)' (the exact reviewed old body)."
        }
        $sourceCode = ConvertTo-WinCCSourceText $entry.sourceCode
        $operations.Add([pscustomobject]@{
            Action = 'setEvent'
            Name = $entry.name
            ExpectedType = $entry.expectedType
            Event = $entry.event
            EventType = $eventTypes[$entry.event]
            Language = $entry.language
            CreationEnum = $(if ($entry.language -eq 'VBS') { 'hmiActionCreationTypeVBScript' } else { 'hmiActionCreationTypeCScript' })
            SourceCode = $sourceCode
            ReadbackSourceCode = $(if ($entry.language -eq 'C') { "`n" + $sourceCode + "`n" } else { $sourceCode + "`n" })
            TagDependencies = @($entry.tagDependencies)
            ExistingActionPolicy = $policy
            ExpectedSourceCode = $(if ($hasExpectedSource) { ConvertTo-WinCCSourceText $entry.expectedSourceCode } else { $null })
            ObjectType = $null
            ActiveXProgId = $null
            BorderColorRgb = $null
        })
    }
    [pscustomobject]@{
        SchemaVersion = 2
        PictureMode = 'active'
        PictureName = $Manifest.picture.name
        Operations = $operations.ToArray()
    }
}

# ---- Shared utilities and COM backends ----
# Get-WinCCGrafexeApplication, Get-WinCCGrafexeConstants and Remove-WinCCComReference are the only functions that
# touch real COM entry points (the picture-switch section adds the two Win32 backends Get-WinCCPictureWindows and
# Set-WinCCActivePictureWindow); the offline tests replace them by name.

function Get-WinCCJsonHash {
    param([object]$Value)

    $json = ConvertTo-Json -InputObject $Value -Depth 30 -Compress
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hash = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($json))
        return [System.BitConverter]::ToString($hash).Replace('-', '').ToLowerInvariant()
    }
    finally {
        $sha.Dispose()
    }
}

function Get-WinCCGrafexeConstants {
    param([object]$Application, [string[]]$Names = @('hmiActionCreationTypeVBScript', 'hmiActionCreationTypeCScript'))

    if (-not ('WinCCGrafexe.TypeLibraryReader' -as [type])) {
        Add-Type -Path (Join-Path $PSScriptRoot 'GrafexeTypeLibrary.cs') -ErrorAction Stop
    }
    $values = [WinCCGrafexe.TypeLibraryReader]::ReadConstants($Application, $Names)
    $constants = @{}
    foreach ($name in $Names) {
        $constants[$name] = $values[$name]
    }
    return $constants
}

function Get-WinCCGrafexeApplication {
    if ($PSVersionTable.PSEdition -ne 'Desktop' -or [System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
        throw 'COM execution requires Windows PowerShell: powershell.exe -NoProfile -STA -File <script> ...'
    }
    try {
        return [System.Runtime.InteropServices.Marshal]::GetActiveObject('Grafexe.Application')
    }
    catch {
        # GetObject starts a new, invisible Grafexe when none is running; the operator could neither see nor save its
        # pictures. Only fall back when an editor process exists.
        if (@(Get-Process -Name 'Grafexe' -ErrorAction SilentlyContinue).Count -eq 0) {
            throw 'Graphics Designer (Grafexe.exe) is not running, so there is nothing to attach to; no hidden instance is created. Start it with wincc-operations (Manage-WinCCApplication.ps1 -Action Launch -Application Grafexe), open the intended picture, and retry.'
        }
        try {
            Add-Type -AssemblyName Microsoft.VisualBasic
            return [Microsoft.VisualBasic.Interaction]::GetObject($null, 'Grafexe.Application')
        }
        catch {
            throw 'Cannot attach to Grafexe.Application. Open the intended WinCC project in Graphics Designer first.'
        }
    }
}

function Remove-WinCCComReference {
    param(
        [object]$Value,
        [switch]$Final
    )

    if ($null -ne $Value -and [System.Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try {
            if ($Final) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
            }
            else {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
            }
        }
        catch {
            Write-Warning "Could not release a COM reference: $($_.Exception.Message)"
        }
    }
}

function Get-WinCCObjectIdentity {
    param([object]$HmiObject, [string]$Context = 'HMI object')

    $properties = $null
    $nameProperty = $null
    try {
        $properties = $HmiObject.Properties
        if ($null -eq $properties) {
            throw "$Context did not return its Properties collection."
        }
        $nameProperty = $properties.Item('ObjectName')
        if ($null -eq $nameProperty) {
            throw "$Context did not return its ObjectName property."
        }
        $objectName = $nameProperty.Value
        if ($objectName -isnot [string] -or [string]::IsNullOrWhiteSpace($objectName)) {
            $returnedType = if ($null -eq $objectName) { 'null' } else { $objectName.GetType().FullName }
            throw "${Context}: ObjectName.Value must be a nonempty string; received '$returnedType'."
        }
    }
    finally {
        Remove-WinCCComReference $nameProperty
        Remove-WinCCComReference $properties
    }
    $objectType = $HmiObject.Type
    if (Test-WinCCIntegerLike $objectType) {
        $objectType = [long]$objectType
    }
    elseif ($objectType -isnot [string] -or [string]::IsNullOrWhiteSpace($objectType)) {
        throw "Object '$objectName' did not return a string or integer Type."
    }
    return [pscustomobject]@{ Name = $objectName; Type = $objectType }
}

function Get-WinCCActionSnapshot {
    param([object]$Action)

    if ($null -eq $Action) {
        throw 'The event action collection returned a null action.'
    }
    if ($null -eq $Action.PSObject.Properties['ScriptType']) {
        return [pscustomobject]@{ Kind = 'NonScript'; Language = $null; ScriptType = $null; SourceCode = $null; Prototype = $null; Compiled = $null }
    }
    $scriptType = $Action.ScriptType
    if (-not (Test-WinCCIntegerLike $scriptType) -or $scriptType -notin @(0, 1)) {
        throw "Unsupported ScriptType '$scriptType'; no action will be replaced."
    }
    $sourceCode = $Action.SourceCode
    $prototype = $Action.Prototype
    $compiled = $Action.Compiled
    if ($sourceCode -isnot [string] -or $prototype -isnot [string] -or $compiled -isnot [bool]) {
        throw 'A script did not return valid SourceCode, Prototype and Compiled properties.'
    }
    return [pscustomobject]@{
        Kind = 'Script'
        Language = $(if ($scriptType -eq 0) { 'VBS' } else { 'C' })
        ScriptType = [int]$scriptType
        SourceCode = ConvertTo-WinCCSourceText $sourceCode
        Prototype = $prototype
        Compiled = $compiled
    }
}

function Get-WinCCCollectionCount {
    param([object]$Collection, [string]$Context)

    $count = $Collection.Count
    if (($count -isnot [int16] -and $count -isnot [int] -and $count -isnot [long]) -or $count -lt 0 -or $count -gt [int]::MaxValue) {
        throw "$Context did not return a valid nonnegative integer Count."
    }
    return [int]$count
}

# ---- Shared COM operation context ----

function New-WinCCContext {
    return [pscustomobject]@{
        Refs = New-Object 'System.Collections.Generic.List[object]'
        Property = $null
        Actions = $null
        Snapshot = $null
    }
}

# Releases every acquired reference in reverse order of acquisition.
function Close-WinCCContext {
    param([object]$Context)

    if ($null -ne $Context) {
        for ($index = $Context.Refs.Count - 1; $index -ge 0; $index--) {
            Remove-WinCCComReference $Context.Refs[$index]
        }
    }
}

# Functions below return a wrapper object so a COM collection is never enumerated by the output pipeline.
function Get-WinCCVerifiedObject {
    param([object]$ObjectCollection, [string]$Name, [object]$ExpectedType, [object]$Context, [string]$Role)

    $hmiObject = $ObjectCollection.Item($Name)
    if ($null -eq $hmiObject) {
        throw "$Role '$Name' was not found."
    }
    [void]$Context.Refs.Add($hmiObject)
    $identity = Get-WinCCObjectIdentity $hmiObject -Context "$Role '$Name'"
    if ($identity.Name -cne $Name) {
        throw "$Role identity mismatch: requested '$Name', received '$($identity.Name)'."
    }
    if ($null -ne $ExpectedType -and
        (($ExpectedType -is [string] -and ($identity.Type -isnot [string] -or $identity.Type -cne $ExpectedType)) -or
        ($ExpectedType -isnot [string] -and ($identity.Type -is [string] -or $identity.Type -ne $ExpectedType)))) {
        throw "$Role '$Name' Type '$($identity.Type)' does not match reviewed expectedType '$ExpectedType'."
    }
    return [pscustomobject]@{ Object = $hmiObject; Identity = $identity }
}

function Get-WinCCObjectProperty {
    param([object]$HmiObject, [string]$PropertyName, [object]$Context, [string]$Description)

    $properties = $HmiObject.Properties
    if ($null -eq $properties) {
        throw "$Description did not return its Properties collection."
    }
    [void]$Context.Refs.Add($properties)
    $property = $properties.Item($PropertyName)
    if ($null -eq $property) {
        throw "$Description has no property '$PropertyName'."
    }
    [void]$Context.Refs.Add($property)
    return [pscustomobject]@{ Property = $property }
}

# Resolves object -> Events.Item(type) -> Actions and validates the returned event.
function Get-WinCCEventSlot {
    param([object]$Target, [object]$Operation, [object]$Context)

    $events = $Target.Events
    if ($null -eq $events) {
        throw "Object '$($Operation.Name)' did not return its Events collection."
    }
    [void]$Context.Refs.Add($events)
    $eventObject = $events.Item($Operation.EventType)
    if ($null -eq $eventObject) {
        throw "Object '$($Operation.Name)' does not support '$($Operation.Event)'."
    }
    [void]$Context.Refs.Add($eventObject)
    $eventType = $eventObject.EventType
    $eventName = $eventObject.EventName
    if (-not (Test-WinCCIntegerLike $eventType) -or $eventType -ne $Operation.EventType -or $eventName -isnot [string] -or [string]::IsNullOrWhiteSpace($eventName)) {
        throw "Object '$($Operation.Name)' did not return the requested event type and name."
    }
    $actions = $eventObject.Actions
    if ($null -eq $actions) {
        throw "Object '$($Operation.Name)' did not return a valid Actions collection."
    }
    [void]$Context.Refs.Add($actions)
    return [pscustomobject]@{
        EventName = $eventName
        EventType = [int]$eventType
        Actions = $actions
        ActionCount = (Get-WinCCCollectionCount $actions 'Actions')
    }
}

function Get-WinCCEventContext {
    param([object]$ObjectCollection, [object]$Operation)

    $context = New-WinCCContext
    try {
        $target = Get-WinCCVerifiedObject -ObjectCollection $ObjectCollection -Name $Operation.Name -ExpectedType $Operation.ExpectedType -Context $context -Role 'Object'
        $slot = Get-WinCCEventSlot -Target $target.Object -Operation $Operation -Context $context
        $context.Actions = $slot.Actions
        $snapshots = New-Object 'System.Collections.Generic.List[object]'
        for ($index = 1; $index -le $slot.ActionCount; $index++) {
            $action = $null
            try {
                $action = $context.Actions.Item($index)
                $snapshots.Add((Get-WinCCActionSnapshot $action))
            }
            finally {
                Remove-WinCCComReference $action
            }
        }
        $context.Snapshot = [pscustomobject]@{
            Name = $target.Identity.Name
            ObjectType = $target.Identity.Type
            EventName = $slot.EventName
            EventType = $slot.EventType
            Actions = $snapshots.ToArray()
        }
        return $context
    }
    catch {
        Close-WinCCContext $context
        throw
    }
}

function Get-WinCCEventChange {
    param([object]$Operation, [object]$Snapshot)

    $actions = @($Snapshot.Actions)
    if ($actions.Count -eq 0 -and $Operation.ExistingActionPolicy -eq 'preserve') {
        return 'Create'
    }
    if ($actions.Count -ne 1 -or $actions[0].Kind -ne 'Script' -or $actions[0].Language -cne $Operation.Language) {
        throw 'Existing actions conflict: only one script of the requested language can be reused or explicitly replaced.'
    }
    $existing = $actions[0]
    if ($Operation.ExistingActionPolicy -eq 'replaceSingle' -and $existing.SourceCode -cne $Operation.ExpectedSourceCode) {
        throw 'Existing SourceCode differs from the reviewed expectedSourceCode.'
    }
    if ($existing.SourceCode -ceq $Operation.ReadbackSourceCode -and $existing.Compiled) {
        return 'Unchanged'
    }
    if ($Operation.ExistingActionPolicy -eq 'replaceSingle') {
        return 'Replace'
    }
    throw 'Existing script differs or is not compiled; preserve policy requires review rather than overwrite or append.'
}

function New-WinCCEventResult {
    param([object]$Operation)

    return [pscustomobject]@{
        Action = 'setEvent'
        Name = $Operation.Name
        Kind = $null
        ExpectedType = $Operation.ExpectedType
        Event = $Operation.Event
        EventType = $Operation.EventType
        Language = $Operation.Language
        SourceCode = $Operation.SourceCode
        ExpectedReadbackSourceCode = $Operation.ReadbackSourceCode
        ActualSourceCode = $null
        ActualLanguage = $null
        ActualScriptType = $null
        Prototype = $null
        TagDependencies = $Operation.TagDependencies
        ExistingActionPolicy = $Operation.ExistingActionPolicy
        ExpectedSourceCode = $Operation.ExpectedSourceCode
        Status = 'NotRun'
        Change = $null
        Created = $false
        AppliedProperties = @()
        MutationAttempted = $false
        EventActionCreated = $false
        SourceAssigned = $false
        ReadbackVerified = $false
        Compiled = $null
        Error = $null
    }
}

function Invoke-WinCCEventOperation {
    param([object]$ObjectCollection, [object]$Operation, [object]$Preflight, [object]$Constants)

    $result = New-WinCCEventResult $Operation
    $result.Status = 'Failed'
    $context = $null
    $scriptAction = $null
    $actual = $null
    try {
        $context = Get-WinCCEventContext -ObjectCollection $ObjectCollection -Operation $Operation
        if ((Get-WinCCJsonHash $context.Snapshot) -cne (Get-WinCCJsonHash $Preflight.Snapshot)) {
            throw 'Object/event state changed after preflight; inspect and approve a new preview.'
        }
        $result.Change = Get-WinCCEventChange -Operation $Operation -Snapshot $context.Snapshot
        if ($result.Change -eq 'Unchanged') {
            $actual = $context.Snapshot.Actions[0]
            $result.ReadbackVerified = $true
            $result.Compiled = $true
        }
        else {
            if ($result.Change -eq 'Create') {
                $result.MutationAttempted = $true
                $scriptAction = $context.Actions.AddAction($Constants[$Operation.CreationEnum])
                $result.EventActionCreated = $null -ne $scriptAction
            }
            else {
                $scriptAction = $context.Actions.Item(1)
            }
            if ($null -eq $scriptAction) {
                throw 'WinCC did not return the script action.'
            }
            $result.MutationAttempted = $true
            $scriptAction.SourceCode = $Operation.SourceCode
            $result.SourceAssigned = $true
            $actual = Get-WinCCActionSnapshot $scriptAction
            $result.Compiled = $actual.Compiled
            if ($actual.Kind -ne 'Script' -or $actual.Language -cne $Operation.Language -or $actual.SourceCode -cne $Operation.ReadbackSourceCode) {
                throw 'Script language or SourceCode readback does not match the approved body.'
            }
            $result.ReadbackVerified = $true
            if (-not $actual.Compiled) {
                throw 'WinCC reports Compiled=False; inspect the partial action and its editor diagnostics.'
            }
        }
        $result.Status = 'Succeeded'
    }
    catch {
        $result.Error = $_.Exception.Message
    }
    finally {
        if ($null -ne $actual) {
            $result.ActualSourceCode = $actual.SourceCode
            $result.ActualLanguage = $actual.Language
            $result.ActualScriptType = $actual.ScriptType
            $result.Prototype = $actual.Prototype
        }
        Remove-WinCCComReference $scriptAction
        Close-WinCCContext $context
    }
    return $result
}

# ---- Shared batch machinery (schemas 2 and 3) ----

function Get-WinCCSnapshotHash {
    param([object]$Preflight, [object]$Resolved, [string]$ResolvedLabel)

    return Get-WinCCJsonHash ([ordered]@{
        $ResolvedLabel = $Resolved
        Objects = @($Preflight | ForEach-Object { $_.Snapshot })
    })
}

# Validates the reviewed preflight report against this exact manifest and returns it.
function Assert-WinCCApprovedPreflight {
    param(
        [object]$Plan, [object]$Report, [string]$ApprovedPath, [bool]$TagsConfirmed, [bool]$AllowUnresolvedTags,
        [int]$SchemaVersion, [string]$ResolvedLabel, [string]$Label
    )

    if ([string]::IsNullOrWhiteSpace($ApprovedPath)) {
        throw "$Label execution requires -ApprovedPreflightPath from a reviewed -PreflightOnly report."
    }
    $approved = Get-Content -LiteralPath $ApprovedPath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $approved -or $approved.Status -cne 'Preflighted' -or $approved.SchemaVersion -ne $SchemaVersion -or
        $approved.ManifestHash -cne $Report.ManifestHash -or $approved.PictureName -cne $Plan.PictureName -or
        $approved.Preflight -isnot [array] -or $approved.Preflight.Count -ne $Plan.Operations.Count -or
        @($approved.Preflight | Where-Object Status -ne 'Ready').Count -gt 0 -or
        $approved.SnapshotHash -isnot [string] -or $approved.SnapshotHash -cnotmatch '^[0-9a-f]{64}$') {
        throw 'The approved report is not a successful preflight for this exact manifest and picture.'
    }
    $resolved = $approved.$ResolvedLabel
    if ((Get-WinCCSnapshotHash -Preflight $approved.Preflight -Resolved $resolved -ResolvedLabel $ResolvedLabel) -cne $approved.SnapshotHash) {
        throw 'The approved preflight snapshot was altered; run and review a new preflight.'
    }
    $hasTags = @($Plan.Operations | Where-Object { $_.TagDependencies.Count -gt 0 }).Count -gt 0
    if ($hasTags -and -not $TagsConfirmed -and -not $AllowUnresolvedTags) {
        throw 'Verify listed tags and supply -ConfirmedTagDependencies, or explicitly accept configuration with missing/unverified tags using -AllowUnresolvedTagDependencies.'
    }
    $Report.TagDependenciesVerification = $(if (-not $hasTags) { 'NoneDeclared' } elseif ($AllowUnresolvedTags) { 'DeferredByOperator' } else { 'OperatorAsserted' })
    return $approved
}

# Attaches once. Constants are resolved by the caller before the picture is touched.
function Open-WinCCPictureSession {
    param([object]$Report)

    $session = [pscustomobject]@{ App = $null; Doc = $null; Objects = $null }
    $session.App = Get-WinCCGrafexeApplication
    if ($null -eq $session.App) {
        throw 'Graphics Designer did not return an application object.'
    }
    $Report.Connected = $true
    return $session
}

# Resolves the target picture through the Documents listing instead of Application.ActiveDocument. The manual (p. 2668)
# says ActiveDocument is the picture that has the input focus and that focus can move when another editor accesses a
# picture; it recommends referencing a picture unambiguously through Documents. The name is the picture's path relative to
# GraCS, matched whole and without case or extension ("Electronics\Framework\Navigation.Pdl"): from V8 the same file name
# can exist in several folders, so the folder is part of the name and a bare name means a picture directly in GraCS (see
# Test-WinCCPictureNameMatch). "Process.pdl" finds a picture whose Document.Name is "Process" (unsaved) or "Process.pdl".
# Without a name (legacy single-object flags) the active picture is used, as before.
function Open-WinCCTargetDocument {
    param([object]$Session, [string]$PictureName, [string]$NoPictureMessage = 'No active picture; activate and confirm the intended picture.')

    if ([string]::IsNullOrWhiteSpace($PictureName)) {
        $Session.Doc = $Session.App.ActiveDocument
        if ($null -eq $Session.Doc) {
            throw $NoPictureMessage
        }
        return
    }
    $documents = $Session.App.Documents
    if ($null -eq $documents) {
        throw 'Graphics Designer did not return its Documents listing.'
    }
    $found = $null
    try {
        $listed = New-Object 'System.Collections.Generic.List[string]'
        $matched = New-Object 'System.Collections.Generic.List[string]'
        $count = [int]$documents.Count
        for ($index = 1; $index -le $count; $index++) {
            $candidate = $documents.Item($index)
            $keep = $false
            try {
                $candidateName = [string]$candidate.Name
                $candidatePath = [string]$candidate.Path
                $listed.Add($candidateName)
                if (Test-WinCCPictureNameMatch -Requested $PictureName -DocumentName $candidateName -DocumentPath $candidatePath) {
                    $matched.Add("$candidateName ($candidatePath)")
                    if ($null -eq $found) {
                        $found = $candidate
                        $keep = $true
                    }
                }
            }
            finally {
                if (-not $keep) {
                    Remove-WinCCComReference $candidate
                }
            }
        }
        if ($matched.Count -eq 0) {
            throw "No open picture is named '$PictureName'. Open pictures: $($listed -join ', '). A picture in a subfolder is named with its folder (Electronics\Framework\Navigation.Pdl) and a name without a folder means a picture directly in GraCS. Open it first if it is not open (-OpenPicture opens a saved file); the picture is addressed through the Documents listing, not through whichever picture has the focus."
        }
        if ($matched.Count -gt 1) {
            throw "More than one open picture is named '$PictureName' ($($matched -join '; ')); nothing was changed. Close the duplicate in the editor."
        }
        $Session.Doc = $found
        $found = $null
    }
    finally {
        Remove-WinCCComReference $found
        Remove-WinCCComReference $documents
    }
}

function Open-WinCCTargetPictureObjects {
    param([object]$Session, [string]$PictureName, [string]$NoPictureMessage = 'No active picture; activate and confirm the intended picture.')

    Open-WinCCTargetDocument -Session $Session -PictureName $PictureName -NoPictureMessage $NoPictureMessage
    $Session.Objects = $Session.Doc.HMIObjects
    if ($null -eq $Session.Objects) {
        throw 'The target picture did not return its HMIObjects collection.'
    }
}

function Close-WinCCPictureSession {
    param([object]$Session)

    if ($null -ne $Session) {
        Remove-WinCCComReference $Session.Objects
        Remove-WinCCComReference $Session.Doc
        Remove-WinCCComReference $Session.App -Final
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        [System.GC]::Collect()
    }
}

# Reads every operation without mutating anything. Kind is 'event' (schema 2) or 'dynamic' (schema 3).
function Invoke-WinCCBatchPreflight {
    param([object]$Plan, [object]$ObjectCollection, [ValidateSet('event', 'dynamic')][string]$Kind)

    $items = New-Object 'System.Collections.Generic.List[object]'
    foreach ($operation in $Plan.Operations) {
        $context = $null
        $item = [pscustomobject]@{ Name = $operation.Name; Action = $operation.Action; Status = 'Failed'; Change = $null; Snapshot = $null; Error = $null }
        try {
            if ($Kind -eq 'event') {
                $context = Get-WinCCEventContext -ObjectCollection $ObjectCollection -Operation $operation
                $item.Snapshot = $context.Snapshot
                $item.Change = Get-WinCCEventChange -Operation $operation -Snapshot $context.Snapshot
            }
            else {
                $context = Get-WinCCDynamicContext -ObjectCollection $ObjectCollection -Operation $operation
                $item.Snapshot = $context.Snapshot
                $item.Change = Get-WinCCDynamicChange -Operation $operation -Snapshot $context.Snapshot
            }
            $item.Status = 'Ready'
        }
        catch {
            $item.Error = $_.Exception.Message
        }
        finally {
            Close-WinCCContext $context
        }
        $items.Add($item)
    }
    return $items.ToArray()
}

function Complete-WinCCBatchReport {
    param([object]$Report, [string]$Label)

    $Report.Succeeded = @($Report.Results | Where-Object Status -eq 'Succeeded').Count
    $Report.Failed = @($Report.Results | Where-Object Status -eq 'Failed').Count
    $Report.NotRun = @($Report.Results | Where-Object Status -eq 'NotRun').Count
    $Report | ConvertTo-Json -Depth 20
    if ($Report.Status -eq 'Failed') {
        throw "WinCC $Label batch failed: $($Report.Error) Inspect the report and any partial configuration before retrying."
    }
}

# Resolves the named enums once and rejects anything the type library did not supply.
function Resolve-WinCCEnums {
    param([object]$Application, [string[]]$Names)

    $constants = Get-WinCCGrafexeConstants $Application -Names $Names
    $resolved = [ordered]@{}
    foreach ($name in $Names) {
        if ($null -eq $constants -or -not $constants.ContainsKey($name) -or $constants[$name] -isnot [int]) {
            throw "The attached instance did not supply the integer enum '$name'; no numeric fallback is allowed."
        }
        $resolved[$name] = $constants[$name]
    }
    return [pscustomobject]@{ Constants = $constants; Resolved = [pscustomobject]$resolved }
}

function Invoke-WinCCEventBatch {
    param([object]$Plan, [object]$Report, [switch]$ReadOnly, [string]$ApprovedPath, [switch]$TagsConfirmed, [switch]$AllowUnresolvedTags)

    $approved = $null
    $creationNames = @('hmiActionCreationTypeVBScript', 'hmiActionCreationTypeCScript')
    if (-not $ReadOnly) {
        $approved = Assert-WinCCApprovedPreflight -Plan $Plan -Report $Report -ApprovedPath $ApprovedPath -TagsConfirmed ([bool]$TagsConfirmed) -AllowUnresolvedTags ([bool]$AllowUnresolvedTags) `
            -SchemaVersion 2 -ResolvedLabel 'ResolvedCreationTypes' -Label 'Event'
    }

    $session = $null
    try {
        $session = Open-WinCCPictureSession $Report
        $enums = Resolve-WinCCEnums -Application $session.App -Names $creationNames
        $constants = $enums.Constants
        $Report.ResolvedCreationTypes = $enums.Resolved
        Open-WinCCTargetPictureObjects $session -PictureName $Plan.PictureName
        $Report.Preflight = @(Invoke-WinCCBatchPreflight -Plan $Plan -ObjectCollection $session.Objects -Kind event)
        if (@($Report.Preflight | Where-Object Status -eq 'Failed').Count -gt 0) {
            throw 'Read-only preflight found conflicts or unsupported objects/events; no operations were applied.'
        }
        $Report.SnapshotHash = Get-WinCCSnapshotHash -Preflight $Report.Preflight -Resolved $Report.ResolvedCreationTypes -ResolvedLabel 'ResolvedCreationTypes'
        $Report.Validation = 'ReadOnlyPreflight'
        if ($ReadOnly) {
            $Report.Status = 'Preflighted'
        }
        else {
            if ($Report.SnapshotHash -cne $approved.SnapshotHash) {
                throw 'Picture/event state or creation enums changed since the approved preflight; no operations were applied.'
            }
            $Report.Validation = 'ApprovedPreflightAndReadback'
            for ($index = 0; $index -lt $Plan.Operations.Count; $index++) {
                $result = Invoke-WinCCEventOperation -ObjectCollection $session.Objects -Operation $Plan.Operations[$index] -Preflight $Report.Preflight[$index] -Constants $constants
                $Report.Results[$index] = $result
                $Report.MutationAttempted = $Report.MutationAttempted -or $result.MutationAttempted
                if ($result.Status -eq 'Failed') {
                    throw "Object '$($result.Name)': $($result.Error)"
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
    Complete-WinCCBatchReport -Report $Report -Label 'event'
}

# ---- Picture switching: list, activate and open pictures ----
# The manual documents Application.ActiveDocument only as a getter (p. 2668: the picture with the input focus) and Document
# has no Activate method (V8.0 Upd9, observed 2026-10-15), so no documented COM call makes a picture the active one.
# -ActivatePicture activates an open picture's MDI child window with the standard
# WM_MDIACTIVATE message (the only route for a new, unsaved picture); -OpenPicture opens a saved .pdl file with
# Application.Documents.Open (manual p. 2371), which on an already open picture only brings it forward. Both read
# ActiveDocument back through COM and report success only if the requested picture is really active. These modes change
# which picture is in front or open; they never read or write picture content, never save and never close.
# Get-WinCCPictureWindows and Set-WinCCActivePictureWindow are the only functions that touch Win32; the offline test
# replaces them by name.

# The identity of a picture name: the path relative to GraCS with '\' separators, no leading '\', no .pdl extension, lower
# case ("Electronics\Framework\Navigation"). From WinCC V8 the same file name can exist in several folders under GraCS and
# the editor and all references use "folder\Name.Pdl", so the folder is part of the name and is never dropped. A rooted
# path (drive or UNC) keeps its full form.
function ConvertTo-WinCCPictureKey {
    param([string]$Name)

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return ''
    }
    $text = $Name.Trim().Replace('/', '\')
    if ($text -cnotmatch '^(?:[A-Za-z]:\\|\\\\)') {
        $text = $text.TrimStart('\')
    }
    if ($text -match '(?i)\.pdl$') {
        $text = $text.Substring(0, $text.Length - 4)
    }
    return $text.ToLowerInvariant()
}

# The last segment of the identity: the picture's own name without its folder.
function Get-WinCCPictureLeafKey {
    param([string]$Name)

    $key = ConvertTo-WinCCPictureKey $Name
    return $key.Substring($key.LastIndexOf('\') + 1)
}

function Test-WinCCRootedName {
    param([string]$Name)

    return (-not [string]::IsNullOrWhiteSpace($Name)) -and $Name.Trim() -match '^(?:[A-Za-z]:[\\/]|\\\\)'
}

# The picture file of a document when it is known. Observed: Document.Path is the full file path of a saved picture and
# only the name of an unsaved one; the manual says it returns the folder, so a rooted path without .pdl is a folder.
function Get-WinCCDocumentFilePath {
    param([string]$Name, [string]$Path)

    if (-not (Test-WinCCRootedName $Path)) {
        return $null
    }
    if ($Path -match '(?i)\.(pdl|pdt)$') {
        return $Path
    }
    return (Join-Path -Path $Path -ChildPath $Name)
}

# Does the open document (Name, Path) have the requested name? Exact, never by file name alone:
# - A rooted request is compared with the document's file path.
# - A request with a folder ("Electronics\Framework\Navigation.Pdl") must equal Document.Name when that carries the folder,
#   or, when Name is only the file name of a saved picture, the end of its file path starting at a GraCS folder.
# - A bare request ("Navigation.Pdl") means a picture directly in GraCS (or an unsaved one), never one in a subfolder.
# Fails closed: when the folder of a document cannot be established, a folder-qualified request does not match it.
function Test-WinCCPictureNameMatch {
    param([string]$Requested, [string]$DocumentName, [string]$DocumentPath)

    $requestKey = ConvertTo-WinCCPictureKey $Requested
    if ($requestKey -eq '') {
        return $false
    }
    $file = Get-WinCCDocumentFilePath -Name $DocumentName -Path $DocumentPath
    if (Test-WinCCRootedName $Requested) {
        return ($null -ne $file) -and ((ConvertTo-WinCCPictureKey $file) -eq $requestKey)
    }
    $nameKey = ConvertTo-WinCCPictureKey $DocumentName
    if ($nameKey.Contains('\')) {
        return $nameKey -eq $requestKey
    }
    if ($null -ne $file) {
        $fileKey = ConvertTo-WinCCPictureKey $file
        if ($fileKey.Contains('\gracs\')) {
            return $fileKey.EndsWith('\gracs\' + $requestKey, [StringComparison]::Ordinal)
        }
        # A picture outside any GraCS folder (a template such as @GLOBAL.PDT) has no folder relative to GraCS.
        return $nameKey -eq $requestKey
    }
    return $nameKey -eq $requestKey
}

# Windows: objects with Title and Handle. Returns the single matching window or throws with the available names.
function Resolve-WinCCPictureWindow {
    param([object[]]$Windows, [string]$Name)

    if ((ConvertTo-WinCCPictureKey $Name) -eq '') {
        throw 'The picture name is empty.'
    }
    if (Test-WinCCRootedName $Name) {
        throw "-ActivatePicture takes the picture's name as the editor shows it (folder\Name.Pdl relative to GraCS), not a full path. To bring a saved picture forward by its path use -OpenPicture."
    }
    $found = @($Windows | Where-Object { Test-WinCCPictureNameMatch -Requested $Name -DocumentName $_.Title -DocumentPath $null })
    $available = (@($Windows | ForEach-Object { $_.Title }) -join ', ')
    if ($found.Count -eq 0) {
        throw "No open picture window is named '$Name'. Open pictures: $available. A picture in a subfolder is named with its folder (Electronics\Framework\Navigation.Pdl); a name without a folder means a picture directly in GraCS."
    }
    if ($found.Count -gt 1) {
        throw "More than one open picture window matches '$Name' ($(($found | ForEach-Object { $_.Title }) -join ', ')); nothing was switched."
    }
    return $found[0]
}

function Initialize-WinCCMdiType {
    if ('WinCCMdi' -as [type]) {
        return
    }
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class WinCCMdi
{
    private delegate bool EnumProc(IntPtr hwnd, IntPtr lParam);

    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumProc proc, IntPtr lParam);
    [DllImport("user32.dll")] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string className, string title);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder text, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int max);
    [DllImport("user32.dll")] private static extern int GetWindowTextLength(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hwnd, int command);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam);

    private const int WM_MDIACTIVATE = 0x0222;
    private const int SW_RESTORE = 9;

    public static IntPtr FindMdiClient(IntPtr main)
    {
        IntPtr found = IntPtr.Zero;
        EnumChildWindows(main, delegate(IntPtr hwnd, IntPtr lParam)
        {
            StringBuilder name = new StringBuilder(64);
            GetClassName(hwnd, name, name.Capacity);
            if (name.ToString() == "MDIClient") { found = hwnd; return false; }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    // Direct children of the MDI client window: one per open picture.
    public static object[][] ListChildren(IntPtr client)
    {
        List<object[]> result = new List<object[]>();
        IntPtr child = IntPtr.Zero;
        while ((child = FindWindowEx(client, child, null, null)) != IntPtr.Zero)
        {
            int length = GetWindowTextLength(child);
            StringBuilder title = new StringBuilder(length + 1);
            GetWindowText(child, title, title.Capacity);
            result.Add(new object[] { child.ToInt64(), title.ToString(), IsIconic(child), IsWindowVisible(child) });
        }
        return result.ToArray();
    }

    public static void Activate(IntPtr client, IntPtr child)
    {
        if (IsIconic(child)) { ShowWindow(child, SW_RESTORE); }
        SendMessage(client, WM_MDIACTIVATE, child, IntPtr.Zero);
    }
}
'@
}

# Win32 backend: the open picture windows of the single Grafexe process.
function Get-WinCCPictureWindows {
    $processes = @(Get-Process -Name 'Grafexe' -ErrorAction SilentlyContinue)
    if ($processes.Count -ne 1) {
        throw "Expected exactly one Grafexe process, found $($processes.Count). Start Graphics Designer with wincc-operations first."
    }
    $main = [IntPtr]$processes[0].MainWindowHandle
    if ($main -eq [IntPtr]::Zero) {
        throw 'Grafexe has no main window handle.'
    }
    Initialize-WinCCMdiType
    $client = [WinCCMdi]::FindMdiClient($main)
    if ($client -eq [IntPtr]::Zero) {
        throw 'The MDI client window of Graphics Designer was not found.'
    }
    $windows = foreach ($child in [WinCCMdi]::ListChildren($client)) {
        # Windows without a title are not pictures (an unnamed helper child was seen next to six open documents).
        if ([string]::IsNullOrWhiteSpace([string]$child[1])) {
            continue
        }
        [pscustomobject]@{ Handle = [long]$child[0]; Title = [string]$child[1]; Minimized = [bool]$child[2]; Visible = [bool]$child[3] }
    }
    return [pscustomobject]@{ Client = [long]$client; Windows = @($windows) }
}

# Win32 backend: brings one picture window to the front.
function Set-WinCCActivePictureWindow {
    param([long]$Client, [long]$Handle)

    Initialize-WinCCMdiType
    [WinCCMdi]::Activate([IntPtr]$Client, [IntPtr]$Handle)
}

function Get-WinCCActivePictureName {
    param([object]$Application)

    $document = $null
    try {
        $document = $Application.ActiveDocument
        if ($null -eq $document) {
            return $null
        }
        return [string]$document.Name
    }
    finally {
        Remove-WinCCComReference $document
    }
}

# A switch is reported as done only when ActiveDocument reads back as the requested picture.
function Wait-WinCCActivePicture {
    param([object]$Application, [string]$Name, [int]$TimeoutMs = 3000)

    $deadline = [DateTime]::UtcNow.AddMilliseconds($TimeoutMs)
    do {
        $active = Get-WinCCActivePictureName $Application
        if ((ConvertTo-WinCCPictureKey $active) -eq (ConvertTo-WinCCPictureKey $Name)) {
            return $active
        }
        Start-Sleep -Milliseconds 100
    } while ([DateTime]::UtcNow -lt $deadline)
    return $active
}

# Drive-absolute or UNC .pdl file that exists; the result never depends on the process working folder.
function Resolve-WinCCOpenPath {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or $Path -cnotmatch '^(?:[A-Za-z]:\\|\\\\[^\\/]+\\[^\\/]+\\)' -or $Path.IndexOfAny([IO.Path]::GetInvalidPathChars()) -ge 0 -or $Path.IndexOfAny([char[]]'*?') -ge 0) {
        throw '-OpenPicture must be an absolute file path (drive or UNC) without wildcards, for example C:\Project\Demo\GraCS\Process.pdl.'
    }
    $full = [IO.Path]::GetFullPath($Path)
    if ([IO.Path]::GetExtension($full) -ine '.pdl') {
        throw '-OpenPicture must name a .pdl file.'
    }
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) {
        throw "The picture file '$full' does not exist; nothing was opened."
    }
    return $full
}

function Test-WinCCSamePath {
    param([string]$Left, [string]$Right)

    if ([string]::IsNullOrWhiteSpace($Left) -or [string]::IsNullOrWhiteSpace($Right)) {
        return $false
    }
    try {
        return [string]::Equals([IO.Path]::GetFullPath($Left), [IO.Path]::GetFullPath($Right), [StringComparison]::OrdinalIgnoreCase)
    }
    catch {
        return $false
    }
}

# Name and Path of every open document. An unsaved picture reports only its name as Path, so it never equals a file path.
function Get-WinCCOpenDocumentPaths {
    param([object]$Application)

    $documents = $Application.Documents
    try {
        $result = New-Object 'System.Collections.Generic.List[object]'
        for ($index = 1; $index -le [int]$documents.Count; $index++) {
            $document = $documents.Item($index)
            try {
                $result.Add([pscustomobject]@{ Name = [string]$document.Name; Path = [string]$document.Path })
            }
            finally {
                Remove-WinCCComReference $document
            }
        }
        return $result.ToArray()
    }
    finally {
        Remove-WinCCComReference $documents
    }
}

# An open is reported as done only when the active picture is the requested file: same file name and same stored path.
function Wait-WinCCOpenedPicture {
    param([object]$Application, [string]$FullPath, [int]$TimeoutMs = 3000)

    $leaf = Get-WinCCPictureLeafKey $FullPath
    $deadline = [DateTime]::UtcNow.AddMilliseconds($TimeoutMs)
    do {
        $document = $Application.ActiveDocument
        try {
            $identity = $(if ($null -eq $document) { $null } else { [pscustomobject]@{ Name = [string]$document.Name; Path = [string]$document.Path } })
        }
        finally {
            Remove-WinCCComReference $document
        }
        if ($null -ne $identity -and (Get-WinCCPictureLeafKey $identity.Name) -eq $leaf -and (Test-WinCCSamePath $identity.Path $FullPath)) {
            return $identity
        }
        Start-Sleep -Milliseconds 100
    } while ([DateTime]::UtcNow -lt $deadline)
    return $identity
}

# Name and Path of the active document, or $null.
function Get-WinCCActivePictureIdentity {
    param([object]$Application)

    $document = $null
    try {
        $document = $Application.ActiveDocument
        if ($null -eq $document) {
            return $null
        }
        return [pscustomobject]@{ Name = [string]$document.Name; Path = [string]$document.Path }
    }
    finally {
        Remove-WinCCComReference $document
    }
}

# The same open document: Document.Name and Path read from both (an unsaved picture's Path is its name).
function Test-WinCCSameDocument {
    param([object]$Left, [object]$Right)

    return ($null -ne $Left) -and ($null -ne $Right) -and ($Left.Name -ieq $Right.Name) -and ($Left.Path -ieq $Right.Path)
}

# Opens a saved picture file with Documents.Open (visible mode) and confirms by file path that it is now the active picture.
# The visible-mode constant is read from the installed type library (observed 1; the manual's parameter table names it differently).
function Open-WinCCPictureFile {
    param([object]$Application, [string]$FullPath, [object]$Report)

    $constantName = 'hmiOpenDocumentTypeVisible'
    $visible = (Get-WinCCGrafexeConstants -Application $Application -Names @($constantName))[$constantName]
    $documents = $Application.Documents
    $opened = $null
    try {
        $opened = $documents.Open($FullPath, $visible)
    }
    finally {
        Remove-WinCCComReference $opened
        Remove-WinCCComReference $documents
    }
    $identity = Wait-WinCCOpenedPicture -Application $Application -FullPath $FullPath
    if ($null -ne $identity) {
        $Report.ActiveAfter = $identity.Name
        $Report.ActivePathAfter = $identity.Path
    }
    if ($null -eq $identity -or -not (Test-WinCCSamePath $identity.Path $FullPath)) {
        throw "Documents.Open returned, but the active picture is '$($Report.ActiveAfter)' ('$($Report.ActivePathAfter)'), not '$FullPath'. Check the editor before retrying."
    }
}

# The pictures are taken from the Documents listing (Name and Path), which is authoritative. Window titles are not: after a
# SaveAs into a subfolder the title kept the bare file name (NewPdl2.Pdl) while Document.Name became NewGR\NewPdl2.Pdl.
# A saved picture is brought forward by its file (Documents.Open on an open picture only activates it, observed); an unsaved
# one has no file, so its window is activated with WM_MDIACTIVATE (its title is its Document.Name).
function Invoke-WinCCPictureSwitch {
    param([ValidateSet('List', 'Activate', 'Open')][string]$Mode, [string]$Target, [switch]$WhatIfOnly)

    $report = [pscustomobject]@{
        Status = 'NotExecuted'
        Mode = $Mode
        Requested = $Target
        Connected = $false
        ActiveBefore = $null
        ActiveAfter = $null
        AlreadyOpen = $null
        ActivePathAfter = $null
        Pictures = @()
        Error = $null
    }
    $session = $null
    try {
        if ($Mode -eq 'Open') {
            $fullPath = Resolve-WinCCOpenPath $Target
            $report.Requested = $fullPath
        }
        if ($Mode -eq 'Activate' -and (Test-WinCCRootedName $Target)) {
            throw "-ActivatePicture takes the picture's name as the editor shows it (folder\Name.Pdl relative to GraCS), not a full path. To bring a saved picture forward by its path use -OpenPicture."
        }
        if ($WhatIfOnly) {
            $report | ConvertTo-Json -Depth 6
            return
        }
        $session = Open-WinCCPictureSession $report
        $application = $session.App
        $active = Get-WinCCActivePictureIdentity $application
        $report.ActiveBefore = $(if ($null -ne $active) { $active.Name } else { $null })
        $listed = @(Get-WinCCOpenDocumentPaths $application)
        if ($Mode -eq 'Open') {
            $report.AlreadyOpen = @($listed | Where-Object { Test-WinCCSamePath $_.Path $fullPath }).Count -gt 0
            Open-WinCCPictureFile -Application $application -FullPath $fullPath -Report $report
            $report.Status = $(if ($report.AlreadyOpen) { 'AlreadyOpenActivated' } else { 'Opened' })
        }
        elseif ($Mode -eq 'List') {
            $report.Pictures = @($listed | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Path = $_.Path; Active = (Test-WinCCSameDocument $_ $active) } })
            $report.Status = 'Listed'
        }
        else {
            $found = @($listed | Where-Object { Test-WinCCPictureNameMatch -Requested $Target -DocumentName $_.Name -DocumentPath $_.Path })
            if ($found.Count -eq 0) {
                throw "No open picture is named '$Target'. Open pictures: $(($listed | ForEach-Object { $_.Name }) -join ', '). A picture in a subfolder is named with its folder (Electronics\Framework\Navigation.Pdl); a name without a folder means a picture directly in GraCS."
            }
            if ($found.Count -gt 1) {
                throw "More than one open picture matches '$Target' ($(($found | ForEach-Object { "$($_.Name) ($($_.Path))" }) -join '; ')); nothing was switched."
            }
            $picture = $found[0]
            $file = Get-WinCCDocumentFilePath -Name $picture.Name -Path $picture.Path
            if (Test-WinCCSameDocument $picture $active) {
                $report.ActiveAfter = $picture.Name
                $report.ActivePathAfter = $picture.Path
                $report.Status = 'AlreadyActive'
            }
            elseif ($null -ne $file -and $file -match '(?i)\.pdl$') {
                Open-WinCCPictureFile -Application $application -FullPath $file -Report $report
                $report.Status = 'Activated'
            }
            else {
                $snapshot = Get-WinCCPictureWindows
                $window = Resolve-WinCCPictureWindow -Windows $snapshot.Windows -Name $picture.Name
                Set-WinCCActivePictureWindow -Client $snapshot.Client -Handle $window.Handle
                $report.ActiveAfter = Wait-WinCCActivePicture -Application $application -Name $picture.Name
                if ((ConvertTo-WinCCPictureKey $report.ActiveAfter) -ne (ConvertTo-WinCCPictureKey $picture.Name)) {
                    throw "The window '$($window.Title)' was sent the activation message, but ActiveDocument still reads '$($report.ActiveAfter)'. Activate the picture by hand and retry."
                }
                $report.Status = 'Activated'
            }
        }
    }
    catch {
        $report.Status = 'Failed'
        $report.Error = $_.Exception.Message
    }
    finally {
        Close-WinCCPictureSession $session
    }
    $report | ConvertTo-Json -Depth 6
    if ($report.Status -eq 'Failed') {
        throw "WinCC picture switch failed: $($report.Error)"
    }
}

# ---- Load modular executor libraries (scripts\lib\*.ps1) ----
$winccLibDir = if (-not [string]::IsNullOrEmpty($PSScriptRoot)) { Join-Path $PSScriptRoot 'lib' } elseif (Get-Variable -Name 'WinCCExecutorLibDir' -Scope Script -ErrorAction SilentlyContinue) { $script:WinCCExecutorLibDir } else { $null }
if ([string]::IsNullOrWhiteSpace($winccLibDir) -or -not (Test-Path -LiteralPath $winccLibDir -PathType Container)) {
    throw "WinCC executor library directory not found: '$winccLibDir'."
}
foreach ($winccLibFile in @('Schema3Dynamics.ps1', 'PictureInspect.ps1', 'PictureSave.ps1', 'Schema1Operations.ps1')) {
    . (Join-Path $winccLibDir $winccLibFile)
}


if ($InspectPicture) {
    foreach ($parameterName in @('NewPicture', 'Left', 'Top', 'Width', 'Height', 'Properties', 'PropertiesJson', 'BorderColorRgb')) {
        if ($PSBoundParameters.ContainsKey($parameterName)) {
            throw "Picture inspection is read-only and does not accept -$parameterName."
        }
    }
    Invoke-WinCCPictureInspection -PictureName $ConfirmedPictureName -WhatIfOnly:$WhatIfPreference
    return
}

if ($PSCmdlet.ParameterSetName -in @('ListPictures', 'ActivatePicture', 'OpenPicture')) {
    foreach ($parameterName in @('NewPicture', 'Left', 'Top', 'Width', 'Height', 'Properties', 'PropertiesJson', 'BorderColorRgb')) {
        if ($PSBoundParameters.ContainsKey($parameterName)) {
            throw "Picture switching does not accept -$parameterName."
        }
    }
    switch ($PSCmdlet.ParameterSetName) {
        'ListPictures' { Invoke-WinCCPictureSwitch -Mode List -WhatIfOnly:$WhatIfPreference }
        'ActivatePicture' { Invoke-WinCCPictureSwitch -Mode Activate -Target $ActivatePicture -WhatIfOnly:$WhatIfPreference }
        'OpenPicture' { Invoke-WinCCPictureSwitch -Mode Open -Target $OpenPicture -WhatIfOnly:$WhatIfPreference }
    }
    return
}

if ($SavePicture) {
    foreach ($parameterName in @('NewPicture', 'Left', 'Top', 'Width', 'Height', 'Properties', 'PropertiesJson', 'BorderColorRgb')) {
        if ($PSBoundParameters.ContainsKey($parameterName)) {
            throw "Picture saving does not accept -$parameterName."
        }
    }
    if ($PSBoundParameters.ContainsKey('SavePath') -and [string]::IsNullOrWhiteSpace($SavePath)) {
        throw '-SavePath cannot be empty; omit it to save the picture under its current name.'
    }
    if ($PreflightOnly -and $ConfirmSave) {
        throw '-ConfirmSave belongs to execution, not preflight.'
    }
    if (-not $WhatIfPreference -and [string]::IsNullOrWhiteSpace($ConfirmedPictureName)) {
        throw 'Name the picture to save with -ConfirmedPictureName (it is looked up among the open pictures).'
    }
    $savePlan = Get-WinCCPictureSavePlan -PictureName $ConfirmedPictureName -SavePath $SavePath -NameOptional:$WhatIfPreference
    if ($CreateFolder -and $null -eq $savePlan.RelativeTarget) {
        throw '-CreateFolder applies only to a -SavePath that is a picture name relative to GraCS (for example NewGR\Picture1.Pdl); it creates the missing folders inside GraCS and nothing else.'
    }
    if (-not $WhatIfPreference -and -not $PreflightOnly -and -not $ConfirmSave) {
        throw 'Review the -PreflightOnly report, then supply -ConfirmSave to execute the picture save.'
    }
    Invoke-WinCCPictureSave -Plan $savePlan -PictureName $ConfirmedPictureName -ReadOnly:$PreflightOnly -AllowOverwrite:$AllowOverwrite -CreateFolder:$CreateFolder -WhatIfOnly:$WhatIfPreference
    return
}

$isBatch = $PSCmdlet.ParameterSetName -in @('BatchFile', 'BatchJson')
if ($isBatch) {
    foreach ($parameterName in @('NewPicture', 'Left', 'Top', 'Width', 'Height', 'Properties', 'PropertiesJson', 'BorderColorRgb')) {
        if ($PSBoundParameters.ContainsKey($parameterName)) {
            throw "Batch mode does not accept -$parameterName; put values in the manifest."
        }
    }
    if ($PSCmdlet.ParameterSetName -eq 'BatchFile') {
        $ManifestJson = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 -ErrorAction Stop
    }
    $plan = ConvertTo-WinCCBatchPlan -Json $ManifestJson
    if ($ValidateOnly -and $PreflightOnly) {
        throw '-ValidateOnly and -PreflightOnly are separate validation modes.'
    }
    if ($ConfirmedTagDependencies -and $AllowUnresolvedTagDependencies) {
        throw '-ConfirmedTagDependencies and -AllowUnresolvedTagDependencies are mutually exclusive.'
    }
    if ($plan.SchemaVersion -eq 1 -and ($PreflightOnly -or $PSBoundParameters.ContainsKey('ApprovedPreflightPath') -or $ConfirmedTagDependencies -or $AllowUnresolvedTagDependencies -or $AcceptUnverifiedDynamics)) {
        throw 'Preflight/approval/tag-dependency flags apply only to schema 2 and 3 batches.'
    }
    if ($AcceptUnverifiedDynamics -and $plan.SchemaVersion -ne 3) {
        throw '-AcceptUnverifiedDynamics applies only to schema 3 batches.'
    }
    if (($ValidateOnly -or $PreflightOnly) -and ($PSBoundParameters.ContainsKey('ApprovedPreflightPath') -or $ConfirmedTagDependencies -or $AllowUnresolvedTagDependencies -or $AcceptUnverifiedDynamics)) {
        throw 'Approval and tag confirmation belong to execution, not validation or preflight.'
    }
    $report = [pscustomobject]@{
        SchemaVersion = $plan.SchemaVersion
        Status = 'Validated'
        Validation = 'StructureOnly'
        PictureMode = $plan.PictureMode
        PictureName = $plan.PictureName
        PictureWidth = $(if ($plan.PSObject.Properties['PictureWidth']) { $plan.PictureWidth } else { $null })
        PictureHeight = $(if ($plan.PSObject.Properties['PictureHeight']) { $plan.PictureHeight } else { $null })
        TargetConfirmation = 'NotConfirmed'
        Connected = $false
        NewPictureCreated = $false
        Saved = $false
        NeedsReview = $false
        OperationCount = $plan.Operations.Count
        Succeeded = 0
        Failed = 0
        NotRun = $plan.Operations.Count
        Results = @($plan.Operations | ForEach-Object {
            if ($_.Action -eq 'setEvent') {
                New-WinCCEventResult $_
            }
            elseif ($_.Action -in @('setDynamic', 'setDirectConnection')) {
                New-WinCCDynamicResult $_
            }
            else {
                [pscustomobject]@{
                    Action = $_.Action
                    Name = $_.Name
                    Kind = $(if ($_.ActiveXProgId) { $_.ActiveXProgId } else { $_.ObjectType })
                    Status = 'NotRun'
                    Created = $false
                    AppliedProperties = @()
                    Error = $null
                }
            }
        })
        Error = $null
    }
    if ($plan.SchemaVersion -in @(2, 3)) {
        $report | Add-Member NoteProperty ManifestHash (Get-WinCCJsonHash $plan)
        $report | Add-Member NoteProperty SnapshotHash $null
        if ($plan.SchemaVersion -eq 3) {
            $report | Add-Member NoteProperty ResolvedEnums $null
            $report | Add-Member NoteProperty UnverifiedAcknowledged $false
        }
        else {
            $report | Add-Member NoteProperty ResolvedCreationTypes $null
        }
        $report | Add-Member NoteProperty Preflight @()
        $report | Add-Member NoteProperty MutationAttempted $false
        $report | Add-Member NoteProperty RuntimeVerified $false
        $report | Add-Member NoteProperty TagDependenciesVerification 'NotChecked'
    }
    else {
        $report | Add-Member NoteProperty RetryCount 0
    }
    if ($ValidateOnly) {
        $report | ConvertTo-Json -Depth 10
        return
    }
    $NewPicture = $plan.PictureMode -eq 'new'
}
else {
    if ($NewPicture -and $PSCmdlet.ParameterSetName -in @('List', 'Existing')) {
        throw '-NewPicture cannot be combined with -ListProperties or -Existing.'
    }
    if ($ListProperties -and ($Properties.Count -gt 0 -or @($PSBoundParameters.Keys | Where-Object { $_ -in @('PropertiesJson', 'Text', 'BorderColorRgb', 'Left', 'Top', 'Width', 'Height') }).Count -gt 0)) {
        throw '-ListProperties is read-only; do not pass property values.'
    }

    $values = [ordered]@{}
    foreach ($propertyName in @('Left', 'Top', 'Width', 'Height')) {
        if ($PSBoundParameters.ContainsKey($propertyName)) {
            $values[$propertyName] = $PSBoundParameters[$propertyName]
        }
    }
    foreach ($propertyName in $Properties.Keys) {
        $values[$propertyName] = $Properties[$propertyName]
    }
    if ($PSBoundParameters.ContainsKey('PropertiesJson')) {
        try {
            $jsonValues = ConvertFrom-Json -InputObject $PropertiesJson -ErrorAction Stop
            if ($null -eq $jsonValues -or $jsonValues -isnot [pscustomobject]) {
                throw 'Expected a JSON object with property names as keys.'
            }
            foreach ($entry in $jsonValues.PSObject.Properties) {
                $values[$entry.Name] = $entry.Value
            }
        }
        catch {
            throw "Invalid -PropertiesJson: $($_.Exception.Message)"
        }
    }
    if ($Existing -and $values.Count -eq 0 -and -not $PSBoundParameters.ContainsKey('BorderColorRgb')) {
        throw '-Existing requires at least one property value.'
    }
    if ($PSBoundParameters.ContainsKey('BorderColorRgb') -and ($BorderColorRgb.Count -ne 3 -or @($BorderColorRgb | Where-Object { $_ -lt 0 -or $_ -gt 255 }).Count -ne 0)) {
        throw 'BorderColorRgb must contain three integers in the range 0..255.'
    }
    $plan = [pscustomobject]@{
        PictureMode = $(if ($NewPicture) { 'new' } else { 'active' })
        PictureName = 'the operator-confirmed active picture'
        Operations = @([pscustomobject]@{
            Action = $(if ($ListProperties) { 'list' } elseif ($Existing) { 'update' } else { 'create' })
            Name = $Name
            ObjectType = $ObjectType
            ActiveXProgId = $ActiveXProgId
            Properties = $values
            HasText = $PSBoundParameters.ContainsKey('Text')
            Text = $Text
            BorderColorRgb = $(if ($PSBoundParameters.ContainsKey('BorderColorRgb')) { $BorderColorRgb } else { $null })
        })
    }
}

if (-not $ListProperties -and (-not $PreflightOnly -or $WhatIfPreference)) {
    $target = if ($NewPicture) { 'a new unsaved picture' } else { $plan.PictureName }
    if (-not $PSCmdlet.ShouldProcess($target, "Apply $($plan.Operations.Count) WinCC object operation(s)")) {
        if ($isBatch) {
            $report.Status = 'NotExecuted'
            $report | ConvertTo-Json -Depth 10
        }
        return
    }
}
if ($isBatch -and -not $NewPicture) {
    if ([string]::IsNullOrWhiteSpace($ConfirmedPictureName) -or $ConfirmedPictureName -ne $plan.PictureName) {
        throw "Name the open picture with -ConfirmedPictureName '$($plan.PictureName)'; the manifest and the parameter must agree, and the picture is looked up among the open pictures by that name."
    }
    $report.TargetConfirmation = 'DocumentsListing'
}
elseif ($isBatch) {
    $report.TargetConfirmation = 'NewPicture'
}

if ($isBatch -and $plan.SchemaVersion -in @(2, 3)) {
    if ($PreflightOnly -and $WhatIfPreference) {
        $report.Status = 'NotExecuted'
        $report | ConvertTo-Json -Depth 20
        return
    }
    if ($plan.SchemaVersion -eq 3) {
        Invoke-WinCCDynamicBatch -Plan $plan -Report $report -ReadOnly:$PreflightOnly -ApprovedPath $ApprovedPreflightPath -TagsConfirmed:$ConfirmedTagDependencies -AllowUnresolvedTags:$AllowUnresolvedTagDependencies -Unverified:$AcceptUnverifiedDynamics
        return
    }
    Invoke-WinCCEventBatch -Plan $plan -Report $report -ReadOnly:$PreflightOnly -ApprovedPath $ApprovedPreflightPath -TagsConfirmed:$ConfirmedTagDependencies -AllowUnresolvedTags:$AllowUnresolvedTagDependencies
    return
}

$app = $null
$doc = $null
$documentCollection = $null
$objectCollection = $null
$singleResult = $null
try {
    # System.Drawing is not loaded in a fresh Windows PowerShell process; both color setters need it.
    if (@($plan.Operations | Where-Object { $null -ne $_.BorderColorRgb -or $_.Properties.Contains('BackColor') }).Count -gt 0) {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    }
    $app = Get-WinCCGrafexeApplication
    if ($null -eq $app) {
        throw 'Graphics Designer did not return an application object.'
    }
    if ($isBatch) {
        $report.Connected = $true
    }
    if ($NewPicture) {
        $documentCollection = $app.Documents
        $doc = $documentCollection.Add(1)
        if ($isBatch) {
            $report.NewPictureCreated = $null -ne $doc
            if ($null -ne $doc) {
                $createdName = [string]$doc.Name
                if (-not [string]::IsNullOrWhiteSpace($createdName)) {
                    $report.PictureName = $createdName
                }
            }
        }
    }
    else {
        # A manifest names its picture (verified through the Documents listing); the legacy single-object flags have no
        # name and keep using the active picture.
        $targetSession = [pscustomobject]@{ App = $app; Doc = $null; Objects = $null }
        Open-WinCCTargetDocument -Session $targetSession -PictureName $(if ($isBatch) { $plan.PictureName } else { $null }) -NoPictureMessage 'No target picture. Activate the intended picture or explicitly request a new picture.'
        $doc = $targetSession.Doc
    }
    if ($null -eq $doc) {
        throw 'No target picture. Activate the intended picture or explicitly request a new picture.'
    }
    if ($isBatch) {
        $docRetryLog = New-Object 'System.Collections.Generic.List[object]'
        foreach ($dim in @(@{ Prop = 'Width'; PlanProp = 'PictureWidth' }, @{ Prop = 'Height'; PlanProp = 'PictureHeight' })) {
            $requestedDim = if ($plan.PSObject.Properties[$dim.PlanProp]) { $plan.$($dim.PlanProp) } else { $null }
            if ($null -ne $requestedDim) {
                $report.NeedsReview = $true
                $dimName = $dim.Prop
                Invoke-WinCCComRetry -What "Document.$dimName" -RetryLog $docRetryLog -Action {
                    $doc.$dimName = [int]$requestedDim
                    $rawRead = $doc.$dimName
                    $actualDim = if ($null -ne $rawRead -and $rawRead.PSObject.Properties['Value']) { [int]$rawRead.Value } else { [int]$rawRead }
                    if ($actualDim -ne [int]$requestedDim) {
                        throw "Document.$dimName readback does not match requested value '$requestedDim' (read '$actualDim')."
                    }
                }
            }
        }
        $report.RetryCount += $docRetryLog.Count
    }
    $objectCollection = $doc.HMIObjects
    if ($null -eq $objectCollection) {
        throw 'The target picture did not return its HMIObjects collection.'
    }
    for ($index = 0; $index -lt $plan.Operations.Count; $index++) {
        if ($isBatch) {
            $report.NeedsReview = $true
        }
        $result = Invoke-WinCCGrafexeOperation -ObjectCollection $objectCollection -Operation $plan.Operations[$index]
        if ($isBatch) {
            $report.Results[$index] = $result | Select-Object Action, Name, Kind, Status, Created, AppliedProperties, Retries, ErrorType, ErrorHResult, Error
            $report.RetryCount += @($result.Retries).Count
            if ($result.Status -eq 'Failed') {
                $report.Status = 'Failed'
                $report.Error = "Object '$($result.Name)': $($result.Error)"
                break
            }
        }
        else {
            $singleResult = $result
        }
    }
}
catch {
    if ($isBatch) {
        $report.Status = 'Failed'
        $report.Error = $_.Exception.Message
        $report.NeedsReview = $report.Connected
    }
    else {
        throw "Could not create, inspect, or update '$Name': $($_.Exception.Message) Check the picture for partial changes before retrying."
    }
}
finally {
    Remove-WinCCComReference $objectCollection
    Remove-WinCCComReference $doc
    Remove-WinCCComReference $documentCollection
    Remove-WinCCComReference $app -Final

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
}

if ($isBatch) {
    if ($report.Status -ne 'Failed') {
        $report.Status = 'Succeeded'
    }
    $report.Succeeded = @($report.Results | Where-Object Status -eq 'Succeeded').Count
    $report.Failed = @($report.Results | Where-Object Status -eq 'Failed').Count
    $report.NotRun = @($report.Results | Where-Object Status -eq 'NotRun').Count
    $report | ConvertTo-Json -Depth 10
    if ($report.Status -eq 'Failed') {
        throw "WinCC batch failed: $($report.Error) Check the JSON report and picture for partial changes before retrying."
    }
    return
}
if ($singleResult.Status -eq 'Failed') {
    throw "Could not create, inspect, or update '$Name': $($singleResult.Error) Check the picture for partial changes before retrying."
}
if ($ListProperties) {
    $singleResult.ListedProperties
}
elseif ($Existing) {
    Write-Output "Updated '$Name'. Review and save the picture in Graphics Designer."
}
else {
    Write-Output "Created $($singleResult.Kind) '$Name'. Review and save the picture in Graphics Designer."
}
