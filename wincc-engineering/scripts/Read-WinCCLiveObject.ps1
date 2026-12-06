[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ConfirmedPictureName,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string[]]$ObjectNames
)

$ErrorActionPreference = 'Stop'
$executorPath = Join-Path $PSScriptRoot 'New-WinCCGrafexeObject.ps1'
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseFile($executorPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}
$backendNames = @('Get-WinCCGrafexeApplication', 'Remove-WinCCComReference', 'ConvertTo-WinCCPictureKey', 'Test-WinCCRootedName', 'Get-WinCCDocumentFilePath', 'Test-WinCCPictureNameMatch', 'Open-WinCCTargetDocument')
$backends = @($syntax.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $backendNames
}, $true))
if ($backends.Count -ne $backendNames.Count) {
    throw 'The read-only diagnostic requires the existing attach and release functions.'
}
foreach ($backend in $backends) {
    . ([scriptblock]::Create($backend.Extent.Text))
}

function Get-LiveValueDescription {
    param([object]$Value)

    $description = [ordered]@{
        IsNull = $null -eq $Value
        ClrType = $null
        IsComObject = $false
        ScalarValue = $null
    }
    if ($null -ne $Value) {
        $description.ClrType = $Value.GetType().FullName
        $description.IsComObject = [System.Runtime.InteropServices.Marshal]::IsComObject($Value)
        if ($Value -is [string] -or $Value -is [ValueType]) {
            $description.ScalarValue = $Value
        }
    }
    return [pscustomobject]$description
}

$report = [pscustomobject]@{
    Status = 'NotRun'
    PictureName = $ConfirmedPictureName
    PictureWidth = $null
    PictureHeight = $null
    TargetConfirmation = 'DocumentsListing'
    ReadOnly = $true
    Connected = $false
    ResolvedCreationTypes = $null
    EnumError = $null
    Objects = @()
    Error = $null
}
$application = $null
$document = $null
$objects = $null
try {
    $application = Get-WinCCGrafexeApplication
    $report.Connected = $true
    # The picture is looked up among the open pictures by name; the picture with the input focus can change.
    $targetSession = [pscustomobject]@{ App = $application; Doc = $null }
    Open-WinCCTargetDocument -Session $targetSession -PictureName $ConfirmedPictureName
    $document = $targetSession.Doc
    foreach ($dimPair in @(@{ DocProp = 'Width'; ReportProp = 'PictureWidth' }, @{ DocProp = 'Height'; ReportProp = 'PictureHeight' })) {
        $rawDim = $null
        try {
            $rawDim = $document.$($dimPair.DocProp)
            if ($null -ne $rawDim) {
                $report.$($dimPair.ReportProp) = if ($rawDim.PSObject.Properties['Value']) { [int]$rawDim.Value } else { [int]$rawDim }
            }
        }
        catch {}
        finally {
            Remove-WinCCComReference $rawDim
        }
    }
    $objects = $document.HMIObjects
    try {
        $typeLibraryPath = Join-Path (Split-Path $executorPath -Parent) 'GrafexeTypeLibrary.cs'
        Add-Type -Path $typeLibraryPath -ErrorAction Stop
        $constantNames = @('hmiActionCreationTypeVBScript', 'hmiActionCreationTypeCScript')
        $report.ResolvedCreationTypes = [WinCCGrafexe.TypeLibraryReader]::ReadConstants($application, $constantNames)
    }
    catch {
        $report.EnumError = $_.Exception.Message
    }
    $observations = New-Object 'System.Collections.Generic.List[object]'
    foreach ($objectName in $ObjectNames) {
        $hmiObject = $null
        $properties = $null
        $observation = [pscustomobject]@{
            RequestedName = $objectName
            DirectMembers = @()
            Properties = @()
            Error = $null
        }
        try {
            $hmiObject = $objects.Item($objectName)
            if ($null -eq $hmiObject) {
                throw "Object '$objectName' was not found."
            }
            $directMembers = New-Object 'System.Collections.Generic.List[object]'
            foreach ($memberName in @('ObjectName', 'Type', 'Text', 'BorderColor')) {
                $memberValue = $null
                try {
                    $memberValue = $hmiObject.$memberName
                    $directMembers.Add([pscustomobject]@{ Name = $memberName; Result = Get-LiveValueDescription $memberValue; Error = $null })
                }
                catch {
                    $directMembers.Add([pscustomobject]@{ Name = $memberName; Result = $null; Error = $_.Exception.Message })
                }
                finally {
                    Remove-WinCCComReference $memberValue
                }
            }
            $observation.DirectMembers = $directMembers.ToArray()
            $properties = $hmiObject.Properties
            $propertyValues = New-Object 'System.Collections.Generic.List[object]'
            foreach ($propertyName in @('ObjectName', 'Left', 'Top', 'Width', 'Height', 'GlobalColorScheme', 'BackColor', 'BorderColor', 'Text', 'PictureName', 'Caption', 'CaptionText', 'AdaptPicture', 'AdaptSize', 'ScrollBars', 'Visible')) {
                $property = $null
                $propertyValue = $null
                try {
                    $property = $properties.Item($propertyName)
                    $propertyValue = $property.Value
                    $propertyValues.Add([pscustomobject]@{ Name = $propertyName; Result = Get-LiveValueDescription $propertyValue; Error = $null })
                }
                catch {
                    $propertyValues.Add([pscustomobject]@{ Name = $propertyName; Result = $null; Error = $_.Exception.Message })
                }
                finally {
                    Remove-WinCCComReference $propertyValue
                    Remove-WinCCComReference $property
                }
            }
            $observation.Properties = $propertyValues.ToArray()
        }
        catch {
            $observation.Error = $_.Exception.Message
        }
        finally {
            Remove-WinCCComReference $properties
            Remove-WinCCComReference $hmiObject
        }
        $observations.Add($observation)
    }
    $report.Objects = $observations.ToArray()
    $report.Status = 'Read'
}
catch {
    $report.Status = 'Failed'
    $report.Error = $_.Exception.Message
}
finally {
    Remove-WinCCComReference $objects
    Remove-WinCCComReference $document
    Remove-WinCCComReference $application -Final

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
}
$report | ConvertTo-Json -Depth 10
if ($report.Status -eq 'Failed') {
    throw $report.Error
}