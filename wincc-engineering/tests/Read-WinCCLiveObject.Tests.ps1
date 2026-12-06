[CmdletBinding()]
param()

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$scriptPath = (Resolve-Path (Join-Path $PSScriptRoot '..\scripts\Read-WinCCLiveObject.ps1')).Path
$source = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8

# Parse syntax
$tokens = $null
$parseErrors = $null
$syntax = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw ($parseErrors.Message -join '; ')
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)
    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

# Build an offline harness by replacing the AST-loading block and type-library reader in Read-WinCCLiveObject.ps1
$offlineSource = $source
$offlineSource = $offlineSource -replace "(?s)\`$executorPath = Join-Path.*?foreach \(\`$backend in \`$backends\) \{\s*\.\s*\(\[scriptblock\]::Create\(\`$backend\.Extent\.Text\)\)\s*\}", ''
$offlineSource = $offlineSource -replace "(?s)try \{\s*\`$typeLibraryPath = Join-Path.*?catch \{\s*\`$report\.EnumError = \`$_\.Exception\.Message\s*\}", '$report.ResolvedCreationTypes = @{ hmiActionCreationTypeVBScript = 1; hmiActionCreationTypeCScript = 0 }'
$readerBlock = [scriptblock]::Create($offlineSource)

$script:ReleasedCount = 0
function Remove-WinCCComReference {
    param([object]$Value, [switch]$Final)
    if ($null -ne $Value) { $script:ReleasedCount++ }
}

function New-FakeProp {
    param([object]$Val)
    return [pscustomobject]@{ Value = $Val }
}

function New-FakeObject {
    param([string]$Name, [string]$Type, [hashtable]$Props)
    $propMap = @{}
    foreach ($k in $Props.Keys) { $propMap[$k] = New-FakeProp $Props[$k] }
    $propsCol = [pscustomobject]@{ Map = $propMap }
    $propsCol | Add-Member ScriptMethod Item {
        param($key)
        if (-not $this.Map.ContainsKey($key)) { throw "Property '$key' not supported." }
        return $this.Map[$key]
    }
    $obj = [pscustomobject]@{
        ObjectName = $Name
        Type       = $Type
        Text       = $(if ($Props.ContainsKey('Text')) { $Props['Text'] } else { '' })
        BorderColor = 0
        Properties = $propsCol
    }
    return $obj
}

$pwObj = New-FakeObject -Name 'left_win' -Type 'HMIPictureWindow' -Props @{
    ObjectName   = 'left_win'
    Left         = 0
    Top          = 80
    Width        = 240
    Height       = 940
    PictureName  = 'LayoutTest\NavBar.Pdl'
    Caption      = $false
    CaptionText  = ''
    AdaptPicture = $false
    AdaptSize    = $false
    ScrollBars   = $false
    Visible      = $true
}

$objCol = [pscustomobject]@{ Items = @{ 'left_win' = $pwObj } }
$objCol | Add-Member ScriptMethod Item {
    param($name)
    if ($this.Items.ContainsKey($name)) { return $this.Items[$name] }
    return $null
}

$script:FakeDoc = [pscustomobject]@{
    Name       = 'LayoutTest\Main.Pdl'
    Width      = (New-FakeProp 1920)
    Height     = (New-FakeProp 1080)
    HMIObjects = $objCol
}
$script:FakeApp = [pscustomobject]@{ Name = 'FakeGrafexe' }

function Get-WinCCGrafexeApplication { return $script:FakeApp }
function Open-WinCCTargetDocument {
    param($Session, [string]$PictureName)
    $Session.Doc = $script:FakeDoc
}

# Execute offline reader on existing PictureWindow + missing object
$jsonOut = (& $readerBlock -ConfirmedPictureName 'LayoutTest\Main.Pdl' -ObjectNames @('left_win', 'missing_obj')) -join "`n"
$report = $jsonOut | ConvertFrom-Json

Assert-Equal $report.Status 'Read' 'Read-WinCCLiveObject must succeed offline'
Assert-Equal $report.PictureWidth 1920 'Must read PictureWidth from Document.Width'
Assert-Equal $report.PictureHeight 1080 'Must read PictureHeight from Document.Height'
Assert-Equal @($report.Objects).Count 2 'Must return 2 object observations'

$pwObs = $report.Objects[0]
Assert-Equal $pwObs.RequestedName 'left_win' 'First object must be left_win'
Assert-Equal $pwObs.Error $null 'left_win must have no top-level error'
$propByName = @{}
foreach ($p in $pwObs.Properties) { $propByName[$p.Name] = $p }
Assert-Equal $propByName['PictureName'].Result.ScalarValue 'LayoutTest\NavBar.Pdl' 'Must read HMIPictureWindow.PictureName'
Assert-Equal $propByName['Caption'].Result.ScalarValue $false 'Must read HMIPictureWindow.Caption'
Assert-Equal $propByName['ScrollBars'].Result.ScalarValue $false 'Must read HMIPictureWindow.ScrollBars'
Assert-Equal $propByName['Visible'].Result.ScalarValue $true 'Must read HMIPictureWindow.Visible'
Assert-Equal $propByName['Width'].Result.ScalarValue 240 'Must read Width'

$missingObs = $report.Objects[1]
Assert-Equal $missingObs.RequestedName 'missing_obj' 'Second object must be missing_obj'
if ($missingObs.Error -notmatch 'was not found') {
    throw "Missing object must record explicit error (got '$($missingObs.Error)')."
}
if ($script:ReleasedCount -lt 5) {
    throw "COM references must be released (released count was $script:ReleasedCount)."
}

Write-Host 'PASS: Read-WinCCLiveObject offline tests passed (PictureWidth/PictureHeight, HMIPictureWindow properties, missing-object error, and COM cleanup).'
