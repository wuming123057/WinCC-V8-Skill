[CmdletBinding()]
param()

# Offline tests for the picture-switch modes of New-WinCCGrafexeObject.ps1: -ListPictures, -ActivatePicture, -OpenPicture.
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

function Get-ExecutorFunctions {
    param([string[]]$Names)

    $found = @($syntax.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $Names
    }, $true))
    if ($found.Count -ne $Names.Count) {
        throw "Expected executor functions were not found: $($Names -join ', ')."
    }
    return $found
}

function Assert-Equal {
    param([object]$Actual, [object]$Expected, [string]$Message)

    if ($Actual -ne $Expected) {
        throw "$Message (expected '$Expected', got '$Actual')."
    }
}

function Assert-Throws {
    param([scriptblock]$Action, [string]$Pattern, [string]$Message)

    $threw = $false
    try {
        & $Action
    }
    catch {
        $threw = $true
        if ($_.Exception.Message -notlike $Pattern) {
            throw "$Message (message was '$($_.Exception.Message)')."
        }
    }
    if (-not $threw) {
        throw "$Message (no error)."
    }
}

# ---- Part A: the pure and COM-reading helpers, loaded from the executor ----
$helperNames = @('ConvertTo-WinCCPictureKey', 'Get-WinCCPictureLeafKey', 'Test-WinCCRootedName', 'Get-WinCCDocumentFilePath', 'Test-WinCCPictureNameMatch', 'Test-WinCCSameDocument', 'Resolve-WinCCPictureWindow', 'Get-WinCCActivePictureName', 'Wait-WinCCActivePicture', 'Resolve-WinCCOpenPath', 'Test-WinCCSamePath', 'Get-WinCCOpenDocumentPaths', 'Wait-WinCCOpenedPicture')
foreach ($function in (Get-ExecutorFunctions $helperNames)) {
    . ([scriptblock]::Create($function.Extent.Text))
}
$script:Released = 0
function Remove-WinCCComReference { param([object]$Value) $script:Released++ }

# Names are compared without folder, extension and case: titles are "NewPdl37.pdl" after saving and "NewPdl36" before.
Assert-Equal (ConvertTo-WinCCPictureKey 'NewPdl37.pdl') 'newpdl37' 'The extension is ignored'
Assert-Equal (ConvertTo-WinCCPictureKey 'NewPdl37.PDL') 'newpdl37' 'The extension case is ignored'
Assert-Equal (ConvertTo-WinCCPictureKey 'NewPdl36') 'newpdl36' 'An unsaved title has no extension'
Assert-Equal (ConvertTo-WinCCPictureKey 'C:\Project\Test001\GraCS\NewPdl40.pdl') 'c:\project\test001\gracs\newpdl40' 'A rooted path keeps its full form'
Assert-Equal (ConvertTo-WinCCPictureKey '\\SERVER2023\Share\GraCS\A.pdl') '\\server2023\share\gracs\a' 'A UNC path keeps its full form'
Assert-Equal (ConvertTo-WinCCPictureKey 'Electronics\Framework\Navigation.Pdl') 'electronics\framework\navigation' 'The folder is part of the name (V8: the same name can exist in several folders)'
Assert-Equal (ConvertTo-WinCCPictureKey 'Electronics/Framework/Navigation.PDL') 'electronics\framework\navigation' 'Slashes and case are normalized'
Assert-Equal (ConvertTo-WinCCPictureKey '\Electronics\Start.Pdl') 'electronics\start' 'A leading backslash is not part of the name'
Assert-Equal (ConvertTo-WinCCPictureKey 'A\B\C\D\Deep.Pdl') 'a\b\c\d\deep' 'Any number of folder levels is kept'
Assert-Equal (Get-WinCCPictureLeafKey 'Electronics\Framework\Navigation.Pdl') 'navigation' 'The leaf is the picture name without its folder'
Assert-Equal (Get-WinCCPictureLeafKey 'Process.pdl') 'process' 'A bare name is its own leaf'
Assert-Equal (ConvertTo-WinCCPictureKey '@GLOBAL.PDT') '@global.pdt' 'Only .pdl is stripped, templates keep their extension'
Assert-Equal (ConvertTo-WinCCPictureKey '  ') '' 'Blank names give an empty key'
Assert-Equal (ConvertTo-WinCCPictureKey $null) '' 'A null name gives an empty key'

$windows = @(
    [pscustomobject]@{ Handle = 1; Title = 'NewPdl36' },
    [pscustomobject]@{ Handle = 2; Title = 'NewPdl37.pdl' },
    [pscustomobject]@{ Handle = 3; Title = 'NewPdl3' },
    [pscustomobject]@{ Handle = 4; Title = '@GLOBAL.PDT' }
)
Assert-Equal (Resolve-WinCCPictureWindow -Windows $windows -Name 'newpdl37').Handle 2 'A saved picture is found without its extension'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $windows -Name 'NewPdl37.pdl').Handle 2 'A saved picture is found with its extension'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $windows -Name 'NewPdl36.pdl').Handle 1 'An unsaved picture is found with an extension'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $windows -Name 'NewPdl3').Handle 3 'A name is matched whole, not as a prefix'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $windows -Name '@global.pdt').Handle 4 'A template is found by its full name'
Assert-Throws { Resolve-WinCCPictureWindow -Windows $windows -Name 'NewPdl38' } "*No open picture window is named 'NewPdl38'*NewPdl36, NewPdl37.pdl*" 'A missing picture names the open pictures'
Assert-Throws { Resolve-WinCCPictureWindow -Windows $windows -Name 'NewPdl' } '*No open picture window*' 'A prefix does not match'
Assert-Throws { Resolve-WinCCPictureWindow -Windows $windows -Name ' ' } '*empty*' 'A blank name is refused'
$twins = $windows + [pscustomobject]@{ Handle = 5; Title = 'NewPdl37' }
Assert-Throws { Resolve-WinCCPictureWindow -Windows $twins -Name 'NewPdl37' } '*More than one*nothing was switched*' 'An ambiguous name is refused instead of guessed'
Assert-Throws { Resolve-WinCCPictureWindow -Windows $windows -Name 'C:\Project\GraCS\NewPdl37.pdl' } '*not a full path*-OpenPicture*' 'A full path is not a picture name; -OpenPicture takes paths'

# V8: the same picture name can exist in several folders under GraCS, and the editor and all references name a picture
# "folder\Name.Pdl" relative to GraCS. This is the real case of ElectronicsDemoHDNew (Electronics\Start.Pdl next to
# Electronics\Framework\Start.Pdl).
$folderWindows = @(
    [pscustomobject]@{ Handle = 11; Title = 'Electronics\Start.Pdl' },
    [pscustomobject]@{ Handle = 12; Title = 'Electronics\Framework\Start.Pdl' },
    [pscustomobject]@{ Handle = 13; Title = 'Start.Pdl' },
    [pscustomobject]@{ Handle = 14; Title = 'Electronics\Framework\Navigation.Pdl' }
)
Assert-Equal (Resolve-WinCCPictureWindow -Windows $folderWindows -Name 'Electronics\Framework\Start.Pdl').Handle 12 'A folder-qualified name selects that folder'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $folderWindows -Name 'electronics/start').Handle 11 'Case, slashes and extension are normalized'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $folderWindows -Name 'Start.Pdl').Handle 13 'A bare name means the picture directly in GraCS, not one in a subfolder'
Assert-Equal (Resolve-WinCCPictureWindow -Windows $folderWindows -Name 'Electronics\Framework\Navigation').Handle 14 'Several levels of folders'
$onlySubfolder = @([pscustomobject]@{ Handle = 21; Title = 'Electronics\Start.Pdl' })
Assert-Throws { Resolve-WinCCPictureWindow -Windows $onlySubfolder -Name 'Start.Pdl' } "*No open picture window is named 'Start.Pdl'*directly in GraCS*" 'A bare name must not fall back to a picture in a subfolder'
Assert-Throws { Resolve-WinCCPictureWindow -Windows $onlySubfolder -Name 'Electronics\Framework\Start.Pdl' } '*No open picture window is named*' 'The other folder is not the same picture'
Assert-Throws { Resolve-WinCCPictureWindow -Windows $onlySubfolder -Name 'Framework\Start.Pdl' } '*No open picture window is named*' 'A partial folder path is not the name'

# The matching rule, for both forms of Document.Name that are possible (the folder in Name, or only in Path).
$matchCases = @(
    # requested, Name, Path, expected, label
    @('Electronics\Framework\Start.Pdl', 'Electronics\Framework\Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $true, 'Name carries the folder: equal'),
    @('Electronics\Start.Pdl', 'Electronics\Framework\Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $false, 'Name carries the folder: another folder'),
    @('Start.Pdl', 'Electronics\Framework\Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $false, 'Name carries the folder: a bare request is not a subfolder picture'),
    @('Electronics\Framework\Start.Pdl', 'Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $true, 'Bare Name, folder from the file path: equal'),
    @('Electronics\Start.Pdl', 'Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $false, 'Bare Name, folder from the file path: another folder'),
    @('Framework\Start.Pdl', 'Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $false, 'Bare Name: a tail of the folder path is not the name'),
    @('Start.Pdl', 'Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $false, 'Bare Name in a subfolder: a bare request does not match'),
    @('Start.Pdl', 'Start.Pdl', 'C:\P\GraCS\Start.Pdl', $true, 'Bare Name directly in GraCS: a bare request matches'),
    @('@GLOBAL.PDT', '@GLOBAL.PDT', 'C:\Program Files\Siemens\Templates\@GLOBAL.PDT', $true, 'A template outside GraCS is found by its name'),
    @('Electronics\Start.Pdl', 'Start.Pdl', 'C:\Program Files\Siemens\Templates\Start.Pdl', $false, 'Outside GraCS there is no folder: a folder-qualified request fails closed'),
    @('start', 'Start.PDL', 'c:\p\gracs\start.pdl', $true, 'Case and extension are ignored'),
    @('Start.Pdl', 'Start.Pdl', 'C:\P\GraCS', $true, 'A folder in Path (the manual''s documented form): directly in GraCS'),
    @('Electronics\Start.Pdl', 'Start.Pdl', 'C:\P\GraCS\Other\Electronics\Start.Pdl', $false, 'The name must start at the GraCS folder'),
    @('Electronics\Start.Pdl', 'Start.Pdl', 'C:\P\NotGraCS\Electronics\Start.Pdl', $false, 'No GraCS folder in the path: a folder-qualified request fails closed'),
    @('NewPdl41', 'NewPdl41', 'NewPdl41', $true, 'An unsaved picture has no folder'),
    @('Sub\NewPdl41', 'NewPdl41', 'NewPdl41', $false, 'An unsaved picture is not in a folder'),
    @('C:\P\GraCS\Electronics\Framework\Start.Pdl', 'Electronics\Framework\Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $true, 'A rooted request is compared with the file path'),
    @('C:\P\GraCS\Electronics\Start.Pdl', 'Electronics\Framework\Start.Pdl', 'C:\P\GraCS\Electronics\Framework\Start.Pdl', $false, 'A rooted request for another file'),
    @('C:\P\GraCS\NewPdl41.pdl', 'NewPdl41', 'NewPdl41', $false, 'A rooted request never matches an unsaved picture'),
    @('', 'Start.Pdl', 'C:\P\GraCS\Start.Pdl', $false, 'An empty request matches nothing')
)
foreach ($case in $matchCases) {
    Assert-Equal (Test-WinCCPictureNameMatch -Requested $case[0] -DocumentName $case[1] -DocumentPath $case[2]) $case[3] "Name match: $($case[4])"
}

# The same open document is Name and Path together.
$docA = [pscustomobject]@{ Name = 'Start.Pdl'; Path = 'C:\P1\GraCS\Start.Pdl' }
Assert-Equal (Test-WinCCSameDocument $docA ([pscustomobject]@{ Name = 'START.PDL'; Path = 'c:\p1\gracs\start.pdl' })) $true 'The same document compares without case'
Assert-Equal (Test-WinCCSameDocument $docA ([pscustomobject]@{ Name = 'Start.Pdl'; Path = 'C:\P2\GraCS\Start.Pdl' })) $false 'The same name with another path is another document'
Assert-Equal (Test-WinCCSameDocument $docA $null) $false 'No document is never the same'
Assert-Equal (Test-WinCCSameDocument $null $null) $false 'Two missing documents are not "the same"'

# Fake application whose ActiveDocument entries follow a script, as the editor reports after the switch.
function New-FakeActive {
    param([object[]]$Sequence)

    $application = New-Object psobject
    $application | Add-Member NoteProperty Sequence $Sequence
    $application | Add-Member NoteProperty Reads 0
    $application | Add-Member ScriptProperty ActiveDocument {
        $index = [Math]::Min($this.Reads, $this.Sequence.Count - 1)
        $this.Reads++
        $entry = $this.Sequence[$index]
        if ($null -eq $entry) { return $null }
        $document = New-Object psobject
        $document | Add-Member NoteProperty Name $entry.Name
        $document | Add-Member NoteProperty Path $entry.Path
        return $document
    }
    return $application
}

$script:Released = 0
Assert-Equal (Get-WinCCActivePictureName (New-FakeActive @([pscustomobject]@{ Name = 'NewPdl36'; Path = 'NewPdl36' }))) 'NewPdl36' 'The active picture name is read'
Assert-Equal $script:Released 1 'The document reference is released'
Assert-Equal (Get-WinCCActivePictureName (New-FakeActive @($null))) $null 'No active picture gives null'

# The switch is only confirmed when the editor reports the requested picture; a late update is awaited.
$entry36 = [pscustomobject]@{ Name = 'NewPdl36'; Path = 'NewPdl36' }
$entry37 = [pscustomobject]@{ Name = 'NewPdl37.pdl'; Path = 'C:\P\GraCS\NewPdl37.pdl' }
$application = New-FakeActive @($entry36, $entry36, $entry37)
Assert-Equal (Wait-WinCCActivePicture -Application $application -Name 'NewPdl37.pdl' -TimeoutMs 2000) 'NewPdl37.pdl' 'A delayed update is awaited'
Assert-Equal $application.Reads 3 'The active picture is polled until it matches'
$started = [DateTime]::UtcNow
Assert-Equal (Wait-WinCCActivePicture -Application (New-FakeActive @($entry36)) -Name 'NewPdl37.pdl' -TimeoutMs 400) 'NewPdl36' 'A switch that never lands returns the actual active picture'
if (([DateTime]::UtcNow - $started).TotalMilliseconds -lt 300) { throw 'The wait must last until the timeout.' }

# Opening a saved file (Documents.Open): the path is validated before COM is touched.
$temp = Join-Path ([IO.Path]::GetTempPath()) ('switch-open-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $file = Join-Path $temp 'Demo.PDL'
    Set-Content -LiteralPath $file -Value 'x'
    Set-Content -LiteralPath (Join-Path $temp 'Demo.txt') -Value 'x'
    Assert-Equal (Resolve-WinCCOpenPath $file) $file 'An existing absolute .pdl file is accepted unchanged'
    Assert-Equal (Resolve-WinCCOpenPath ($temp + '\sub\..\Demo.PDL')) $file 'The path is normalized'
    Assert-Throws { Resolve-WinCCOpenPath 'Demo.pdl' } '*absolute file path*' 'A bare name is refused (it would depend on the working folder)'
    Assert-Throws { Resolve-WinCCOpenPath '.\Demo.pdl' } '*absolute file path*' 'A relative path is refused'
    Assert-Throws { Resolve-WinCCOpenPath ($temp + '\*.pdl') } '*absolute file path*' 'Wildcards are refused'
    Assert-Throws { Resolve-WinCCOpenPath '' } '*absolute file path*' 'An empty path is refused'
    Assert-Throws { Resolve-WinCCOpenPath (Join-Path $temp 'Demo.txt') } '*must name a .pdl file*' 'Other extensions are refused'
    Assert-Throws { Resolve-WinCCOpenPath (Join-Path $temp 'Missing.pdl') } '*does not exist; nothing was opened*' 'A missing file is refused'
    Assert-Throws { Resolve-WinCCOpenPath $temp } '*must name a .pdl file*' 'A folder is refused'
}
finally {
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}
Assert-Equal (Test-WinCCSamePath 'C:\Project\Test001\GraCS\NewPdl38.pdl' 'c:\project\test001\gracs\NEWPDL38.PDL') $true 'Paths compare without case'
Assert-Equal (Test-WinCCSamePath 'C:\A\B\..\C.pdl' 'C:\A\C.pdl') $true 'Paths compare normalized'
Assert-Equal (Test-WinCCSamePath 'NewPdl36' 'C:\A\NewPdl36.pdl') $false 'An unsaved picture (name only) is never the file'
Assert-Equal (Test-WinCCSamePath $null 'C:\A\C.pdl') $false 'A missing path is never the file'
Assert-Equal (Test-WinCCSamePath 'C:\A\C.pdl' 'C:\A\D.pdl') $false 'Different files differ'

function New-FakeDocuments {
    param([object[]]$Items)

    $collection = New-Object psobject
    $collection | Add-Member NoteProperty Count $Items.Count
    $collection | Add-Member NoteProperty Items $Items
    $collection | Add-Member ScriptMethod Item { param($index) $document = New-Object psobject; $document | Add-Member NoteProperty Name $this.Items[$index - 1].Name; $document | Add-Member NoteProperty Path $this.Items[$index - 1].Path; return $document }
    return $collection
}
$script:Released = 0
$listing = Get-WinCCOpenDocumentPaths ([pscustomobject]@{ Documents = (New-FakeDocuments @($entry36, $entry37)) })
Assert-Equal @($listing).Count 2 'Every open document is listed (1-based collection)'
Assert-Equal $listing[1].Path 'C:\P\GraCS\NewPdl37.pdl' 'The stored path is read'
Assert-Equal $script:Released 3 'Every document and the collection are released'
Assert-Equal @($listing | Where-Object { Test-WinCCSamePath $_.Path 'C:\P\GraCS\NewPdl36.pdl' }).Count 0 'An unsaved picture of the same name is not the file'

# The open is only confirmed when the active picture has the requested name and stored path.
$wanted = 'C:\P\GraCS\NewPdl38.pdl'
$landed = [pscustomobject]@{ Name = 'NewPdl38.pdl'; Path = 'C:\p\gracs\newpdl38.pdl' }
Assert-Equal (Wait-WinCCOpenedPicture -Application (New-FakeActive @($entry36, $entry36, $landed)) -FullPath $wanted -TimeoutMs 2000).Name 'NewPdl38.pdl' 'A delayed open is awaited'
$sameNameElsewhere = [pscustomobject]@{ Name = 'NewPdl38.pdl'; Path = 'D:\Other\NewPdl38.pdl' }
Assert-Equal (Wait-WinCCOpenedPicture -Application (New-FakeActive @($sameNameElsewhere, $landed)) -FullPath $wanted -TimeoutMs 2000).Path 'C:\p\gracs\newpdl38.pdl' 'A picture with the same name from another folder is not accepted; the wait continues until the requested file is active'
Assert-Equal (Wait-WinCCOpenedPicture -Application (New-FakeActive @($null)) -FullPath $wanted -TimeoutMs 300) $null 'No active picture returns null'

# ---- Part B: the whole executor with the COM and Win32 backends replaced ----
$backendNames = @('Get-WinCCGrafexeApplication', 'Remove-WinCCComReference', 'Get-WinCCGrafexeConstants', 'Get-WinCCPictureWindows', 'Set-WinCCActivePictureWindow')
$backends = Get-ExecutorFunctions $backendNames
$executorSource = $source
foreach ($backend in ($backends | Sort-Object { $_.Extent.StartOffset } -Descending)) {
    $executorSource = $executorSource.Remove($backend.Extent.StartOffset, $backend.Extent.EndOffset - $backend.Extent.StartOffset)
}
$executor = [scriptblock]::Create($executorSource)

function Reset-FakeEditor {
    param([object[]]$Pictures)

    $script:Connections = 0
    $script:Released = New-Object 'System.Collections.Generic.List[object]'
    $script:OpenCalls = New-Object 'System.Collections.Generic.List[object]'
    $script:ActivateCalls = 0
    $script:Faults = @{}
    $script:StaleTitles = @{}
    $script:EditorDocs = New-Object 'System.Collections.Generic.List[object]'
    foreach ($picture in $Pictures) { $script:EditorDocs.Add([pscustomobject]@{ Name = $picture.Name; Path = $picture.Path }) }
    $script:ActiveIndex = $script:EditorDocs.Count - 1

    $documents = New-Object psobject
    $documents | Add-Member ScriptProperty Count { $script:EditorDocs.Count }
    $documents | Add-Member ScriptMethod Item { param($index) return $script:EditorDocs[$index - 1] }
    $documents | Add-Member ScriptMethod Open {
        param($FileName, $Mode)
        $script:OpenCalls.Add(@($FileName, $Mode))
        if ($script:Faults.OpenThrows) { throw 'Simulated Documents.Open failure.' }
        $existing = -1
        for ($i = 0; $i -lt $script:EditorDocs.Count; $i++) {
            if ([string]::Equals($script:EditorDocs[$i].Path, $FileName, [StringComparison]::OrdinalIgnoreCase)) { $existing = $i }
        }
        if ($existing -lt 0) {
            # As the editor does: Document.Name is the name relative to GraCS.
            $marker = '\GraCS\'
            $at = $FileName.LastIndexOf($marker, [StringComparison]::OrdinalIgnoreCase)
            $script:EditorDocs.Add([pscustomobject]@{ Name = $(if ($at -ge 0) { $FileName.Substring($at + $marker.Length) } else { Split-Path -Path $FileName -Leaf }); Path = $FileName })
            $existing = $script:EditorDocs.Count - 1
        }
        if (-not $script:Faults.OpenNoActivate) { $script:ActiveIndex = $existing }
        return $script:EditorDocs[$existing]
    }
    $app = New-Object psobject
    $app | Add-Member NoteProperty Documents $documents
    $app | Add-Member ScriptProperty ActiveDocument { if ($script:ActiveIndex -lt 0) { return $null } return $script:EditorDocs[$script:ActiveIndex] }
    $script:FakeApp = $app
}

function Get-WinCCGrafexeApplication {
    $script:Connections++
    if ($script:Faults.ConnectionError) { throw 'Simulated connection failure.' }
    return $script:FakeApp
}

function Get-WinCCGrafexeConstants {
    param([object]$Application, [string[]]$Names)

    $script:RequestedConstants = $Names
    if ($script:Faults.ConstantsError) { throw 'Simulated type-library lookup failure.' }
    $values = @{ hmiOpenDocumentTypeVisible = 1; hmiOpenDocumentTypeInvisible = 2 }
    $subset = @{}
    foreach ($name in $Names) { if ($values.ContainsKey($name)) { $subset[$name] = $values[$name] } }
    return $subset
}

function Remove-WinCCComReference {
    param([object]$Value)

    if ($null -ne $Value) { $script:Released.Add($Value) }
}

function Get-WinCCPictureWindows {
    if ($script:Faults.NoWindows) { throw 'Expected exactly one Grafexe process, found 0.' }
    $windows = for ($i = 0; $i -lt $script:EditorDocs.Count; $i++) {
        $name = $script:EditorDocs[$i].Name
        [pscustomobject]@{ Handle = [long](100 + $i); Title = $(if ($script:StaleTitles.ContainsKey($name)) { $script:StaleTitles[$name] } else { $name }); Minimized = $false; Visible = $true }
    }
    return [pscustomobject]@{ Client = [long]7; Windows = @($windows) }
}

function Set-WinCCActivePictureWindow {
    param([long]$Client, [long]$Handle)

    $script:ActivateCalls++
    if ($Client -ne 7) { throw 'Unexpected MDI client.' }
    if (-not $script:Faults.ActivateNoEffect) { $script:ActiveIndex = [int]($Handle - 100) }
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

function Assert-SessionReleased {
    foreach ($reference in @($script:FakeApp)) {
        $count = @($script:Released | Where-Object { [object]::ReferenceEquals($_, $reference) }).Count
        Assert-Equal $count 1 'The session must release the application exactly once'
    }
}

$pictures = @(
    [pscustomobject]@{ Name = '@GLOBAL.PDT'; Path = 'C:\Program Files\Siemens\Templates\@GLOBAL.PDT' },
    [pscustomobject]@{ Name = 'NewPdl36'; Path = 'NewPdl36' },
    [pscustomobject]@{ Name = 'NewPdl37.pdl'; Path = 'C:\Project\Test001\GraCS\NewPdl37.pdl' },
    [pscustomobject]@{ Name = 'NewPdl40.pdl'; Path = 'C:\Project\Test001\GraCS\NewPdl40.pdl' }
)

# -ListPictures
Reset-FakeEditor $pictures
$outcome = Invoke-OfflineExecutor @{ ListPictures = $true }
Assert-Equal $outcome.Error $null 'Listing must succeed'
Assert-Equal $outcome.Report.Status 'Listed' 'Listing reports Listed'
Assert-Equal @($outcome.Report.Pictures).Count 4 'Every open picture is listed from the Documents listing'
Assert-Equal @($outcome.Report.Pictures | Where-Object Active).Name 'NewPdl40.pdl' 'The active picture is flagged'
Assert-Equal @($outcome.Report.Pictures | Where-Object Name -eq 'NewPdl37.pdl').Path 'C:\Project\Test001\GraCS\NewPdl37.pdl' 'The stored path is listed'
Assert-Equal $script:ActivateCalls 0 'Listing must not switch'
Assert-Equal $script:Connections 1 'Listing connects once'
Assert-SessionReleased

# -ActivatePicture
Reset-FakeEditor $pictures
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'newpdl36' }
Assert-Equal $outcome.Error $null 'Activating an unsaved picture must succeed'
Assert-Equal $outcome.Report.Status 'Activated' 'The switch is reported'
Assert-Equal $outcome.Report.ActiveBefore 'NewPdl40.pdl' 'The previous picture is reported'
Assert-Equal $outcome.Report.ActiveAfter 'NewPdl36' 'The new picture is read back'
Assert-Equal $script:FakeApp.ActiveDocument.Name 'NewPdl36' 'The editor now shows the picture'
Assert-Equal $script:ActivateCalls 1 'An unsaved picture has no file: one window message is sent'
Assert-Equal $script:OpenCalls.Count 0 'An unsaved picture is not opened'
Assert-SessionReleased

# A saved picture is brought forward by its file, not by a window.
Reset-FakeEditor $pictures
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'NewPdl37' }
Assert-Equal $outcome.Report.Status 'Activated' 'A saved picture is activated'
Assert-Equal $outcome.Report.ActiveAfter 'NewPdl37.pdl' 'The saved picture is read back'
Assert-Equal $outcome.Report.ActivePathAfter 'C:\Project\Test001\GraCS\NewPdl37.pdl' 'Its stored path is read back'
Assert-Equal $script:OpenCalls.Count 1 'The file is opened (which only activates an open picture)'
Assert-Equal $script:OpenCalls[0][0] 'C:\Project\Test001\GraCS\NewPdl37.pdl' 'By its file path'
Assert-Equal $script:ActivateCalls 0 'No window message for a saved picture'
Assert-Equal $script:EditorDocs.Count $pictures.Count 'No second copy is made'
Assert-SessionReleased

Reset-FakeEditor $pictures
$script:Faults.OpenNoActivate = $true
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'NewPdl37' }
Assert-Equal $outcome.Report.Status 'Failed' 'A saved picture that does not become active is a failure'
if ($outcome.Error -notlike '*Documents.Open returned, but the active picture is*') { throw "The failure must be named (error was '$($outcome.Error)')." }

Reset-FakeEditor $pictures
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'NewPdl40' }
Assert-Equal $outcome.Report.Status 'AlreadyActive' 'An active picture is not switched again'
Assert-Equal $script:ActivateCalls 0 'No message is sent for an active picture'
Assert-Equal $script:OpenCalls.Count 0 'An active picture is not opened again'

Reset-FakeEditor $pictures
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'NewPdl99' }
Assert-Equal $outcome.Report.Status 'Failed' 'An unknown picture fails'
if ($outcome.Error -notlike '*No open picture is named*') { throw "An unknown picture must name the open ones (error was '$($outcome.Error)')." }
Assert-Equal $script:ActivateCalls 0 'Nothing is switched for an unknown picture'
Assert-SessionReleased

Reset-FakeEditor $pictures
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'C:\Project\Test001\GraCS\NewPdl37.pdl' }
Assert-Equal $outcome.Report.Status 'Failed' 'A full path is not a picture name'
if ($outcome.Error -notlike '*not a full path*-OpenPicture*') { throw "A full path must point to -OpenPicture (error was '$($outcome.Error)')." }
Assert-Equal $script:Connections 0 'A full path is refused before connecting'

# V8: the same name in several folders, and window titles that are not reliable (after a SaveAs into a subfolder the title
# kept the bare file name while Document.Name became NewGR\NewPdl2.Pdl; observed 2026-10-15).
$folderPictures = @(
    [pscustomobject]@{ Name = '@GLOBAL.PDT'; Path = 'C:\Program Files\Siemens\Templates\@GLOBAL.PDT' },
    [pscustomobject]@{ Name = 'Electronics\Start.Pdl'; Path = 'C:\Project\Demo\GraCS\Electronics\Start.Pdl' },
    [pscustomobject]@{ Name = 'Electronics\Framework\Start.Pdl'; Path = 'C:\Project\Demo\GraCS\Electronics\Framework\Start.Pdl' },
    [pscustomobject]@{ Name = 'NewGR\NewPdl2.Pdl'; Path = 'C:\Project\Demo\GraCS\NewGR\NewPdl2.Pdl' }
)
Reset-FakeEditor $folderPictures
$script:StaleTitles['NewGR\NewPdl2.Pdl'] = 'NewPdl2.Pdl'
$script:ActiveIndex = 3
$outcome = Invoke-OfflineExecutor @{ ListPictures = $true }
Assert-Equal @($outcome.Report.Pictures | Where-Object Active).Name 'NewGR\NewPdl2.Pdl' 'The active picture is found by Name and Path, not by a (stale) window title'
Assert-Equal @($outcome.Report.Pictures).Count 4 'All pictures are listed'

foreach ($case in @(
    @('Electronics\Framework\Start.Pdl', 'Electronics\Framework\Start.Pdl'),
    @('Electronics\Start.Pdl', 'Electronics\Start.Pdl'),
    @('NewGR\NewPdl2.Pdl', 'NewGR\NewPdl2.Pdl'),
    @('electronics/framework/start', 'Electronics\Framework\Start.Pdl')
)) {
    Reset-FakeEditor $folderPictures
    $script:StaleTitles['NewGR\NewPdl2.Pdl'] = 'NewPdl2.Pdl'
    $script:ActiveIndex = 0
    $script:Faults.NoWindows = $true
    $outcome = Invoke-OfflineExecutor @{ ActivatePicture = $case[0] }
    Assert-Equal $outcome.Report.Status 'Activated' "A saved subfolder picture is activated by its folder-qualified name without any window: $($case[0])"
    Assert-Equal $outcome.Report.ActiveAfter $case[1] "The right picture is active: $($case[0])"
    Assert-Equal $script:ActivateCalls 0 "No window message: $($case[0])"
}
foreach ($bare in @('Start.Pdl', 'NewPdl2.Pdl', 'Framework\Start.Pdl')) {
    Reset-FakeEditor $folderPictures
    $script:StaleTitles['NewGR\NewPdl2.Pdl'] = 'NewPdl2.Pdl'
    $outcome = Invoke-OfflineExecutor @{ ActivatePicture = $bare }
    Assert-Equal $outcome.Report.Status 'Failed' "A bare or partial name never reaches a subfolder picture, even when a stale title looks like it: $bare"
    if ($outcome.Error -notlike '*No open picture is named*') { throw "The failure must name the open pictures: $bare (error was '$($outcome.Error)')." }
    Assert-Equal $script:ActivateCalls 0 "No window message: $bare"
    Assert-Equal $script:OpenCalls.Count 0 "Nothing opened: $bare"
}

Reset-FakeEditor $pictures
$script:Faults.ActivateNoEffect = $true
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'NewPdl36' }
Assert-Equal $outcome.Report.Status 'Failed' 'A switch that does not land is a failure, not a success'
if ($outcome.Error -notlike '*ActiveDocument still reads*') { throw "The readback failure must be named (error was '$($outcome.Error)')." }
Assert-SessionReleased

Reset-FakeEditor $pictures
$script:Faults.NoWindows = $true
$outcome = Invoke-OfflineExecutor @{ ActivatePicture = 'NewPdl36' }
Assert-Equal $outcome.Report.Status 'Failed' 'A missing editor process is reported'
Assert-SessionReleased

Reset-FakeEditor $pictures
$script:Faults.ConnectionError = $true
$outcome = Invoke-OfflineExecutor @{ ListPictures = $true }
if ($outcome.Error -notlike '*Simulated connection failure*') { throw 'A connection failure must be reported.' }

# -OpenPicture
$temp = Join-Path ([IO.Path]::GetTempPath()) ('switch-exec-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $closed = Join-Path $temp 'Closed.pdl'
    Set-Content -LiteralPath $closed -Value 'x'
    $openFile = Join-Path $temp 'Open.pdl'
    Set-Content -LiteralPath $openFile -Value 'x'
    $withOpen = $pictures + [pscustomobject]@{ Name = 'Open.pdl'; Path = $openFile } + [pscustomobject]@{ Name = 'NewPdl50'; Path = 'NewPdl50' }

    Reset-FakeEditor $withOpen
    $outcome = Invoke-OfflineExecutor @{ OpenPicture = $closed }
    Assert-Equal $outcome.Error $null 'Opening a closed file must succeed'
    Assert-Equal $outcome.Report.Status 'Opened' 'A closed file is opened'
    Assert-Equal $outcome.Report.AlreadyOpen $false 'It was not open before'
    Assert-Equal $outcome.Report.ActivePathAfter $closed 'The stored path is read back'
    Assert-Equal $script:OpenCalls.Count 1 'Documents.Open is called once'
    Assert-Equal $script:OpenCalls[0][0] $closed 'The absolute path is passed'
    Assert-Equal $script:OpenCalls[0][1] 1 'Visible mode (constant from the type library) is passed'
    Assert-Equal ($script:RequestedConstants -join ',') 'hmiOpenDocumentTypeVisible' 'Only the visible constant is read'
    Assert-Equal $script:EditorDocs.Count ($withOpen.Count + 1) 'The picture is added'
    Assert-SessionReleased

    Reset-FakeEditor $withOpen
    $outcome = Invoke-OfflineExecutor @{ OpenPicture = $openFile.ToUpperInvariant().Replace('.PDL', '.pdl') }
    Assert-Equal $outcome.Error $null 'Opening an open file (path in other case) must succeed'
    Assert-Equal $outcome.Report.Status 'AlreadyOpenActivated' 'An open file is only brought forward'
    Assert-Equal $outcome.Report.AlreadyOpen $true 'It was open before'
    Assert-Equal $script:EditorDocs.Count $withOpen.Count 'No second copy is created'
    Assert-Equal $script:FakeApp.ActiveDocument.Name 'Open.pdl' 'The picture is active'

    Reset-FakeEditor $withOpen
    $script:Faults.OpenNoActivate = $true
    $outcome = Invoke-OfflineExecutor @{ OpenPicture = $closed }
    Assert-Equal $outcome.Report.Status 'Failed' 'An open that does not make the file active is a failure'
    if ($outcome.Error -notlike '*Documents.Open returned, but the active picture is*') { throw "The failure must be named (error was '$($outcome.Error)')." }
    Assert-SessionReleased

    Reset-FakeEditor $withOpen
    $script:Faults.OpenThrows = $true
    $outcome = Invoke-OfflineExecutor @{ OpenPicture = $closed }
    Assert-Equal $outcome.Report.Status 'Failed' 'A COM error from Open is reported'
    if ($outcome.Error -notlike '*Simulated Documents.Open failure*') { throw 'The COM error must be reported.' }
    Assert-SessionReleased

    Reset-FakeEditor $withOpen
    $script:Faults.ConstantsError = $true
    $outcome = Invoke-OfflineExecutor @{ OpenPicture = $closed }
    Assert-Equal $outcome.Report.Status 'Failed' 'A type-library failure must not fall back to a guessed constant'
    Assert-Equal $script:OpenCalls.Count 0 'Documents.Open is not called without the constant'

    foreach ($bad in @((Join-Path $temp 'Missing.pdl'), 'Closed.pdl', ($temp + '\*.pdl'), (Join-Path $temp 'Closed.txt'))) {
        Reset-FakeEditor $withOpen
        $outcome = Invoke-OfflineExecutor @{ OpenPicture = $bad }
        if ($null -eq $outcome.Error) { throw "A bad -OpenPicture path must fail: $bad" }
        Assert-Equal $script:Connections 0 "A bad path must be refused before connecting: $bad"
        Assert-Equal $script:OpenCalls.Count 0 "A bad path must not reach Documents.Open: $bad"
    }

    # WhatIf stays offline in every picture-switch mode.
    foreach ($parameters in @(@{ ListPictures = $true }, @{ ActivatePicture = 'NewPdl36' }, @{ OpenPicture = $closed })) {
        Reset-FakeEditor $withOpen
        $parameters.WhatIf = $true
        $outcome = Invoke-OfflineExecutor $parameters
        Assert-Equal $outcome.Error $null 'WhatIf must not fail'
        Assert-Equal $outcome.Report.Status 'NotExecuted' 'WhatIf must not execute'
        Assert-Equal $script:Connections 0 'WhatIf must never connect'
        Assert-Equal $script:OpenCalls.Count 0 'WhatIf must never open'
        Assert-Equal $script:ActivateCalls 0 'WhatIf must never switch'
    }
}
finally {
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}

# Picture-switch modes accept no object parameters, and cannot be combined with other modes.
foreach ($parameters in @(
    @{ ListPictures = $true; Left = 1 },
    @{ ActivatePicture = 'NewPdl36'; NewPicture = $true },
    @{ OpenPicture = 'C:\x.pdl'; PropertiesJson = '{}' },
    @{ ListPictures = $true; SavePicture = $true },
    @{ ActivatePicture = 'NewPdl36'; OpenPicture = 'C:\x.pdl' },
    @{ ActivatePicture = 'NewPdl36'; ConfirmedPictureName = 'NewPdl36.pdl' }
)) {
    Reset-FakeEditor $pictures
    $outcome = Invoke-OfflineExecutor $parameters
    if ($null -eq $outcome.Error) { throw "A bad picture-switch parameter combination must fail: $($parameters.Keys -join ', ')" }
    Assert-Equal $script:Connections 0 'A refused combination must not connect'
}

# Static safety checks: the switch functions never touch picture content or the file system beyond reading the path.
$switchFunctions = Get-ExecutorFunctions @('Invoke-WinCCPictureSwitch', 'Open-WinCCPictureFile', 'Get-WinCCActivePictureIdentity', 'Test-WinCCSameDocument', 'Get-WinCCPictureWindows', 'Set-WinCCActivePictureWindow', 'Wait-WinCCOpenedPicture', 'Wait-WinCCActivePicture', 'Get-WinCCOpenDocumentPaths')
$switchText = (($switchFunctions | ForEach-Object { $_.Extent.Text }) -join "`n")
foreach ($forbidden in @('\.Save\(', '\.SaveAs\(', '\.HMIObjects', '\.Delete\(', '\.Close\(', 'Stop-Process', '\.Kill\(', 'Properties\.Item')) {
    if ($switchText -match $forbidden) { throw "The picture-switch functions must not use '$forbidden'." }
}
if ($source -notmatch 'WM_MDIACTIVATE = 0x0222') { throw 'The switch must use WM_MDIACTIVATE.' }
$switchBody = (Get-ExecutorFunctions @('Invoke-WinCCPictureSwitch'))[0].Extent.Text
if ($switchText -notmatch "\`$constantName = 'hmiOpenDocumentTypeVisible'" -or $switchText -match 'hmiOpenDocumentTypeInvisible') { throw 'Pictures are opened visible only, with the constant read from the type library.' }
if (([regex]::Matches($switchText, '\.Open\(')).Count -ne 1) { throw 'Documents.Open must be called in exactly one place.' }
if (-not $switchBody.Contains("Status = 'AlreadyActive'")) { throw 'An already active picture must not be re-activated.' }
if ($switchBody -match 'Get-WinCCPictureWindows' -and $switchBody -notmatch 'Resolve-WinCCPictureWindow -Windows \$snapshot\.Windows -Name \$picture\.Name') { throw 'The window route is only for the document the Documents listing resolved.' }

Write-Output 'PASS: picture switching in New-WinCCGrafexeObject.ps1: name matching (extension, case, prefix, ambiguity), readback and waits, Documents.Open path validation and path-based confirmation, -ListPictures / -ActivatePicture / -OpenPicture end to end with fake COM and Win32 backends (failures, WhatIf, parameter combinations, cleanup) and static no-mutation checks'
