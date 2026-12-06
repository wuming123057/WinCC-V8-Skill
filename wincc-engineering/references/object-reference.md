# Verified API Boundaries and Object Catalog

Reference scope: Siemens *WinCC V8.1: Scripting (VBS, ANSI-C, VBA)*, September 2024. The manual describes the configuration object model as VBA; this skill reaches it through PowerShell COM, see [powershell-com-bridge.md](./powershell-com-bridge.md). Catalogs are navigation aids; verify version-specific members and control installation on the target machine.

## Existing Evidence

- Target-tested on WinCC V8.0 Upd9 ([live report](../tests/live/WinCC-V8.0-20261010-report.md)): attaching to `Grafexe.Application`, `ActiveDocument`, `Documents.Add(1)`, `AddHMIObject` for `HMIRectangle`, `HMIButton` and `HMICircle`, `HMIObjects.Item(Name)`, `Properties.Item(Name).Value` setters and readback, the direct `.Text` and `.BorderColor` setters, `Properties.Item("ObjectName").Value` as the name source, and type-library resolution of the action-creation enums. V8.1 was not tested.
- The V8.1 manual p. 2080 confirms `AddHMIObject("myButton", "HMIButton")` and the button's direct `.Text` label member.
- Manual pp. 2279-2280 confirm `AddActiveXControl(Name, ProgID)` and the AlarmControl ProgID. `AddHMIObject` explicitly excludes ActiveX controls (p. 2286).
- The executor uses `HMIObjects.Item(Name)` and `Properties.Count`, `Properties.Item(index).Name`, `DisplayName`, and `Properties.Item(Name).Value`. Inventory additionally uses ObjectName and Type (manual pp. 2954, 3075-3076). It does not guess document `Name`, `FullName`, `Open`, `Save`, or `SaveAs` signatures.
- [Event-action support](./event-actions.md) uses documented object Events, EventType/EventName, Actions.AddAction and HMIScriptInfo SourceCode/ScriptType/Compiled. ScriptType 0=VBS and 1=C is documented by the p. 3024 example; creation enums are separate and read from the attached instance's type library, never inferred from ScriptType or the internal-only ActionType.
- Direct getters such as `ObjectName`, `Text` and `BorderColor` can return COM property objects even when their setters work. Read values through `Properties.Item(Name).Value` and check the returned type.

## Looking Up Members, Types and Examples

Load the sibling `wincc-script-reference` skill for anything the executor does not already cover. From the project root:

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --vba AddHMIObject                 # method, syntax, owners, example IDs
uv run --script $reader --vba HMICircle                    # VBA object name -> object page
uv run --script $reader --vba-object Circle                # properties and methods the page lists
uv run --script $reader --type HMIRectangle                # Runtime VBS Type identifier and page
uv run --script $reader --example CreateDynamic --lang vba # example pages and the manual's example IDs
```

Details: the [VBA members guide](../../wincc-script-reference/references/vba-members-guide.md) (object names, events, methods), [vba-object-model.md](../../wincc-script-reference/references/vba-object-model.md) (create, find, select) and [vba-event-actions.md](../../wincc-script-reference/references/vba-event-actions.md). Exact class names, signatures, writable properties and value types still require the matching manual page or installed help. Do not use Runtime `HMIRuntime` to edit configuration; that object belongs only inside an authored VBS Runtime body.

## Standard HMI Objects

For a manifest's `objectType` or legacy `-ObjectType`, these names occur in V8.1 `AddHMIObject` examples (object reference pp. 2450-2631). The complete list of VBA object names with pages is in the [VBA members guide](../../wincc-script-reference/references/vba-members-guide.md#object-names-progid--hmi--vba-object-name); the ProgID is `HMI` plus the VBA object name (manual p. 2286).

| Request | Type |
| --- | --- |
| Button / round button | `HMIButton` / `HMIRoundButton` |
| Circle / ellipse / rectangle / rounded rectangle | `HMICircle` / `HMIEllipse` / `HMIRectangle` / `HMIRoundRectangle` |
| Line / polyline / polygon | `HMILine` / `HMIPolyLine` / `HMIPolygon` |
| Static text / graphic / SVG | `HMIStaticText` / `HMIGraphicObject` / `HMISVGObject` |
| I/O field / checkbox / combo box / list box | `HMIIOField` / `HMICheckBox` / `HMIComboBox` / `HMIListBox` |
| Slider / multi-line edit / option group | `HMISlider` / `HMIMultiLineEdit` / `HMIOptionGroup` |
| Picture window / status display / text list | `HMIPictureWindow` / `HMIStatusDisplay` / `HMITextList` |
| Bar graph / advanced analog display | `HMIBarGraph` / `HMIAdvancedAnalogDisplay` |

These identify what to insert, not how to configure it for Runtime. Verify geometry/property names and expected values separately, including `Left`, `Top`, and `Width`.

Names for inserting objects (VBA ProgIDs) and `Type` values read back from existing objects are not guaranteed to be the same list. V8.0 Upd9 returned `HMIRectangle`, `HMIButton` and `HMICircle` for the objects it created. The Runtime VBS `Type` identifiers differ for some types (the VBA `PieSegment` is `HMICircleSegment` and `EllipseArc` is `HMIEllipticalArc` there), and a rounded rectangle is its own type (`HMIRoundRectangle`) that the manual also says is mapped to `HMIRectangle` in the Runtime object model (p. 195). For "every rectangle" decide from the observed inventory, see [vbs-object-types.tsv](../../wincc-script-reference/references/vbs-object-types.tsv) (`--type`) and the [VBA object names](../../wincc-script-reference/references/vba-members-guide.md#object-names-progid--hmi--vba-object-name), and do not map an integer `Type` to a class name by guessing.

## ActiveX Controls

For `activeXProgId` or legacy `-ActiveXProgId`, the manual lists these controls on pp. 2280-2281:

| Request | ProgID |
| --- | --- |
| AlarmControl | `CCAxAlarmControl.AxAlarmControl.1` |
| OnlineTrendControl | `CCAxOnlineTrendControl.AxOnlineTrendControl.1` |
| OnlineTableControl | `CCAxOnlineTableControl.AxOnlineTableControl.1` |
| UserArchiveControl | `CCAxUserArchiveControl.AxUserArchiveControl.1` |
| Gauge | `XGAUGE.XGaugeCtrl.1` |
| Digital/analog clock | `DACLOCK.DaclockCtrl.1` |
| Symbol library | `SiemensHMI.SymbolLibrary.1` |
| Slider control | `SLIDER.SliderCtrl.1` |

Check installed registration and, for another version, Graphics Designer's Insert a Control dialog. An HMI button is not `PBUTTON.PbuttonCtrl.1`: the manual marks that older ActiveX as supported only through WinCC V7.3.

Placing I/O, alarm, trend, archive, or picture-window objects does not configure tag sources, filters, connections, or logging. Do not mark those requirements complete after insertion alone.

## Property Discovery and Legacy Calls

Use `-InspectPicture -ConfirmedPictureName 'Process.pdl'` to read top-level object names and actual Type values before selecting an event batch. A Type can be a string or integer; do not convert an observed integer to a guessed class name. Inventory does not expand groups/nested pictures. Use schema 2 `-PreflightOnly` to inspect selected objects' supported mouse events and existing actions without mutating them.

Single-object calls remain available through [the executor](../scripts/New-WinCCGrafexeObject.ps1). They require Windows PowerShell STA for COM execution and the intended picture manually active. The following paths match this repository's root layout:

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -Name "circleMain" -ListProperties
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -Name "circleMain" -ObjectType "HMICircle" -Height 250
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -Name "startButton" -ObjectType "HMIButton" -Text "Start"
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -Name "alarmView" -ActiveXProgId "CCAxAlarmControl.AxAlarmControl.1"
```

`-ListProperties` lists `Name` and `DisplayName`; only `Name` is a property lookup key. It neither creates nor changes an object and cannot be combined with `-NewPicture` or property values. It does not determine writability or valid ranges.

For a small single-object update, invoke inside the same Windows PowerShell STA session to avoid shell-dependent JSON/hashtable quoting:

```powershell
$executor = (Resolve-Path '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1').Path
& $executor -Name 'circleMain' -Existing -Properties @{ Height = 275 }
& $executor -Name 'circleMain' -Existing -PropertiesJson '{"Height":275}'
& $executor -Name 'circleMain' -Existing -BorderColorRgb 1,2,3
```

`-Existing` requires at least one value and never creates a missing object. In legacy mode, values merge in order: explicit geometry, `-Properties`, then `-PropertiesJson`. JSON numeric/Boolean values keep their types. A hashtable can still carry already-verified typed COM values not supported by the scalar batch schema.

Use legacy `-NewPicture` only when explicitly requested; batch mode selects this in the manifest instead. Neither mode opens existing picture files, saves, or closes the editor. Read-only, dynamic, control-specific, or incompatible typed properties can reject a setter; inspect partial changes before retrying.
