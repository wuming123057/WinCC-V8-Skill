# From the Manual's VBA to PowerShell COM

The Siemens manual documents Graphics Designer configuration as **VBA**. This skill reaches the same object model from **Windows PowerShell through COM** (`Grafexe.Application`). The members are the same, the host language is not. This page translates the manual's VBA idioms to what the executor does, and says how much of each is established.

Evidence labels: **target-tested** = observed on WinCC V8.0 Upd9 in [the live report](../tests/live/WinCC-V8.0-20261010-report.md) (V8.1 not tested); **executor** = the fixed executor does it and offline tests cover its control flow, without a separate live check; **unverified** = reasoning from the manual only.

Look the VBA member up with the sibling skill first (`read_manual.py --vba <name>`, `--vba-object <object>`, `--example <name>`, `--hmigo <name>` in `wincc-script-reference`), then translate with this page.

## Rules that do not change

- Only the [fixed executor](../scripts/New-WinCCGrafexeObject.ps1) changes pictures. Ad-hoc PowerShell COM is for **read-only** diagnostics; prefer the bundled [Read-WinCCLiveObject.ps1](../scripts/Read-WinCCLiveObject.ps1) for geometry, colors and value types. Anything below marked "draft" is for review or for a future, separately reviewed executor change.
- Windows PowerShell 5.1 (Desktop) in an STA apartment: `powershell.exe -NoProfile -STA -File ...`. The executor refuses PowerShell 7 and MTA (executor).
- One attach per invocation, serial operations on one captured document, release every COM reference, never close or kill Graphics Designer, never save (the operator saves).

## Translation table

| Manual VBA | PowerShell COM | Evidence |
|---|---|---|
| `ActiveDocument`, `Application.ActiveDocument` | `$app = [Runtime.InteropServices.Marshal]::GetActiveObject('Grafexe.Application')`, then `$doc = $app.ActiveDocument`. Fallback in the executor: `Microsoft.VisualBasic.Interaction::GetObject($null, 'Grafexe.Application')` | target-tested |
| `Documents.Add(1)` (new picture) | `$app.Documents.Add(1)`; the executor uses it only for `picture.mode = "new"` | target-tested |
| `ActiveDocument.HMIObjects("Circle1")` | `$doc.HMIObjects.Item('Circle1')`; by position `.Item($i)` with `.Count` | target-tested (name); executor (index) |
| `HMIObjects.AddHMIObject("n", "HMICircle")` | `$doc.HMIObjects.AddHMIObject('n', 'HMICircle')`; ActiveX through `AddActiveXControl('n', $progId)` | target-tested (`HMIRectangle`, `HMIButton`, `HMICircle`) |
| `Dim c As HMICircle` / `Dim o As HMIObject` | Nothing to declare. PowerShell binds late; the typed/generic distinction of the manual (pp. 2126-2127) disappears | unverified |
| `obj.Top = 40` | `$obj.Properties.Item('Top').Value = 40`. The executor uses this for ordinary manifest properties. `BackColor` is a typed direct-setter exception (see below); `text` and `borderColorRgb` also use direct setters | target-tested (geometry) |
| `obj.Properties("FlashBackColor") = True` | `$obj.Properties.Item('FlashBackColor').Value = $true` | executor |
| Reading `obj.ObjectName`, `obj.Text`, `obj.BorderColor` | Direct getters can return **COM property objects**, not values (observed for `ObjectName`, `Text`, `BorderColor`) even though the setters work. Read `$obj.Properties.Item('ObjectName').Value` (a `System.String`). Do not infer a getter's type from its setter | target-tested |
| `RGB(r, g, b)` | A number `R + 256*G + 65536*B`. The executor sets `BorderColor` with `[System.Drawing.Color]::FromArgb(r, g, b)`, and `BorderColor.Value` read back as `5276180` for (20, 130, 80), the same layout | target-tested (BorderColor); unverified for other colour properties |
| `obj.BackColor = RGB(r, g, b)` | Manifest `properties.BackColor` accepts an integer RGB value in `0..16777215` (`R + 256*G + 65536*B`). The executor splits it into R, G and B and sets the direct `BackColor` setter with `[System.Drawing.Color]::FromArgb(r, g, b)`, the same way as `BorderColor`, then verifies `Properties.Item('BackColor').Value`. Numeric assignment to that property object's `Value` failed with a COM cast error on the current target | target-tested on V8.0 Upd9, 2026-10-15: `FromArgb` set RGB(100,100,2) = `156772` on 200 objects (rectangles and circles) in an unsaved picture, read back unchanged with `GlobalColorScheme = False`. Black on 100 rectangles had passed earlier with the old `ColorTranslator.FromOle` conversion |
| `obj.Left = 10`, `obj.GlobalColorScheme = False` (direct members) | The executor sets `Left`, `Top`, `Width`, `Height` and `GlobalColorScheme` as direct members of the object, the way the manual's VBA examples do. Other properties still use `Properties.Item('<Name>').Value`, and every assignment is retried a bounded number of times on a transient error (reported) | target-tested on V8.0 Upd9, 2026-10-15, in the visible editor: single-batch creation of 200 objects with all properties, three times on new pictures (6.9 s, 3.6 s and 16.6 s), 0 retries, read back 200 of 200 with 0 mismatches each time |
| `Properties.Item('<Name>').Value = <value>` (generic route) | Fragile: failed with `System.InvalidCastException`, **HRESULT 0x80004002 (E_NOINTERFACE)** | target-tested on V8.0 Upd9, 2026-10-15: `GlobalColorScheme` failed on the first object, still failing after five retries over about four seconds, in the same editor session in which the direct-member route then succeeded; earlier windows showed the same cast error on `GlobalColorScheme` and on `Left`, and BackColor through this route failed from the start. The returned property object apparently does not expose an interface the PowerShell COM adapter needs; why it works at some times is not known. Avoid it where a direct member exists |
| Named constants (`hmiActionCreationTypeCScript`, `hmiEventTypeMouseClick`, ...) | **Do not exist in PowerShell.** Read them from the attached instance's type library with `WinCCGrafexe.TypeLibraryReader` (below). Never copy screenshot numbers | target-tested for the two creation enums |
| `obj.Events(1)` | `$obj.Events.Item(1)`; verify `EventType` and `EventName` on the returned object | target-tested |
| `event.Actions.AddAction(enum)` | `$event.Actions.AddAction($creationEnum)` returns the script action | target-tested |
| `script.SourceCode = "..."` | Assign the body as a plain PowerShell string. **No VBA quote doubling**: the V8.0 readback of `HMIRuntime.Trace "..." & vbCrLf` had single quotes. WinCC adds line breaks (see below) | target-tested |
| `script.Compiled`, `.ScriptType`, `.Prototype` | Read as properties; `ScriptType` 0 = VBS, 1 = C (manual p. 3024); `Prototype` was `Sub OnClick(ByVal Item)` for a mouse click | target-tested |
| `For Each x In collection` | `for ($i = 1; $i -le $c.Count; $i++) { $x = $c.Item($i) ... }`, releasing each `$x` in `finally` | executor |
| `With obj ... End With` | Repeat `$obj.` or hold `$props = $obj.Properties` and release it afterwards | executor |
| `Set x = Nothing` | `[Runtime.InteropServices.Marshal]::ReleaseComObject($x)` in `finally`, only when `IsComObject` | executor |
| `On Error GoTo` / `Err.Raise` | `try { } catch { }` and `throw`. Keep the HRESULT and message in the report; stop on the first failure, no automatic retry or rollback | executor |
| `MsgBox`, `Debug.Print` | `Write-Output` or JSON report fields. Never put these into a Runtime script body | executor |
| `Document_*` / `WithEvents` handlers | Not available through the fixed executor, and no PowerShell event hookup has been verified. These handlers run only while configuring (pp. 2167, 2178) | unverified |
| `Documents.Open`, `Save`, `SaveAs`, `Close`, `Export` | **Not used.** Signatures are unverified in this skill, and the executor never opens, saves or closes pictures | not used |
| Optional VBA parameters (`CreateDynamic(type, [SourceCode])`) | Pass only the documented arguments. Whether an omitted optional needs `[Type]::Missing` through PowerShell is unverified | unverified |
| `HMIGO` (tags, Tag Logging, texts, alarms) | Separate from Graphics Designer. Operator-supplied ProgID: `HMIGenObjects.HMIGO`. Require Configuration Studio running before live access. Supported creation/read script and registration diagnostics: [hmigo-tag-batch.md](./hmigo-tag-batch.md). See also `wincc-script-reference` `vba-other-editors.md` | operator-supplied ProgID; offline-tested; live compatibility unverified |

## Source-code strings

`SourceCode` is the Runtime body, assigned as text. In JSON manifests use JSON escaping, in a PowerShell script use a here-string or single-quoted string; do not reuse VBA's `""` rule or `& vbCrLf` building (the manual's VBA examples need them only because the body sits inside a VBA string literal, pp. 2164-2166).

On V8.0 Upd9 the adapter appends one newline to a VBS body, and prepends and appends one newline to a C body. The executor keeps the submitted body separate from the expected readback and does not trim other whitespace. The VBS/C body rules themselves (no `Sub`/`End Sub`, no outer braces) are in `wincc-script-reference` `vba-event-actions.md`.

## Reading enumerations from the type library

The executor's [GrafexeTypeLibrary.cs](../scripts/GrafexeTypeLibrary.cs) reads enum constants by name from the attached instance's type library, without calling `AddAction` or any other mutating member. It resolves the two creation enums for every event batch. The helper accepts any enum constant name, and throws if one of the requested names is missing, so ask for one name per call when a manual name may not exist:

```powershell
# Read-only. STA Windows PowerShell, Graphics Designer already running.
Add-Type -Path '.\wincc-engineering\scripts\GrafexeTypeLibrary.cs'
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('Grafexe.Application')
try {
    foreach ($name in 'hmiActionCreationTypeVBScript', 'hmiCycleType_2s', 'hmiVariableCycleType_2s') {
        try { "$name = " + [WinCCGrafexe.TypeLibraryReader]::ReadConstants($app, @($name))[$name] }
        catch { "$name : not in this type library" }
    }
}
finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
```

Use it to settle the manual's naming conflicts on the installed version, for example `hmiDynamicCreationTypeScript` versus `...CScript`/`...VBScript`, and `hmiVariableCycleType_*` versus `hmiCycleType_*` (see the traps in `wincc-script-reference` `code-recipes.md`). V8.0 Upd9 resolved VBS = 1 and C = 0, which differ from the numbers in manual screenshots: always resolve on the target, and re-resolve after a WinCC update.

## Drafts for operations the executor does not support

Since release 1.3.0, VBA58/59 (tag dynamic), VBA61/62 (script dynamic with a trigger) and VBA65 (direct connection) are supported by the executor's schema 3 (offline-tested only): use [dynamics-connections.md](./dynamics-connections.md) instead of the hand-written code below. The drafts remain as the reference translation, and VBA64 (an action on a property change), tag triggers and the Dynamic dialog stay unsupported.

These are PowerShell COM forms of the manual's examples. They are **unexecuted drafts**: not target-tested, and they change a picture, so they need review, an explicit batch plan and operator approval before anyone runs them. `$enum` is a hashtable of values read from the type library as above; `$p` is `$obj.Properties.Item('<Property>')` (the manual writes `obj.<Property>`; whether `$obj.<Property>` returns the same object is unverified).

```powershell
# VBA58 (p. 2158): tag connection on a property. Does not create the tag.
$trigger = $p.CreateDynamic($enum.hmiDynamicCreationTypeVariableDirect, 'Otto')
$trigger.CycleType = $enum.hmiVariableCycleType_2s      # the manual also prints hmiCycleType_2s: resolve

# VBA62 (p. 2166): VBS dynamic with a standard-cycle trigger
$script = $p.CreateDynamic($enum.hmiDynamicCreationTypeVBScript)
$script.SourceCode = $body                               # body only, no Sub/End Sub
$script.Trigger.Type = $enum.hmiTriggerTypeStandardCycle
$script.Trigger.CycleType = $enum.hmiCycleType_2s        # required for the standard cycle
$script.Trigger.Name = 'Trigger1'

# VBA64 (p. 2168): action when a property changes (Events(1) on a property is "Upon change")
$action = $p.Events.Item(1).Actions.AddAction($enum.hmiActionCreationTypeCScript)

# VBA65 (p. 2170): direct connection, button click copies one property to another
$conn = $button.Events.Item(1).Actions.AddAction($enum.hmiActionCreationTypeDirectConnection)
$conn.SourceLink.Type = $enum.hmiSourceTypeProperty
$conn.SourceLink.ObjectName = 'Rectangle_A'; $conn.SourceLink.AutomationName = 'Top'
$conn.DestinationLink.Type = $enum.hmiDestTypeProperty
$conn.DestinationLink.ObjectName = 'Rectangle_B'; $conn.DestinationLink.AutomationName = 'Left'
```

Properties of a draft to settle before any execution: the creation enums exist on the target (type library), every returned object is non-null, each intermediate COM object is released, existing dynamics and actions are read first (the executor's schema 2 policy is *preserve*), the tag exists, and `Compiled` and a source readback are checked after assigning a script. More cases: `wincc-script-reference` [grafexe-bridge.md](../../wincc-script-reference/references/grafexe-bridge.md).

## When a manual example cannot be translated

If a member needs behavior this page marks **unverified**, do not run a probe on a live picture. Report the exact member, the manual page and example ID, the installed WinCC version and the missing evidence, and offer a read-only diagnostic (property and type listing, type-library constant lookup) as the next step.
