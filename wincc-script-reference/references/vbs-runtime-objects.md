# Runtime VBS Object Model: HMIRuntime, Screens, ScreenItems and Related Objects

**Evidence**: manual-confirmed against the V8.1 09/2024 manual (physical PDF pages; example IDs are the manual's own). Not run on a live WinCC. Tag objects are in [vbs-tag-io.md](vbs-tag-io.md). Member lookup for anything not listed: `read_manual.py --api <name> --area vbs-reference`, then read the cited page.

## Object map (pp. 130-133)

Access is hierarchical: pictures, layers and graphic objects are reached through `HMIRuntime`, and objects and layers always through the picture that contains them. Tags are reached directly through `HMIRuntime.Tags`.

```text
HMIRuntime ─ Screens ─ Screen ─ ScreenItems ─ ScreenItem (object types: HMIRectangle, HMIButton, ...)
         │             ├─ Layers ─ Layer
         │             ├─ DataSet ─ DataItem
         │             └─ ActiveScreenItem
         ├─ Tags ─ Tag / CreateTagSet ─ TagSet
         ├─ DataSet, ActiveScreen, ActiveProject (Project), Alarms, Logging
         └─ Language, BaseScreenName, CurrentContext, Stop, Trace
```

Lists behave like standard VBS collections except `Tags` (no `Enum`, no `Count`, no index access). Inside a picture action the implicit names are `Item` (the current object), `ScreenItems` and `DataSet` (of that picture). These shortcuts do not exist in Global Script (pp. 1023, 1032, 1033); address objects through `HMIRuntime` there.

## HMIRuntime (pp. 143-144, 1007)

| Member | Contract | Source |
|---|---|---|
| `Language` | INTEGER, read/write. LCID such as 1031 (German) or 1033 (English-US) | p. 570, VBS76 |
| `BaseScreenName` | STRING, read/write. Writing changes the base picture: `HMIRuntime.BaseScreenName = "[Serverprefix::]Name"`. Reading returns the name without the server prefix. Omit the `.PDL` extension | p. 415 |
| `ActiveProject` | Returns a `Project` object with `Name` (no path or extension) and `Path` | pp. 151, 365, VBS159 |
| `ActiveScreen` | The picture that contains the object with the current focus. If the focus is on a picture window, the picture inside the window. `HMIRuntime.ActiveScreen.Parent.ObjectName` is the picture that holds the window | p. 366, VBS68 |
| `CurrentContext` | Server prefix context: in an action of a picture shown in a picture window from a server it returns `"<Package>::"`; in an action of the local base picture an empty string | p. 485 |
| `Tags` | The `Tags` list | p. 740 |
| `DataSet` | The global `DataSet` list | pp. 141, 143 |
| `Stop` | Ends WinCC Runtime: `HMIRuntime.Stop` | p. 1007, VBS124 |
| `Trace` | `HMIRuntime.Trace "text"` writes to the diagnostics window; the argument is a STRING | p. 1007, VBS127 |

`Alarms` and `Logging`: `HMIRuntime.Alarms(1)` returns an alarm object; set `State`, `Comment`, `UserName`, `ProcessValues(n)`, then call `Create "<application>"` (VBS360, p. 135). `HMIRuntime.Logging.Restore(path, from, to, -1)` and `.Remove(...)` swap archive segments (VBS187-189, pp. 136, 140, 149). These two are not verified further here.

## Screens list and Screen object (pp. 158-163)

`HMIRuntime.Screens(<access code>)` where the code expresses the picture hierarchy:

```text
[<BasePicture>.]<PictureWindow>[:<Picture>] ... .<PictureWindow>[:<Picture>]
```

- Picture names may be omitted at any level, and a picture window name alone is unique enough: `HMIRuntime.Screens("ScreenWindow")` (VBS9) or `...("BaseScreenName.ScreenWindow:ScreenName")` (VBS8).
- The base picture is `Screens(1)`, `Screens("")` or `Screens("BaseScreenName")` (VBS10-12).
- `Screen.AccessPath` equals the full access code. Omit `.PDL` in all picture names (p. 162).
- In a multi-user project give the server prefix for a picture that is not on the local computer (p. 161).
- The list contains all open pictures and also invisible ones. `Count`, `Item` and enumeration work as for collections; `Screens.Refresh` redraws all visible pictures (VBS149, p. 978).

`Screen` represents a picture in Runtime:

| Member | Contract | Source |
|---|---|---|
| `Enabled`, `Height`, `Width`, `Zoom`, `FillStyle`, `BackColor`, `FillColor` | Writable picture properties (`objScreen.Width = objScreen.Width + 20`, VBS7) | p. 159 |
| `ScreenItems`, `Layers`, `DataSet` | Child lists of this picture | p. 158 |
| `ActiveScreenItem` | The object that currently has the focus: `HMIRuntime.Screens("ScreenWindow1").ActiveScreenItem.ObjectName` | p. 367, VBS69 |
| `Parent` | The picture window that embeds the picture; undefined (zero) for the base picture | p. 159 |
| `Activate`, `Refresh` | Methods. `Screens(1).Refresh` redraws the base picture at once (VBS150). `Activate` sets the focus; do not configure focus assignments during a ButtonDown event | pp. 887, 978 |

After a picture change, every open reference to a picture that is no longer displayed is invalid (p. 159). Do not keep `Screen` or `ScreenItem` references across a picture change.

CrossReference for picture names that the compiler cannot see: add `' WINCC:SCREENNAME_SECTION_START`, `Const ScreenNameInAction = "ScreenName"`, `' WINCC:SCREENNAME_SECTION_END` in the VBS action (p. 160). Picture changes through `HMIRuntime.BaseScreenName = "Name"` are recognized automatically.

## ScreenItems list and ScreenItem object (pp. 152-157, 172)

`ScreenItems("Rectangle1")` returns one object by name; `ScreenItems(n)` and `ScreenItems.Item(n)` by index, counted from 1 (`For i = 1 To ScreenItems.Count`, VBS6, VBS99). The parent is the picture that contains the object. All objects of a picture are listed, so loop and test `Type` instead of relying on name prefixes.

Properties every ScreenItem has (p. 152):

| Member | Contract | Source |
|---|---|---|
| `ObjectName` | STRING, read-only. For a picture it is the picture name | p. 635, VBS80/81 |
| `Type` | STRING, read-only: the VBS type identifier, for example `HMIRectangle`. For non-WinCC controls and OLE objects the version-independent ProgID. Add error handling when reading ProgID details | p. 829, VBS91/92 |
| `Visible` | VARIANT_BOOL, read/write (`objScrItem.Visible = False`) | p. 867, VBS95 |
| `Enabled` | BOOLEAN, read/write. TRUE allows operation | p. 503 |
| `Left`, `Top` | LONG, read/write, pixels from the top-left of the picture to the top-left corner of the object's enclosing rectangle | pp. 590, 799, VBS79 |
| `Width`, `Height` | LONG, pixels | pp. 869, 551 |
| `Layer` | Read-only; 32 layers, layer 0 at the bottom. The page declares LONG but its note says layer 0 is output as "Layer0"; verify the returned type before comparing | p. 572, VBS78 |
| `Parent` | Reference to the superordinate object. Go down with `Screen`/`ScreenItems`, up with `Parent` | pp. 152, 655 |
| `Activate` | Method. Sets the focus; raises an error if the object cannot be operated, so use `On Error Resume Next` to evaluate it | pp. 152, 887 |

Further properties depend on the object type; they are listed on the type's page (`--type <identifier>` gives the page). Properties are read and written the same way for any type.

Traps:
- **Type identifiers are not unique per object type.** `HMIBar` is used by both 3D Bar and Bar, `HMISlider` by Slider and the WinCC Slider Control, `HMIButton` by Button and the WinCC Push Button Control. The full list with pages is in [vbs-object-types.tsv](vbs-object-types.tsv) (`--type`).
- **Rectangle and rounded rectangle** have different VBS identifiers (`HMIRectangle`, `HMIRoundRectangle`), but the manual says both are mapped to `HMIRectangle` in the object model. Because their properties differ, query a type-specific property under `On Error Resume Next` (p. 195). Button and push button are mapped to `HMIButton` the same way (p. 242).
- **Embedded controls**: when an ActiveX control or OLE object has a property with the same name as a ScreenItem property, the ScreenItem property wins. Reach the control's own property through `.object` (VBS196, p. 157). `.object` exists only for ActiveX controls and OLE objects; WinCC controls expose theirs directly (VBS197).
- Name-based filters such as `Left(name, 5) = "rect_"` do not select a type. Decide by `Type`, and confirm how rounded rectangles and nested/group members should be treated.

### Item and the event procedure shapes

`Item` is the object the action belongs to: `Item.BackColor = RGB(255,0,0)` (VBS195, p. 145). Procedure shapes shown by the manual:

| Context | Shape | Source |
|---|---|---|
| Mouse click | `Sub OnClick(ByVal Item)` | VBS5, VBS6, pp. 155, 157 |
| Left button released | `Sub OnLButtonUp(ByVal Item, ByVal Flags, ByVal x, ByVal y)` | VBS199, p. 1033 |
| Property made dynamic by return value | `Function BackColor_Trigger(ByVal Item)` | VBS146, p. 1035 |

A VBS `SourceCode` assigned through VBA is the body only, without these headings (p. 3043; see [vba-event-actions.md](vba-event-actions.md)).

## Layers (pp. 145-147, 572)

32 layers per picture. VBS counts the `Layers` list from 1, so layer 1 is `Layers(2)` (the manual's rule, p. 146) and, by the same counting, layer 0 is `Layers(1)`; `Layers(2).Visible = vbFalse` hides layer 1 (VBS4). `Layer` has `Visible` and `Name`; its parent is the picture.

## DataSet and DataItem (pp. 137-142)

Exchange data between actions: `HMIRuntime.DataSet` is global and lasts for the whole Runtime session; `HMIRuntime.Screens("name").DataSet` (or plain `DataSet(...)` inside the picture) lasts while the picture is displayed.

```vb
HMIRuntime.DataSet.Add "motor1", 23
HMIRuntime.Trace "motor1: " & HMIRuntime.DataSet("motor1").Value & vbNewLine
HMIRuntime.DataSet.Remove("motor1")
```
(adapted from VBS162, p. 142; enumeration with `For Each data In HMIRuntime.DataSet` is VBS164.)

- Methods: `Add`, `Item`, `Remove`, `RemoveAll`; property `Count`.
- Access by name. Index access changes as entries come and go and is meant only for listing, in alphabetical order.
- A missing name returns `VT_Empty` and raises an exception.
- `Screen`, `Screens`, `ScreenItem`, `ScreenItems`, `Tag` and `TagSet` objects cannot be stored; other object references must be multiread-enabled. Classes are not supported.

## Tags and TagSet (pp. 168-171; details in vbs-tag-io.md)

- `HMIRuntime.Tags("Name")` only; no index, `Count` or enumeration. The tag must exist in WinCC tag management for error-free access.
- `Tags("Serverprefix::Name")` sets `ServerPrefix`; a bare name takes `ServerPrefix` and `TagPrefix` from the current context, that is the picture window (VBS15/16, p. 169). `TagPrefix` on a picture window takes effect when the picture is reloaded and is not available for controls (p. 740).
- `HMIRuntime.Tags.CreateTagSet` returns a `TagSet` with `Add`, `Item`, `Read`, `Write`, `Remove`, `RemoveAll`. Tags are sorted alphabetically, and the index follows that order, not insertion order. `Write 1` / `Read 1` go directly to the AS (pp. 170-171).
- `LastError` codes (pp. 570-571): `0x00000000` OK, `0x80040001` execution error, `0x80040002` tag error, `0x80040003` server not available, `0x80040004` multi-tag error. The `LastError` page says a read must have been executed for it to return a value, while the `Tag.Write` pages use `LastError` and `ErrorDescription` after a write (pp. 1010-1011; see vbs-tag-io.md). For a TagSet, check each tag's `LastError` to find the failing tag.
- Manual typo: VBS169 (p. 170) writes `myTags = HMIRuntime.Tags.CreateTagSet` without `Set`; an object assignment needs `Set` (VBS168 does it correctly).

## Faceplate types (pp. 130, 163-164)

In a faceplate type `HMIRuntime` is deactivated and `SmartTags` is used: `SmartTags("var1")` for faceplate tags and `SmartTags("Properties\wide")` for instance properties (VBS306-308). Normal WinCC tag management is not available there.
