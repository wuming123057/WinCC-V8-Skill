# Graphics Designer VBA: Objects, Creation, Search and Selection

**Evidence**: manual-confirmed, V8.1 09/2024, pp. 2125-2133, 2222-2223, 2286-2287. Event/action members are in [vba-event-actions.md](vba-event-actions.md); dynamics and triggers in [code-recipes.md](code-recipes.md#configuration-time-vba). All of this is configuration time: the VBA editor in Graphics Designer, not Runtime. Not run on a live WinCC.

## Collections (p. 2125)

| Collection | Contains | Use |
|---|---|---|
| `HMIObjects` | All object types of the current picture in one list; not split into Standard, Smart, Windows, Controls | Loop over every object, address by name `ActiveDocument.HMIObjects("Circle1")` or by index `ActiveDocument.HMIObjects(1)` |
| `Selection` | The objects currently selected in the picture | Align (`AlignLeft`, `AlignRight`, `AlignTop`, `AlignBottom`), `CreateGroup`, `CreateCustomizedObject`, `DeselectAll` (p. 2129) |
| `HMIDefaultObjects` | Default property settings of object types | Change what new objects start with |

Object lookup by name or index is the documented access; whether a name is unique within the picture is not stated on these pages, so inventory before addressing by name.

## Creating an object (pp. 2126-2128, 2286-2287)

`Expression.AddHMIObject("ObjectName", "ProgID")` on `HMIObjects`:

- `ObjectName` is the name used to address the object in the list.
- `ProgID` is the VBA object name prefixed with `HMI`, for example `HMICircle`, `HMIRectangle`.
- It adds a standard, smart or Windows object at the upper-left corner of the picture, with the predefined property values, as if double-clicked in the object palette.
- Not for controls: use `AddActiveXControl` for an ActiveX control and `AddOLEObject` for an OLE element (p. 2286).

Two ways to hold the result (VBA30, VBA31):

```vb
Dim o As HMIObject                       ' generic: standard properties only, e.g. Top, Left
Set o = ActiveDocument.HMIObjects.AddHMIObject("CircleAsHMIObject", "HMICircle")
o.Properties("FlashBackColor") = True    ' any other property goes through Properties(...)

Dim c As HMICircle                       ' typed: type-specific properties directly
Set c = ActiveDocument.HMIObjects.AddHMIObject("CircleAsHMICircle", "HMICircle")
c.FlashBackColor = True
```

`Properties("BorderWidth")` on the generic type and `.BorderWidth` on the typed object are used to set the same properties in VBA33 and VBA34 (p. 2131).

## Finding, selecting, deleting (pp. 2131-2133)

```vb
Set found = ActiveDocument.HMIObjects.Find(ObjectName:="*Circle*")     ' wildcards ? and * (VBA36)
Set found = ActiveDocument.HMIObjects.Find(ObjectType:="HMICircle")    ' VBA37
Set found = ActiveDocument.HMIObjects.Find(PropertyName:="BackColor")  ' VBA38
For Each member In found: ... member.ObjectName ...: Next              ' result is an HMICollection
ActiveDocument.HMIObjects("name").Selected = True                      ' VBA35
ActiveDocument.HMIObjects(1).Delete                                    ' VBA39
```

Search is by name pattern, by object type, or by having a property. A name pattern is not a type filter, so use `ObjectType` for "all rectangles" and decide separately how a rounded rectangle, a group or a nested object should be treated (rounded rectangle is its own object type, `RoundRectangle`, p. 2287).

## Type names

- The `ProgID` for `AddHMIObject`/`Find(ObjectType:=...)` is `HMI` plus the VBA object name (p. 2286). The VBA object list (pp. 2222-2223, 2287) uses names such as `EllipseArc`, `PieSegment`, `StaticText`, `RoundRectangle`, `OptionGroup`, `RoundButton`. All printed VBA object names with pages: [vba-members-guide.md](vba-members-guide.md#object-names-progid--hmi--vba-object-name).
- The Runtime VBS `Type` identifiers are a different list (`HMIEllipticalArc`, `HMICircleSegment`, `HMITextField`, `HMIRoundRectangle`, `HMIOptionGroup`, `HMISwitch`, ...; see [vbs-object-types.tsv](vbs-object-types.tsv) and `--type`). Do not use one list's name in the other API. Confirm a VBA ProgID on its own object page or in the installed type library.

## Documents, the active picture and opening files (pp. 2263, 2270, 2371-2372, 2481, 2668, 2915-2916)

**Evidence**: the contracts are manual-confirmed; the "observed" notes are from a live V8.0 Upd9 run on 2026-10-15 with `wincc-engineering`.

| Need | Member | Notes |
|---|---|---|
| All open pictures | `Application.Documents` (listing, p. 2481; property p. 2799) | 1-based `Item(i)`, `Count`; `For Each` works (VBA238) |
| The active picture | `Application.ActiveDocument` (p. 2668) | Returns the picture that **has the input focus**; an error if none is open. The manual warns that focus can move when another editor (for example CrossReference) accesses a picture, and recommends referencing a picture unambiguously through `Documents`. Only a getter is documented. `wincc-engineering` follows this recommendation: pictures that are named (manifests, `-InspectPicture`, `-SavePicture`) are found through `Documents` by name, and live-tested so on V8.0 Upd9 (read, write and `SaveAs` of a picture that was not in front) |
| Open a saved picture | `Documents.Open(FileName, [HMIOpenDocumentType])` (p. 2371, VBA175) | `FileName` is the PDL name, with a path unless the file is in the open project's `GraCS` folder. Default is visible (direct editing); invisible mode is not shown in the editor, is reachable only through `Documents` and is made visible again with the `Hide` property |
| Create a picture | `Documents.Add [HMIOpenDocumentType]` (p. 2270) | Same type argument |
| Close | `Documents.Close` (p. 2306), `CloseAll` (p. 2307); `Document.Close` | Not used by `wincc-engineering` |
| Save | `Document.Save` (p. 2386), `SaveAs` (p. 2387), `Documents.SaveAll` | See the engineering [picture-save.md](../../wincc-engineering/references/picture-save.md) |

- **Enum names.** The parameter tables of `Open` and `Add` (pp. 2270, 2371) call the argument type `HMIDocumentType` with values `HMIDocumentTypeVisible` / `HMIDocumentTypeInvisible`. The examples (pp. 2312, 2372, 2915-2916) use `hmiOpenDocumentTypeVisible` / `hmiOpenDocumentTypeInvisible`. On the target the type library contains only the example form: `hmiOpenDocumentTypeVisible` = 1, `hmiOpenDocumentTypeInvisible` = 2, and the `HMIDocumentType…` names do not exist. The manual does not print the numbers; read them from the installed type library (`wincc-engineering` does) rather than writing 1 or 2.
- **There is no `Activate` for a picture.** `Document` has no `Activate` method on the target; the manual's `Activate` methods (p. 2263) belong to `View` and `Application`. To bring a picture forward, observed: `Documents.Open` on a picture that is already open makes it the active picture, does not add a second copy and returns its `Document`; on a closed saved file it opens it, makes it active, and `Document.Path` is then the full file path (an unsaved picture reports only its name as `Path`). A new, unsaved picture has no file, so `Open` cannot reach it.
- **Picture names include the folder.** From V8 the same picture name can exist in several folders under `GraCS`; Graphics Designer and the references use `folder\Name.Pdl` relative to `GraCS` (operator-stated; observed live: `Document.Name` is `Electronics\Framework\Start.Pdl`, `Document.Path` the full file path). The manual's examples use plain names (`"Test.PDL"`, `"test"`) and only say the picture must be in the project's `GraCS` folder (p. 2371), so a manual example with a bare name means a picture directly in `GraCS`. Match names case-insensitively on the whole relative name; never by file name alone.
- **`ApplicationDataPath` (p. 2687).** The manual describes it as the complete path of the active picture. Observed on V8.0 Upd9 (2026-10-15): it returns the project's local GraCS folder with a trailing backslash (`C:\Project\ElectronicsDemoHDNew\GraCS\`), and `Application.ProjectName` returns the local `.mcp` path. `wincc-engineering` uses it to complete a picture name relative to GraCS for `SaveAs`, so no absolute path is passed.
- **Locking before overwrite.** A picture created with SIMATIC Manager has `LockedByCreatorID = TRUE`; its `CreatorID` is not passed on by `SaveAs` (p. 2915). The manual's overwrite check is VBA811 (p. 2916): open the existing file with `Documents.Open(Application.ApplicationDataPath & name, hmiOpenDocumentTypeInvisible)`, read `LockedByCreatorID`, and only when it is `False` close it and `SaveAs` over it; otherwise refuse. VBA810 (p. 2915) shows that such a locked picture can still be opened, changed and saved in place without changing the property. `wincc-engineering` does not implement this check yet (its overwrite guard is the file's existence plus `-AllowOverwrite`). The example's `ApplicationDataPath & name` fits the observed value: the GraCS folder plus a name relative to it.

## Lifecycle and references (p. 2129)

- Release references you hold to controls, standard objects and documents by setting them to `Nothing`, after closing the document (VBA861 shows open, edit, `Save`, `Close`, then `Nothing`).
- That example opens a file with `grafexe.Application.Documents.Open(path, hmiOpenDocumentTypeInvisible)` and saves it. `wincc-engineering` attaches to the running editor and now also opens (visible mode only), activates and saves pictures, each as its own reviewed step; it never closes a picture.
- Errors: the example uses `On Local Error GoTo` with a handler that may `Resume Next`. Resuming after a failed `AddActiveXControl` can leave a half-configured picture; this skill's advice is to stop and report instead.

## Naming caution

The manual omits the `HMI` prefix in some descriptive headings (see [ch37](../chapters/ch37-vba-api-reference.md)). `HMIObjects` is the list, `HMIObject` the generic object, `HMICollection` the search result type. Check the exact class spelling in the reference page before writing it.
