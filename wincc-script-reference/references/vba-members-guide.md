# Graphics Designer VBA: Members, Events and Object Names

**Evidence**: manual-confirmed, extracted from the VBA reference (pp. 2225-3212) into [vba-members.tsv](vba-members.tsv) (792 rows: 539 properties, 110 methods, 35 events, 84 objects, 24 listings) and [vba-object-members.tsv](vba-object-members.tsv) (2,338 object-to-member links). Configuration time only; not run on a live WinCC. Event/action members: [vba-event-actions.md](vba-event-actions.md). Creating, finding and selecting objects: [vba-object-model.md](vba-object-model.md).

## Look things up

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --vba CreateDynamic            # method: syntax, page, example IDs
uv run --script $reader --vba SourceCode --kind property
uv run --script $reader --vba HMICircle                # by the VBA object name
uv run --script $reader --vba ScriptInfo --kind property   # properties whose page lists ScriptInfo as owner
uv run --script $reader --vba-object Circle            # what the Circle page lists: properties, methods, events
uv run --script $reader --vba-object HMICircle --kind method
```

Columns of `vba-members.tsv`: `name`, `kind` (property, method, event, object, listing), `qualifier` (the listing a generic `Add` applies to), `page`, `section`, `syntax` (methods and events), `type`/`access` (when the page prints them), `vba_name` (objects), `objects` (owners, from "See also"), `examples` (the manual's `VBAnn` IDs), `summary`.

- A property page often describes the same property for several objects. `objects` shows the owners the page links to, not necessarily every object that has the property; `--vba-object <name>` shows what an object page links to. Confirm on the property page.
- `type` and `access` are rarely printed in the VBA reference; an empty cell means "not stated".
- The page of an object is the heading page; the see-also links continue on the next page and are included.

## Object names (ProgID = `HMI` + VBA object name)

`AddHMIObject("name", "ProgID")` takes the name printed under "VBA Object Name" (p. 2286). Names are as printed in the manual; the groups follow the Graphics Designer palette (as in the Runtime type table), the pages themselves are not grouped this way.

| Group | VBA object name (page) |
|---|---|
| Standard | `HMICircle` 2453, `HMICircularArc` 2456, `HMIEllipse` 2486, `HMIEllipseArc` 2489, `HMIEllipseSegment` 2492, `HMILine` 2540, `HMIPieSegment` 2572, `HMIPolygon` 2575, `HMIPolyLine` 2578, `HMIRectangle` 2593, `HMIRoundRectangle` 2601, `HMIStaticText` 2615 |
| Smart | `HMI3DBarGraph` 2410, `HMIApplicationWindow` 2434, `HMIBarGraph` 2437, `HMIComboBox` 2460, `HMIGraphicObject` 2506, `HMIGroupDisplay` 2512, `HMIIOField` 2526, `HMIListBox` 2543, `HMIMultiLineEdit` 2554, `HMIPictureWindow` 2568, `HMIStatusDisplay` 2619, `HMITextList` 2631, `HMISVGObject` 2625, `HMIFaceplateObject` 2499 |
| Windows | `HMIButton` 2445, `HMICheckBox` 2449, `HMIOptionGroup` 2564, `HMIRoundButton` 2597, `HMISlider` 2609 |
| Tube | `HMITubePolyline` 2650, `HMITubeTeeObject` 2652, `HMITubeDoubleTeeObject` 2647, `HMITubeArcObject` 2645 |
| Other | `HMIGroup` 2510, `HMICustomizedObject` 2466, `HMISymbolLibrary` 2629, `HMIAdvancedAnalogDisplay` 2419, `HMIAdvancedStateDisplay` 2423 |
| Controls (not created by `AddHMIObject`) | `HMIDotNetControl` 2483 (`AddDotNetControl`), `HMIWPFControl` 2665 (`AddWPFControl`), `HMIOLEObject` 2561 (`AddOLEObject`), ActiveX control 2417 (`AddActiveXControl`; the page prints "HMIActiveX control") |
| Dynamics and actions | `HMIVariableTrigger` 2658, `HMITrigger` 2643, `HMIScriptInfo` 2604, `HMIDynamicDialog` 2484, `HMIDirectConnection` 2475, `HMISourceLink` 2613, `HMIDestLink` 2473, `HMIEvent` 2496, `HMIAnalogResultInfo` 2426, `HMIBinaryResultInfo` 2442, `HMIBitResultInfo` 2443, `HMIVariableStateValue` 2655, `HMIQualityCodeStateValue` 2585, `HMIRange` 2591, `HMIProperty` 2583, `HMIAnimation` 2429, `HMIPropertyAnimationNode` 2430 |
| Application and documents | `HMIApplication` 2432, `HMIDocument` 2477, `HMIView` 2661, `HMILayer` 2537, `HMIMenu` 2546, `HMIMenuItem` 2550, `HMIToolbar` 2635, `HMIToolbarItem` 2639, `HMIFolderItem` 2503, `HMIDataLanguage` 2469, `HMILanguageFont` 2530, `HMILanguageText` 2534, `HMIObject` 2521 |
| Listings | `HMIObjects` 2523, `HMIDefaultObjects` 2517, `HMIActions` 2415, `HMIEvents` 2497, `HMIGroupedObjects` 2516, `HMIDocuments` 2481, `HMIViews` 2663, `HMIProperties` 2582, `HMIVariableTriggers` 2660, `HMIAnalogResultInfos` 2427, `HMISelectedObjects` 2606, `HMIConnectionPoints` 2463, `HMIMenus` 2548, `HMICustomToolbars` 2637 (the Toolbars page), `HMILayer` 2538 (printed for the Layers page) |

The type identifiers that Runtime VBS reports (`ScreenItem.Type`) are a different list; see [vbs-object-types.tsv](vbs-object-types.tsv). For example the VBA object `PieSegment` is `HMICircleSegment` at Runtime, and `EllipseArc` is `HMIEllipticalArc`.

## Events (Graphics Designer, configuration time)

These are VBA event handlers that run while you edit in Graphics Designer. They are not the Runtime object events (mouse click, property change) that `Events(n).Actions` configures (pp. 2167, 2178).

- Picture-level handlers are written in the picture's document module (`ThisDocument`) as `Document_<Event>`.
- Application-level events need the application object declared first: `Dim WithEvents <Name> As grafexe.Application`; the handler is then `<Name>_<Event>`, for example `objGDApplication_BeforeDocumentClose` (p. 2227).
- Handlers with a `CancelForwarding As Boolean` parameter can stop forwarding the event (default False).
- When Graphics Designer is open, events are also raised by changes made in other editors. Close it when changing pictures elsewhere (p. 2178).

| Event (page) | Handler signature as printed |
|---|---|
| Activated (2225) | `Document_Activated(CancelForwarding As Boolean)` |
| BeforeClose (2226) | `Document_BeforeClose(Cancel As Boolean, CancelForwarding As Boolean)` |
| BeforeSave (2234) | `Document_BeforeSave(Cancel As Boolean, CancelForwarding As Boolean)` |
| BeforeVisibleFalse (2235) | `Document_BeforeVisibleFalse(Cancel As Boolean, CancelForwarding As Boolean)` |
| BeforeHMIObjectDelete (2229) | `BeforeHMIObjectDelete(ByVal HMIObject As IHMIObject, Cancel As Boolean, CancelForwarding As Boolean)` (printed without a prefix) |
| DocumentPropertyChanged (2244) | `Document_DocumentPropertyChanged(ByVal Property As IHMIProperty, CancelForwarding As Boolean)` |
| HMIObjectAdded (2245) | `Document_HMIObjectAdded(ByVal HMIObject As IHMIObject, CancelForwarding As Boolean)` |
| HMIObjectMoved (2246) | `Document_HMIObjectMoved(ByVal HMIObject As IHMIObject, CancelForwarding As Boolean)` |
| HMIObjectPropertyChanged (2247) | `Document_HMIObjectPropertyChanged(ByVal Property As IHMIProperty, CancelForwarding As Boolean)` |
| HMIObjectResized (2248) | `Document_HMIObjectResized(ByVal HMIObject As IHMIObject, CancelForwarding As Boolean)` |
| MenuItemClicked (2252) | `<Name>_MenuItemClicked(ByVal MenuItem As IHMIMenuItem)` |
| Opened (2256) | `Document_Opened(CancelForwarding As Boolean)` |
| Saved (2257) | `Document_Saved(CancelForwarding As Boolean)` |
| SelectionChanged (2257) | `Document_SelectionChanged(CancelForwarding As Boolean)` |
| ToolbarItemClicked (2260) | `Document_ToolbarItemClicked(ByVal ToolbarItem As IHMIToolbarItem)` |
| ViewCreated (2261) | `Document_ViewCreated(ByVal pView As IHMIView, CancelForwarding As Boolean)` |
| ConnectionEvent (2236) | `ConnectionEvent(eConnEventType, HMIConnector, HMIConnectedObject, CancelProcess, CancelForwarding)` |
| BeforeDocumentClose (2227), BeforeDocumentSave (2228) | `objGDApplication_BeforeDocumentClose(Document As HMIDocument, Cancel As Boolean)`, `..._BeforeDocumentSave(...)` |
| BeforeLibraryFolderDelete (2230), BeforeLibraryObjectDelete (2232) | `objGDApplication_...(LibObject As HMIFolderItem, Cancel As Boolean)` |
| BeforeQuit (2233) | `objGDApplication_BeforeQuit(Cancel As Boolean)` |
| DataLanguageChanged (2236), DesktopLanguageChanged (2238) | `objGDApplication_...(lCID As Long)` |
| DocumentActivated (2239), DocumentCreated (2240), DocumentOpened (2241), DocumentSaved (2242) | `objGDApplication_...(Document As HMIDocument)` |
| LibraryFolderRenamed (2249), LibraryObjectRenamed (2250) | `objGDApplication_...(LibObject As HMIFolderItem, OldName As String)` |
| NewLibraryFolder (2254), NewLibraryObject (2255) | `objGDApplication_...(LibObject As HMIFolderItem)` |
| Started (2258), WindowStateChange (2262) | `objGDApplication_Started()`, `objGDApplication_WindowStateChanged()` |
| LibraryObjectAdded (2251) | printed as `HMIObjectPropertyChanged(...)`, which looks copied from another page; read the page |

## Common methods

Syntax as printed (`Expression` is the object the method is called on). All 110 methods are rows with `kind = method` in [vba-members.tsv](vba-members.tsv); list the methods an owner page links to with `--vba <owner> --kind method`.

| Need | Method (page) |
|---|---|
| Create objects | `Expression.AddHMIObject("ObjectName", "ProgID")` 2286; `AddActiveXControl("ObjectName", "ProgID")` 2279; `AddOLEObject(ObjectName, ServerName, [CreationType], [UseSymbol])` 2289; `AddDotNetControl(ObjectName, ControlType, InGAC, AssemblyInfo)` 2282; `AddWPFControl(...)` 2292 |
| Find, select, delete | `Find([ObjectType], [ObjectName], [PropertyName])` 2333; `Delete()` 2320; `DeleteAll()` 2322; `SelectAll()` 2389; `DeselectAll()` 2325; `CopySelection()` 2311; `DuplicateSelection()` 2327; `CreateGroup()` 2318; `Ungroup(Parameter)` 2408; `CreateCustomizedObject()` 2314 |
| Dynamics | `CreateDynamic(DynamicType, [SourceCode])` 2317; `DeleteDynamic` 2323; `CreateDynamicDialog([Code as String], iResultType as Long)` 2315 |
| Actions and triggers | `Expression.Actions.AddAction(HMIActionCreationType)` 2278 (the page prints the generic form `Expression.Method(...)`); `Add(VarName, Type)` on `VariableTriggers` 2274 |
| Other `Add` forms | `Add(RangeTo, ResultValue)` AnalogResultInfos 2265; `Add(Name)` AnimationNodes 2267; `Add(Key)` CustomToolbars 2268; `Add [HMIOpenDocumentType]` Documents 2270; `Add(Index)` GroupedObjects 2271; `Add(Value)` Ranges 2273; `Add()` Views 2275 |
| Properties by name | `GetPropertyValue(RangeValue, PropName)` 2344; `SetPropertyValue(PropName, RangeValue, PropValue)` 2396; `AddProperty(Name)` 2277; `DeleteProperty(PropName)` 2324 |
| Documents | `Open(FileName, [HMIOpenDocumentType])` 2371; `Save()` 2386; `SaveAs(FileName)` 2387; `Item(Index)` 2361; `Remove(Index)` 2375; `Export(Type, Path)` 2332 |
| Layout | `AlignLeft/AlignRight/AlignTop/AlignBottom()` 2293-2297; `CenterHorizontally/CenterVertically()` 2302-2303; `SameWidth/SameHeight/SameWidthAndHeight` 2379-2384; `BringToFront/SendToBack` 2300/2391; `FlipHorizontally/FlipVertically()` 2337-2338; `Rotate()` 2378 |
| Layers | `SetCSLayerVisible(Index, Val)` 2392; `SetRTLayerVisible(Index, Val)` 2402; `IsCSLayerVisible(Index)` 2359; `IsRTLayerVisible(Index)` 2360 |
| Menus | `InsertMenu(Position, Key, DefaultLabel)` 2350; `InsertMenuItem(...)` 2352; `InsertSubmenu(...)` 2355; `InsertSeparator(Position, Key)` 2354; `InsertToolbarItem(Position, Key, DefaultToolTipText)` 2357 |
| Dialogs | `ShowPropertiesDialog()` 2403; `ShowTagDialog()` 2405; `ShowSymbolLibraryDialog()` 2404 |

## Traps from the extracted pages

- Placeholders left in the manual: `CascadeWindows` prints `Expression.Methode(Parameter)` (p. 2301), `TileWindowsHorizontally/Vertically` print `Expression.Methode()` (p. 2406-2407), and `AddAction` prints `Expression.Method(...)`. Take the real parameters from the parameter table and the example.
- The page `GetAnimatedPropertyName` prints the syntax `GetAnimationPropertyName(Index)` (p. 2341).
- Naming differs between lists: the VBA object `AnimationDynamic` is `HMIAnimation`, `AnimationNode` is `HMIPropertyAnimationNode`, `Toolbars` is `HMICustomToolbars`, and the Layers page prints `HMILayer`. Use the printed name only after confirming in the installed type library.
- Several enums used by these members (`HMIActionCreationType`, `HMIDynamicCreationType`, cycle and trigger types) are documented by name only in the reference. See the warnings in [code-recipes.md](code-recipes.md#configuration-time-vba) before using them.
