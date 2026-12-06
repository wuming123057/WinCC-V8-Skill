# Code Generation Recipes (VBS, ANSI-C, VBA)

**Evidence**: manual-confirmed against the V8.1 09/2024 manual; page numbers are physical PDF pages and example IDs (`VBS139`, `VBA62`) are the manual's own markers. No recipe was run on a live WinCC. Snippets are condensed adaptations; open the cited page for the original before relying on a detail. See [source lookup](source-manual.md).

## Generation workflow

1. Classify the code: Runtime VBS, Runtime ANSI-C, or configuration-time VBA (see the decision guide in [SKILL.md](../SKILL.md)). A script attached to an object needs both layers: the VBA that creates it and the VBS/C body it runs.
2. Find the member and a matching example: `read_manual.py --api <name>` then `--example <name> --lang vbs|c|vba`. Read the cited page and the next page when the code continues.
3. Copy the manual's pattern, not a remembered one. Keep names, parameter order, enum names and the language boundary exactly.
4. State the evidence label of every non-trivial call (manual-confirmed / target-tested / unconfirmed) and list what was not verified: tag existence, picture name, enum numbers, Runtime behavior.
5. Never present generated code as tested. Route any live configuration through the approved executor or the operator's own review; see [grafexe-bridge.md](grafexe-bridge.md).

## Runtime VBS

Runtime VBS object access (`ScreenItems`, `Screens`, `Item`, layers, `DataSet`) has full contracts in [vbs-runtime-objects.md](vbs-runtime-objects.md) and the common properties in [vbs-common-members.md](vbs-common-members.md); the C picture functions in [c-graphics-objects.md](c-graphics-objects.md); VBA object creation and search in [vba-object-model.md](vba-object-model.md).

Tag reads and writes: [vbs-tag-io.md](vbs-tag-io.md) (`Tag.Write`, `TagSet.Write`, error handling).

| Need | Pattern | Source |
|---|---|---|
| Set an object property in a picture action | `ScreenItems("Rectangle1").BackColor = RGB(255,0,0)` | VBS139, p. 1032 |
| Several properties on one object | `Dim o : Set o = ScreenItems("Rectangle1") : o.BackColor = RGB(255,0,0)` | VBS140, p. 1033 |
| Object inside a picture window | `ScreenItems("ScreenWindow1").Screen.ScreenItems("Rectangle1")` | VBS199, p. 1033 |
| Object by path from the base picture | `HMIRuntime.Screens("ScreenWindow1.ScreenWindow2").ScreenItems("Rectangle1")` (window name alone is enough) | VBS141/142, p. 1034 |
| Screen object | `HMIRuntime.Screens("ScreenWindow1").FillColor = RGB(0,0,255)` | VBS122, p. 1023 |
| Change the picture in a picture window | `ScreenItems("ScreenWindow").ScreenName = "test"` | VBS126, p. 1026 |
| Change the base picture, also on a client | `HMIRuntime.BaseScreenName = "Serverprefix::New screen"` | VBS125, p. 1025 |
| Diagnostics output | `HMIRuntime.Trace "text"` (shown by GSC Diagnostics, also for C output) | VBS127, p. 1026 |
| Runtime language / stop Runtime | `HMIRuntime.Language = 1031` / `HMIRuntime.Stop` | VBS123/124, p. 1024 |
| Property dynamic through the return value | `Function BackColor_Trigger(ByVal Item)` then `BackColor_Trigger = RGB(125,0,0)` | VBS146, p. 1035 |

Rules and traps:
- `ScreenItems("...")` addresses objects only in Graphics Designer actions. In Global Script actions address objects through `HMIRuntime` (notes on pp. 1023, 1032, 1033).
- A property made dynamic through a return value is written only when the value differs from the last script result. Do not change that property from another C or VBS script (p. 1035).
- VBS199 (p. 1033) shows a complete `Sub OnLButtonUp(ByVal Item, ByVal Flags, ByVal x, ByVal y)` procedure. When assigning code through VBA `SourceCode`, omit `Sub` and `End Sub` (p. 3043).
- Global actions run on every project computer; a client check such as `Left(HMIRuntime.ActiveProject.Path, 1) = "\"` is the manual's pattern for server-only work (VBS180, p. 1036).

## Runtime ANSI-C

Tag I/O: [c-tag-io.md](c-tag-io.md). Function lookup: `read_manual.py --api <name> --area c-standard-functions` or `c-internal-functions`, then `--example <name> --lang c`.

| Topic | Contract | Source |
|---|---|---|
| New action skeleton | Already contains `#include "apdefap.h"`; the first three lines (including the action name) cannot be edited; the action returns `int` preset to 0 | p. 1119 |
| CrossReference rule | Declare every tag in the `WINCC:TAGNAME_SECTION` as `#define ApcTagName1 "TagName1"` and every picture in the `WINCC:PICNAME_SECTION`; put no other statements there; call functions with the defined names, e.g. `GetTagDWord(ApcTagName1)` | pp. 1117-1118 |
| Trigger types | Timer (acyclic or cyclic) and tag; an action without a trigger does not run on its own. Tag triggers have priority over cyclic triggers and fire only on a value change; exact cyclic timing is not guaranteed | pp. 1125-1127 |
| Trigger tag values | Values of tags in the trigger are already known when the action starts; `GetTag` on them is fast. Other tags need real `GetTag` requests | p. 1127 |
| Skip work on some events | Terminate early with a `return` value when a condition says the action should not continue | p. 1126 |
| Property functions | `GetHeight("events.PDL", "myCircle")` and `SetHeight("events.PDL", "myCircle", value)` take the picture and object names; example pages through `--example SetHeight` | VBA61/VBA66, pp. 2164, 2172 |

Traps:
- Picture names and tag names in action code must go through the `#define` sections to be recognized by CrossReference.
- C and VBS cannot call each other (SKILL.md decision guide); share state only through tags.
- A TRUE return from `SetTag...` is a function result, not proof the PLC was written (see c-tag-io.md).
- Manual inconsistency: in VBA61 (p. 2164) the C string calls `GetHeight(...)` without assigning the result to `lHeight`, while VBA66 (p. 2172) does. Use the VBA66 form.
- C code passed through VBA examples ends with a `//Return-Type: BOOL` or `//Return-Type: Void` comment (VBA61, VBA66). Treat that as the example convention and confirm in the installed editor.

## Configuration-time VBA

The event/action contracts are in [vba-event-actions.md](vba-event-actions.md). Additional manual-confirmed patterns:

| Need | Pattern | Source |
|---|---|---|
| Add an object | `Set o = ActiveDocument.HMIObjects.AddHMIObject("Circle1", "HMICircle")` | VBA30/VBA31, pp. 2126-2127 |
| Tag connection, direct | `Set t = o.Top.CreateDynamic(hmiDynamicCreationTypeVariableDirect, "Otto")` then `t.CycleType = hmiVariableCycleType_2s` | VBA58, p. 2158 |
| Tag connection, indirect | `o.Left.CreateDynamic(hmiDynamicCreationTypeVariableIndirect, "Anton")` | VBA59, p. 2158 |
| Dynamic dialog | `CreateDynamic(hmiDynamicCreationTypeDynamicDialog, "'Var'")` plus value-range objects | pp. 2159-2163 |
| Script dynamic (C / VBS) | `Set s = o.Radius.CreateDynamic(hmiDynamicCreationTypeVBScript)`; `s.SourceCode = code`; `s.Trigger.Type = hmiTriggerTypeStandardCycle`; `s.Trigger.CycleType = hmiCycleType_2s`; `s.Trigger.Name = "Trigger1"` | VBA62, p. 2166; C form VBA61, p. 2164 |
| Event action on an object | `Set s = o.Events(1).Actions.AddAction(hmiActionCreationTypeVBScript)`; `s.SourceCode = code` | VBA63/VBA67, pp. 2168, 2174 |
| Action when a property changes | `Set s = o.Radius.Events(1).Actions.AddAction(hmiActionCreationTypeCScript)` | VBA64, p. 2168 |
| Direct connection on an event | `Set d = button.Events(1).Actions.AddAction(hmiActionCreationTypeDirectConnection)`; `d.SourceLink.Type = hmiSourceTypeProperty`; `.SourceLink.ObjectName`, `.SourceLink.AutomationName`; the same for `DestinationLink` with `hmiDestTypeProperty` | VBA65, p. 2170 |
| Cyclic / picture / window trigger | `.Trigger.Type = hmiTriggerTypeStandardCycle` (with `CycleType`, required), `hmiTriggerTypePictureCycle`, `hmiTriggerTypeWindowCycle`, each with `.Trigger.Name` | VBA68/70/71, pp. 2176-2178 |
| Tag trigger for a script | `.Trigger.VariableTriggers.Add("VarTrigger", hmiVariableCycleType_10s)` | VBA69, p. 2177 |

Rules and traps:
- Naming a tag in `CreateDynamic` does not create the tag; create it in Tag Management (p. 2155 note), from VBA with the `HMIGO` class (see [vba-other-editors.md](vba-other-editors.md)).
- In a VBA string every embedded `"` is doubled, and the example code builds the body with `& vbCrLf`. The body for `SourceCode` contains no `Sub`/`End Sub` (VBS) or outer braces (C), pp. 3043-3044.
- `Events(1)` on an object is the mouse-click event for the objects listed on pp. 2497-2498; on a property it means "Upon change" (p. 2168). Check the object's events before using an index.
- Runtime event actions (mouse click, property change) are not the VBA event handlers such as `Document_HMIObjectPropertyChanged` (VBA72, p. 2179), which run only while configuring in Graphics Designer (pp. 2167, 2178).
- Manual inconsistencies to resolve against the installed type library, never by guessing:
  - `CreateDynamic` reference (p. 2317) lists `hmiDynamicCreationTypeScript`; the examples use `hmiDynamicCreationTypeCScript` and `hmiDynamicCreationTypeVBScript` (pp. 2164, 2166).
  - Tag-trigger cycle: `hmiVariableCycleType_2s` on pp. 2158 and 2790, `hmiCycleType_2s` on pp. 2318 and 2659. Script triggers use `Trigger.CycleType = hmiCycleType_...` (pp. 2166, 2176).
  - Tag name in the `SourceCode` argument: plain `"Otto"` on p. 2158, single-quoted `"'NewDynamic1'"` on pp. 2155 and 2659, and the reference (p. 2317) asks for single quotes. Confirm which form the installed version accepts.
  - `Documents.Open` / `Documents.Add` parameter tables (pp. 2270, 2371) name the enum `HMIDocumentType` with `HMIDocumentTypeVisible` / `HMIDocumentTypeInvisible`; the examples (pp. 2312, 2372, 2915) use `hmiOpenDocumentTypeVisible` / `hmiOpenDocumentTypeInvisible`, and only that form exists in the V8.0 Upd9 type library (values 1 and 2, read from the type library, not printed in the manual).
- The manual runs these procedures from the VBA editor (`F5`). Generated VBA is for operator review; it is not run by this skill.
