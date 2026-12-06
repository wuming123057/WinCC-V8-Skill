# Bridge to wincc-engineering

Use this when a picture-automation request needs something the fixed executor in `wincc-engineering` does not offer. Opening the project and launching the editors is the job of `wincc-operations`; see its [project-session-workflow.md](../../wincc-operations/references/project-session-workflow.md). The executor supports schema 1 (create/edit pictures and objects), schema 2 (VBS/C mouse-event bodies on existing objects) and, since 1.3.0, schema 3 (new tag or script property dynamics with a cyclic trigger, and property-to-property direct connections; offline-tested only, see its [dynamics-connections.md](../../wincc-engineering/references/dynamics-connections.md)). It also has separate, bounded picture modes: `-InspectPicture`, `-SavePicture`, and `-ListPictures` / `-ActivatePicture` / `-OpenPicture` (switch the active picture, see [vba-object-model.md](vba-object-model.md#documents-the-active-picture-and-opening-files-pp-2263-2270-2371-2372-2481-2668-2915-2916)). Rows marked *schema 3* below are covered by it; everything else is outside it. This file finds the matching manual example; it does not extend the executor.

## Rules

1. Report the boundary first: the executor does not support the requested operation. Do not invent manifest fields, generate an unapproved replacement executor, or probe the live picture with `AddAction` or `CreateDynamic`.
2. Offer the manual example as reference material: the page, the example ID, the objects and enums it uses, and the evidence label. Open the page with `read_manual.py --page N` before quoting details.
3. Present adapted code as a draft for operator review or for a future, separately reviewed executor change. The sibling skill's [powershell-com-bridge.md](../../wincc-engineering/references/powershell-com-bridge.md) translates the manual's VBA into the PowerShell COM form that `wincc-engineering` uses (type-library enums instead of VBA constants, `Properties.Item(...).Value`, COM release) and gives unexecuted drafts for several rows below. State what stays unverified: tag existence, installed enum names, picture names, Runtime behavior.
4. Keep the layers apart: the VBA that creates a dynamic or action is configuration-time; its `SourceCode` body is Runtime VBS or C. Use [code-recipes.md](code-recipes.md) for both.
5. For an object inventory, use [vba-object-model.md](vba-object-model.md) (VBA `Find`, ProgIDs) and [vbs-object-types.tsv](vbs-object-types.tsv) (Runtime `Type` identifiers); the two name lists differ, and a rounded rectangle is its own type.

## Capability map

| Request the executor cannot do | Manual example | Objects and members to verify | Notes |
|---|---|---|---|
| Tag connection on a property (direct), *schema 3* | VBA58, p. 2158; reference VBA141/VBA359, pp. 2318, 2659 | `Property.CreateDynamic`, `HMIVariableTrigger`, `CycleType`, `VarName` | Does not create the tag. Cycle enum prefix differs between pages; resolve in the type library |
| Tag connection (indirect), *schema 3* | VBA59, p. 2158 | same | same |
| Dynamic dialog (analog, binary, bit, direct) | pp. 2159-2163 | `hmiDynamicCreationTypeDynamicDialog`, `ResultType`, `AnalogResultInfos`, `BinaryResultInfo`, `VariableStateValue` | `--example DynamicDialog` for further pages |
| Property dynamic with a VBS script, *schema 3* | VBA62, p. 2166; VBA357, p. 2644 | `CreateDynamic`, `HMIScriptInfo`, `Trigger`, `SourceCode` | Return value of the script drives the property (see VBS146, p. 1035) |
| Property dynamic with a C script, *schema 3* | VBA61, p. 2164 | same | Manual code omits an assignment; see code-recipes.md |
| Action when a property changes | VBA64, p. 2168 | `Property.Events(1)`, `Actions.AddAction`, `SourceCode` | Property event 1 means "Upon change" |
| Direct connection (copy a property value on an event), *schema 3* | VBA65, p. 2170 | `hmiActionCreationTypeDirectConnection`, `HMIDirectConnection`, `SourceLink`, `DestinationLink`, `ObjectName`, `AutomationName` | The result object has no `SourceCode` |
| Triggers for dynamics: standard cycle, picture cycle, window cycle, *schema 3* | VBA68, VBA70, VBA71, pp. 2176-2178 | `Trigger.Type`, `Trigger.CycleType`, `Trigger.Name` | `CycleType` is required for the standard cycle |
| Tag trigger for a script | VBA69, p. 2177 | `Trigger.VariableTriggers.Add(name, cycle)` | Not in schema 3: the page does not say whether the first argument is a trigger name or a tag name |
| Events other than mouse click, or event actions on non-mouse events | pp. 2167-2168, 2497-2499, 2809-2811 | `HMIEvents`, `EventType`, `EventName` | Object and property event indices differ; pages 2498 and 2810 disagree for some picture events |
| Replace or append to an existing action | pp. 2415-2416 | `HMIActions` | The executor deliberately preserves existing actions; this needs a reviewed policy, not an example |
| Create the tag a dynamic or script uses | `HMIGO.CreateTag`, HMIGO_003, p. 3226; see [vba-other-editors.md](vba-other-editors.md) | `HMIGO`, `HMIGO_TAG_TYPE`, `TagStart`, ... | Separate editor class and permissions; tag start values for binary tags are `0` or `1`. Supported batch creation/read script, offline-tested with live compatibility unverified: [hmigo-tag-batch.md](../../wincc-engineering/references/hmigo-tag-batch.md) |
| Cyclic or tag-triggered Runtime action outside a picture (Global Script) | VBS pp. 82-93; C pp. 1125-1132 | Global Script editor | Configured in the editor UI; no VBA API is documented for it. Report as a manual step |
| Libraries, layers, groups, customized objects | pp. 2103-2117 (libraries), 2121-2122 (layers), 2139-2147 (groups), 2148-2152 (customized objects) | `HMIObjects`, group members | Use the object inventory and schema 1 limits first |
| Close a picture, `Documents.Add`, invisible open, `LockedByCreatorID` check before overwriting | `Close` p. 2306, `Add` p. 2270, `Open` p. 2371, VBA810/VBA811 pp. 2915-2916 | `Documents`, `Document.Close`, `LockedByCreatorID`, `Application.ApplicationDataPath` | Not in the executor (it opens visibly only and never closes). Details and the enum-name discrepancy: [vba-object-model.md](vba-object-model.md#documents-the-active-picture-and-opening-files-pp-2263-2270-2371-2372-2481-2668-2915-2916) |

## Finding more cases

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --example CreateDynamic --lang vba
uv run --script $reader --example 'VBA65'
uv run --script $reader --api Trigger --area vba-reference
uv run --script $reader --toc 'Creating Dynamics'
```

Use the same lookup for the VBS and C bodies that will run in Runtime: `--example <Tag or function name> --lang vbs` or `--lang c`.

## What to hand back to the user

- The unsupported operation and why the executor stops there.
- The best-matching example (ID and page), the exact objects and enums it relies on, and any manual inconsistency noted above.
- A reviewed draft clearly marked as unexecuted, plus the verification steps: installed version and type library, tag existence, backup, readback, `Compiled`, operator save, Runtime test.
