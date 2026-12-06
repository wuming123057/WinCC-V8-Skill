# Schema 3: Property Dynamics, Script Triggers and Direct Connections

The [executor](../scripts/New-WinCCGrafexeObject.ps1) accepts a schema 3 batch that adds **new** dynamics and direct connections to existing top-level objects of the active picture. It follows the schema 2 discipline: structure validation offline, a read-only preflight, an approved preflight artifact, one COM attachment, readback of every write, and no save.

**Evidence status: manual-confirmed contracts (VBA58, VBA59, VBA61, VBA62, VBA65, pp. 2158-2170) and offline-tested against fakes only. Nothing in schema 3 has run on a live WinCC instance.** Until a live report exists, execution additionally requires `-AcceptUnverifiedDynamics`. The reasons for each assumption are listed under [Unverified assumptions](#unverified-assumptions).

## What It Can and Cannot Do

| Operation | Supported | Not supported |
| --- | --- | --- |
| `setDynamic`, `kind: tag` / `tagIndirect` | Tag connection on one property with a standard cycle (`CreateDynamic` + `CycleType`) | Dynamic dialog (analog/binary/bit/direct ranges), animations |
| `setDynamic`, `kind: script` | VBS or C body on one property; trigger `standardCycle`, `pictureCycle` or `windowCycle` | Tag triggers (`Trigger.VariableTriggers.Add`: the manual does not say whether its first argument is a trigger name or a tag name) |
| `setDirectConnection` | Event click/down/up on an object copies one property to another (`hmiSourceTypeProperty` to `hmiDestTypeProperty`) | Constant or tag sources and destinations, other events |
| Anything on an existing dynamic or action | Nothing: preflight rejects it | Overwrite, replace, delete, append |

`Properties.Item('<Property>').DynamicStateType` must be 0 (the manual's own test for "no dynamic", p. 2800) and `IsDynamicable` must be true. A direct connection is added only to an event with no actions. Re-running a batch after it succeeded therefore fails preflight by design; remove the dynamic in Graphics Designer first.

## Manifest

```json
{
  "schemaVersion": 3,
  "picture": { "mode": "active", "name": "Process.pdl" },
  "operations": [
    { "action": "setDynamic", "name": "rectA", "expectedType": "HMIRectangle", "property": "Top",
      "dynamic": { "kind": "tag", "tag": "Otto", "cycle": "2s" } },
    { "action": "setDynamic", "name": "rectB", "expectedType": "HMIRectangle", "property": "Height",
      "dynamic": {
        "kind": "script", "language": "VBS",
        "sourceCode": "Dim item\nSet item = HMIRuntime.ActiveScreen.ScreenItems(\"rectB\")\nitem.Height = item.Height + 5",
        "trigger": { "type": "standardCycle", "cycle": "2s", "name": "Trigger1" },
        "tagDependencies": []
      } },
    { "action": "setDirectConnection", "name": "rectA", "expectedType": "HMIRectangle", "event": "mouseClick",
      "source": { "type": "property", "object": "rectA", "property": "Top" },
      "destination": { "type": "property", "object": "rectB", "property": "Left" } }
  ]
}
```

| Field | Rule |
| --- | --- |
| `picture` | `mode: active` with `name`, as in schema 2. The operator confirms the picture with `-ConfirmedPictureName`. |
| `name`, `expectedType` | The object to change and the `Type` observed by `-InspectPicture` (string or integer), checked at preflight. |
| `property` | Automation name such as `Top`, `Radius`, `BackColor`. Look it up with `read_manual.py --type` or `--vba-object`. |
| `dynamic.kind` | `tag`, `tagIndirect` or `script`. |
| `dynamic.tag`, `dynamic.cycle` | The tag name and the enum suffix of the variable cycle, e.g. `2s` becomes `hmiVariableCycleType_2s`. The tag is added to the tag dependencies automatically. |
| `dynamic.language`, `sourceCode` | `VBS` or `C` (case-sensitive). A VBS body has no `Sub`/`Function` wrapper. Write plain text, not VBA string literals: no `""` doubling and no `& vbCrLf`. |
| `dynamic.trigger` | `type`: `standardCycle` (requires `cycle` such as `2s`, resolved as `hmiCycleType_<cycle>`), `pictureCycle` or `windowCycle` (no `cycle`). `name` is required, as in every manual example. |
| `dynamic.tagDependencies` | Explicit array of the tags the body uses; empty only when it uses none. |
| `event` | `mouseClick`, `leftButtonDown`, `leftButtonUp`, `rightButtonDown` or `rightButtonUp`, as in schema 2. |
| `source`, `destination` | `type` is `property`; `object` and `property` name the ends. Both objects and properties must exist at preflight. They cannot be the same property. |

One operation per `(name, property)` for dynamics and per `(name, event)` for connections.

## Enum Resolution

No number is ever hard-coded. The executor builds enum names from the manifest, reads them from the attached instance's type library in one call, and refuses to run if any name is missing. Because the manual prints two naming families, a name that does not exist on the target stops the preflight instead of falling back.

| Role | Enum name |
| --- | --- |
| Tag dynamic | `hmiDynamicCreationTypeVariableDirect` / `hmiDynamicCreationTypeVariableIndirect` |
| Script dynamic | `hmiDynamicCreationTypeVBScript` / `hmiDynamicCreationTypeCScript` (p. 2317 also prints `hmiDynamicCreationTypeScript`; the examples and this executor use the two language names) |
| Tag cycle | `hmiVariableCycleType_<cycle>` |
| Trigger | `hmiTriggerTypeStandardCycle` / `hmiTriggerTypePictureCycle` / `hmiTriggerTypeWindowCycle`, plus `hmiCycleType_<cycle>` for a standard cycle |
| Direct connection | `hmiActionCreationTypeDirectConnection`, `hmiSourceTypeProperty`, `hmiDestTypeProperty` |

The resolved values are written to the report (`ResolvedEnums`) and are part of the approved snapshot hash, so a WinCC update between preflight and execution invalidates the approval.

## Commands

Run with `powershell.exe -NoProfile -STA -File <script>` against an open picture, as for schema 2.

```powershell
# 1. Offline structure check, no connection
.\New-WinCCGrafexeObject.ps1 -ManifestPath .\dynamics.json -ValidateOnly

# 2. Read-only preflight: resolves enums, reads each property/event, creates nothing
.\New-WinCCGrafexeObject.ps1 -ManifestPath .\dynamics.json -PreflightOnly -ConfirmedPictureName 'Process.pdl' > .\dynamics.preflight.json

# 3. Execution after the preflight report and tags were reviewed by the operator
.\New-WinCCGrafexeObject.ps1 -ManifestPath .\dynamics.json -ConfirmedPictureName 'Process.pdl' `
    -ApprovedPreflightPath .\dynamics.preflight.json -ConfirmedTagDependencies -AcceptUnverifiedDynamics
```

When some operation declares a tag (every tag dynamic does), choose one execution-only dependency policy:

For picture configuration, default to `-AllowUnresolvedTagDependencies` in the reviewed command. Tag creation is separate: do not block picture editing or ask for tag-existence confirmation. The executor's explicit switch records this configuration-only policy; it does not require a separate operator question. Reserve tag checks for requested tag validation or Runtime commissioning.

- `-ConfirmedTagDependencies`: the operator has verified the declared tags, types and required access; the report records `OperatorAsserted`.
- `-AllowUnresolvedTagDependencies`: the operator explicitly wants configuration before tags exist or are verified and will resolve them later; the report records `DeferredByOperator`. Do not also pass `-ConfirmedTagDependencies`.

For example, replace `-ConfirmedTagDependencies` in step 3 with `-AllowUnresolvedTagDependencies` to configure first and create tags later. This does not create tags, waive the approved preflight, acknowledge unverified dynamics, skip readback, or prove Runtime readiness. If WinCC rejects an unresolved name, the batch still stops and reports partial changes. Create/verify tags, numeric types, access and initial values before Runtime use. With no declared tags, the report records `NoneDeclared`.

`-AcceptUnverifiedDynamics` is accepted only for schema 3 execution, never for validation or preflight.

## What Is Verified After Each Write

| Operation | Readback |
| --- | --- |
| Tag dynamic | `VarName` equals the tag, `CycleType` equals the resolved enum, the property's `DynamicStateType` is no longer 0 |
| Script dynamic | `ScriptType` (0 VBS, 1 C), `SourceCode` equals the approved body after trimming leading/trailing line breaks (property dynamics are not yet observed, unlike the schema 2 boundary-newline rules), `Trigger.Type`, `Trigger.CycleType` for a standard cycle, `Trigger.Name`, and `Compiled = True` |
| Direct connection | `SourceLink` and `DestinationLink` `Type`, `ObjectName` and `AutomationName`, and exactly one action on the event |

A failed write stops the batch, marks the remaining operations `NotRun`, reports `MutationAttempted`, `DynamicCreated` and `NeedsReview`, and leaves the partial dynamic for the operator to inspect. Nothing is deleted, saved or closed.

## Unverified assumptions

Each one is exercised only by an offline fake today. A live run should confirm them and record the result in the live report.

1. `Properties.Item('<Property>')` exposes `IsDynamicable`, `DynamicStateType`, `CreateDynamic` and `Events`, as the manual shows on the `Property` object (pp. 2317, 2800).
2. `CreateDynamic(<enum>)` called with one argument is accepted through PowerShell's COM binder for a script dynamic (the second parameter is optional).
3. `VariableTrigger.VarName` returns the tag exactly as passed.
4. The `Trigger` returned by a script dynamic reads back `Type`, `CycleType` and `Name`; `ScriptType` on a property script uses the same 0/1 values as event scripts.
5. A direct connection's `SourceLink.Type` and `DestinationLink.Type` take `hmiSourceTypeProperty` and `hmiDestTypeProperty` without extra properties.
6. The enum names above exist on the installed version (V8.1 is untested; the executor fails the preflight if they do not).

Related lookups: [powershell-com-bridge.md](./powershell-com-bridge.md) for the VBA translation and draft code, and `wincc-script-reference` [code-recipes.md](../../wincc-script-reference/references/code-recipes.md) (dynamics rows) for the manual examples.
