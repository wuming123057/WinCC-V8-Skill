# Existing-Object VBS/C Mouse Actions

## Scope and evidence

The fixed [executor](../scripts/New-WinCCGrafexeObject.ps1) supports a schema 2 **event-only** batch for existing top-level objects in an active picture. Schema 1 creation/property editing and legacy flags remain unchanged. Create objects in a separate reviewed schema 1 batch before configuring events. Property dynamics and direct connections are a separate batch, schema 3: [dynamics-connections.md](./dynamics-connections.md).

Siemens WinCC V8.1 09/2024 manual contracts (the manual describes them as the VBA model; the executor reaches the same members through PowerShell COM, see [powershell-com-bridge.md](./powershell-com-bridge.md)):

| Contract | Manual page(s) |
|---|---|
| Configure Runtime object events through the object model (VBA in the manual) | 2167-2168 |
| `Actions.AddAction(HMIActionCreationType)`, named C/VBS choices | 2278 |
| More than one action on an event | 2415-2416 |
| Object mouse-event indices, property-versus-object distinction | 2497-2498 |
| `HMIScriptInfo` | 2604-2606 |
| Internal-only `ActionType`, not a creation enum | 2667 |
| `Compiled` read-only compilation status | 2773 |
| `EventName` / `EventType` | 2809-2810 |
| Generated `Prototype` | 3001 |
| `ScriptType`: example maps 0 to VBS, 1 to C | 3023-3024 |
| `SourceCode`: VBS body only; C outer-function body only | 3043-3044 |
| Object `Type` may be a string or integer | 3075-3076 |

For detailed script semantics load `wincc-script-reference`. In this project's sibling layout see [VBA action contracts](../../wincc-script-reference/references/vba-event-actions.md), [VBA members, events and object names](../../wincc-script-reference/references/vba-members-guide.md), [Runtime VBS objects](../../wincc-script-reference/references/vbs-runtime-objects.md), [VBS tag I/O](../../wincc-script-reference/references/vbs-tag-io.md), [C tag I/O](../../wincc-script-reference/references/c-tag-io.md), and [bounded original-PDF lookup](../../wincc-script-reference/references/source-manual.md). To write the VBS or C body, use its [code recipes](../../wincc-script-reference/references/code-recipes.md) and `read_manual.py --member|--cfunc|--example`. Resolve that skill's actual installation path when distributed separately.

### The call chain in PowerShell COM

The executor performs these calls (names as in the manual; `$` variables are COM objects that it releases in `finally`):

```powershell
$object  = $doc.HMIObjects.Item($name)                  # verify ObjectName (via Properties.Item) and Type first
$event   = $object.Events.Item($eventType)              # 1 = mouse click ... 5 = right button up; verify EventType and EventName
$actions = $event.Actions                               # read Count and each Item($i): ScriptType, SourceCode, Prototype, Compiled
$script  = $actions.AddAction($creationEnum)            # enum read from the type library, never typed in
$script.SourceCode = $body                              # plain string, no VBA quote doubling
# read back: ScriptType, SourceCode, Compiled; compare with the approved body
```

Observed on V8.0 Upd9 ([live report](../tests/live/WinCC-V8.0-20261010-report.md)): `ResolvedCreationTypes` VBS = 1 and C = 0, event name `OnClick` for event type 1, VBS prototype `Sub OnClick(ByVal Item)`, object `Type` strings `HMIRectangle`, `HMIButton`, `HMICircle`. Treat these as installation-specific. The enum values, event index and `Type` strings must be read on the target; V8.1 is untested.

The PowerShell implementation and COM marshalling still need target-machine verification. A source citation and an offline fake are not evidence that a particular installed WinCC build accepts the call.

## Inventory before generating the batch

```powershell
$executor = '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1'
powershell.exe -NoProfile -STA -File $executor -InspectPicture -ConfirmedPictureName 'Process.pdl'
```

Inspection returns `ObjectName` as `Name` and the exact `Type` as `Type`. This mode is read-only, captures one active document, and lists only its top-level HMIObjects. It does not recursively expand groups, custom objects or nested picture windows.

For "every rectangle", choose objects by observed type and reviewed scope, not their name prefix. Clarify rounded rectangles or grouped/nested objects when they affect completeness. If Type is numeric, look up the actual installed mapping or have the operator identify the objects; do not substitute a guessed HMI class name.

`-ConfirmedPictureName` names the open picture to act on. The executor finds it through the `Documents` listing, so the picture with the input focus does not matter, and it stops before changing anything if no open picture, or more than one, has that name. This identifies the picture in the editor only (name, not folder); it does not verify the project or the file on disk, and preview fingerprints cannot distinguish two pictures with identical inspected state, so the operator still confirms the target at each invocation.

## Schema 2

| Field | Contract |
|---|---|
| `schemaVersion` | Integer `2` |
| `picture.mode`, `picture.name` | `active` and the operator-confirmed picture label |
| `operations` | Nonempty array; one entry per unique object name, case-insensitive uniqueness |
| `action` | Exactly `setEvent`; no creation/property fields |
| `name` | Existing object's exact ObjectName |
| `expectedType` | Exact nonempty string or integer observed in inventory; must match the current object's Type |
| `event` | One of the mouse events below |
| `language` | Exactly `VBS` or `C` |
| `sourceCode` | Nonempty reviewed Runtime script body (VBS or C), not host PowerShell or VBA automation code |
| `tagDependencies` | Required explicit array of unique nonempty tag names; use `[]` only after reviewing a body with no tags |
| `existingActionPolicy` | Optional `preserve` (default) or explicit `replaceSingle` |
| `expectedSourceCode` | Required string only for `replaceSingle`; exact reviewed old body (empty is allowed) |

Unknown fields and duplicate objects are rejected before connection. Do not mix event and schema 1 operations in one manifest. To edit multiple events on one object, use separately reviewed batches rather than duplicate names.

### Mouse events

| Semantic name | Documented object index / EventType |
|---|---|
| `mouseClick` | 1, `hmiEventTypeMouseClick` |
| `leftButtonDown` | 2, `hmiEventTypeMouseLButtonDown` |
| `leftButtonUp` | 3, `hmiEventTypeMouseLButtonUp` |
| `rightButtonDown` | 4, `hmiEventTypeMouseRButtonDown` |
| `rightButtonUp` | 5, `hmiEventTypeMouseRButtonUp` |

The executor selects the documented object event and verifies its returned EventType/EventName before modifying it. Missing or mismatched events fail preflight. Do not use Runtime procedure name `"OnClick"` as an unverified string collection key. Property `Events(1)` means change, not click.

For a requested **left-button single click**, confirm the installed editor's mouse-click semantics and test on the target before declaring the UX correct. Do not silently replace a click with left-button-down or left-button-up.

### Two-object example

This example assumes inventory actually returned `HMIRectangle` strings. If it returned integers or a different spelling, use those reviewed values instead. Confirm that the C example's tag is a binary tag before using SetTagBit.

```json
{
  "schemaVersion": 2,
  "picture": { "mode": "active", "name": "Process.pdl" },
  "operations": [
    {
      "action": "setEvent",
      "name": "rect_02",
      "expectedType": "HMIRectangle",
      "event": "mouseClick",
      "language": "VBS",
      "sourceCode": "Dim tag\nSet tag = HMIRuntime.Tags(\"rect_02\")\ntag.Write 1\nIf tag.LastError <> 0 Then\n    HMIRuntime.Trace \"Write rect_02 failed: \" & tag.LastError & \" \" & tag.ErrorDescription & vbCrLf\nEnd If",
      "tagDependencies": ["rect_02"],
      "existingActionPolicy": "preserve"
    },
    {
      "action": "setEvent",
      "name": "rect_03",
      "expectedType": "HMIRectangle",
      "event": "mouseClick",
      "language": "C",
      "sourceCode": "if (!SetTagBit(\"rect_03\", 1))\n{\n    printf(\"SetTagBit rect_03 failed\\r\\n\");\n}",
      "tagDependencies": ["rect_03"],
      "existingActionPolicy": "preserve"
    }
  ]
}
```

VBS source omits `Sub ... End Sub`; C source omits the function heading and outer braces but keeps nested control-flow braces. The WinCC editor supplies the prototype. VBS wrappers are rejected offline; other syntax correctness is checked by the target's Compiled property, not a speculative C/VBS parser.

The executor assigns this string as SourceCode. It does not evaluate it as PowerShell, call Runtime tags, or interpolate the body. Generate JSON with correct JSON escaping; do not reuse VBA doubled-quote rules in JSON/PowerShell (see [powershell-com-bridge.md](./powershell-com-bridge.md#source-code-strings)).

## Three distinct phases

### 1. Offline structure/body preview

```powershell
powershell.exe -NoProfile -STA -File $executor -ManifestPath '.\events.json' -ValidateOnly
powershell.exe -NoProfile -STA -File $executor -ManifestPath '.\events.json' -WhatIf
```

Neither connects to COM. They show each requested body and dependency list, not actual object support, existing state or tag verification. Invalid structure throws. `-WhatIf` also keeps inspection/preflight offline.

### 2. Read-only target preflight

The operator must first confirm the intended picture (an open picture can be activated with the executor's `-ActivatePicture`, see [SKILL.md](../SKILL.md#switching-the-active-picture)):

```powershell
powershell.exe -NoProfile -STA -File $executor -ManifestPath '.\events.json' -PreflightOnly -ConfirmedPictureName 'Process.pdl' |
    Set-Content -LiteralPath '.\event-preflight.json' -Encoding UTF8
if ($LASTEXITCODE -ne 0) { throw 'Preflight failed; inspect the report before continuing.' }
```

Preflight:

- Attaches once and captures one active document.
- Resolves C/VBS action **creation** enum names from that instance's type library through [GrafexeTypeLibrary.cs](../scripts/GrafexeTypeLibrary.cs), without creating actions. No fallback to a screenshot or guessed number.
- Reads every named object, verifies identity/type/event, and snapshots all existing actions before any mutation.
- Reports each object's planned `Create`, `Replace` or `Unchanged`, or its conflict/error.
- If any entry fails, fails the whole preflight and leaves every execution result `NotRun`.
- Reports declared tag dependencies as `NotChecked`; it does not access Tag Management or infer tags by parsing arbitrary bodies.

Only `Status = Preflighted` is eligible for approval. Show the entire report's object list, event semantics, exact bodies, dependencies, existing actions and planned changes once for batch approval. For large reports, inspect bounded sections rather than truncating the reviewed list.

The JSON contains ManifestHash, SnapshotHash and resolved creation values. Hashes detect mismatches/alterations; they are not signatures or proof of human approval. Keep the actual operator approval separate.

### 3. Approved execution

After the user reviews the report and separately verifies every listed tag's existence, type, prefix/context and write permissions:

```powershell
powershell.exe -NoProfile -STA -File $executor -ManifestPath '.\events.json' -ConfirmedPictureName 'Process.pdl' -ApprovedPreflightPath '.\event-preflight.json' -ConfirmedTagDependencies
```

For an explicitly tag-free batch, omit `-ConfirmedTagDependencies`. The switch records `OperatorAsserted`, not automatic tag verification. The caller must not fabricate confirmation merely because the JSON lists tags. If the operator explicitly wants to configure first and create/verify tags later, use `-AllowUnresolvedTagDependencies` instead. These switches are mutually exclusive and execution-only. Deferred mode records `DeferredByOperator`, does not create tags or claim Runtime readiness, and still requires approved preflight, compilation and readback. WinCC rejection remains a failure; do not bypass it. Resolve tag names, types, access and initial values before Runtime use.

Before connection, execution checks the approved report's status, manifest fingerprint, picture label and stored snapshot integrity. It then repeats the whole read-only preflight and compares current state and creation enums with the approved snapshot. A mismatch blocks all mutations.

It checks each object again immediately before its own operation, works serially, assigns/reuses only the approved action, reads back the body/language and inspects Compiled. Failure stops later operations, reports partial work and releases acquired references. No automatic retry, delete, rollback, save, close or Runtime activation occurs.

`-ValidateOnly` and `-PreflightOnly` cannot be combined. Approval/tag-confirmation flags are execution-only. All new preflight/approval flags are rejected for schema 1.

## Existing-action policy

| Current event state | `preserve` | `replaceSingle` |
|---|---|---|
| No action | Create one | Conflict; replacement never becomes creation |
| One same-language, identical compiled script | Unchanged | Unchanged only if old-source expectation also matches |
| One same-language, different/uncompiled script | Conflict | Replace only when exact old SourceCode matches expectation |
| Different language, non-script/direct connection, or multiple actions | Conflict | Conflict |

Source comparisons are case-sensitive and normalize line endings only. Whitespace, comments and capitalization are otherwise preserved; do not claim semantic equivalence.

To replace a single script, set `existingActionPolicy` to `replaceSingle` and include `expectedSourceCode` from the reviewed old body. This does not authorize changing language or deleting other behavior. A previous execution changes the snapshot; obtain a fresh preflight even for a repeat that will be Unchanged.

## Report interpretation

| Field | Meaning |
|---|---|
| `Status` | `Validated`, `NotExecuted`, `Preflighted`, `Succeeded`, `Failed` |
| `Validation` | `StructureOnly`, `ReadOnlyPreflight`, or `ApprovedPreflightAndReadback` |
| `Preflight[]` | Each name, Ready/Failed status, planned change, complete inspected snapshot and error |
| `Results[].SourceCode`, event/language/type/dependency fields | Requested reviewed operation, not proof of execution |
| `Results[].Status` | Succeeded, Failed, NotRun; later operations remain NotRun after failure |
| `Results[].Change` | Create, Replace or Unchanged |
| `Results[].MutationAttempted` | A mutating call was attempted; a throwing COM call may still have changed state |
| `Results[].EventActionCreated` | AddAction returned an action, even if source assignment later failed |
| `Results[].SourceAssigned` | The SourceCode setter completed |
| `Results[].ReadbackVerified` | Returned body and language matched; inspect Compiled separately |
| `Results[].Compiled` | Observed compilation result; not tag existence or Runtime correctness |
| `TagDependenciesVerification` | NotChecked, OperatorAsserted, DeferredByOperator or NoneDeclared; never automatic certification |
| `Saved`, `RuntimeVerified` | Always false |

`Created` remains false for event operations because no HMI object is created. A preflight/connection-level failure can have zero Failed execution results and all entries NotRun; inspect the global Error and Preflight errors rather than assuming that means success.

Runtime/preflight failures emit one JSON report followed by a terminating error. Invalid structure, missing confirmation/approval or a mismatched approved manifest can fail before connecting and before a report is emitted. Capture stdout/stderr separately; do not treat a JSON file's existence as successful preflight.

## Offline simulation tests (no WinCC required)

```powershell
powershell.exe -NoProfile -STA -File '.\wincc-engineering\tests\New-WinCCGrafexeObject.Tests.ps1'
```

The suite strips all real attach, constant-resolution and COM-release backend functions from the executor AST **before** invocation and injects fakes. Fake creation enum values deliberately differ from screenshot values. The C# helper is compiled and rejects an ordinary non-COM object; no live COM instance/type library is queried.

Coverage includes original schema 1/legacy behavior, VBS/C preview, actual-type inventory, no-mutation preflight, approved/stale/altered snapshots, tag assertion, supported mouse events, missing objects/types/events, existing-action conflicts, explicit replacement, compilation/readback failures, late state changes, resource cleanup and exactly 100 objects in one connection.

These tests validate local control flow and reporting, not the actual Graphics Designer adapter or WinCC script compiler.

## Target-machine verification

Only on an authorized test picture/copy with WinCC installed:

1. Check the installed version, actual ObjectName/Type and object event support.
2. Verify type-library enum resolution without AddAction probes.
3. Run a read-only preflight and review the complete report, including existing behavior and tag dependencies.
4. Approve a small VBS/C sample, inspect the assigned SourceCode/Prototype/ScriptType/Compiled in Graphics Designer.
5. Save (the reviewed [`-SavePicture`](./picture-save.md) step, or manually), reopen and verify persistence.
6. Test the specified mouse button/event, and independently observe tag/process values and errors in Runtime.
7. Only then expand to the reviewed full batch. Do not test by modifying production tags or activating Runtime automatically.

If the target lacks required type information, object properties or supported events, report the exact failure and installed version. Do not bypass safeguards or mark offline-simulation success as target-machine certification.
