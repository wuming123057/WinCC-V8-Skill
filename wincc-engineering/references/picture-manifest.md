# Picture Manifest and Batch Execution

Use a UTF-8 JSON file for a complete drawing-derived picture or a small set of later changes. Pass it to [the executor](../scripts/New-WinCCGrafexeObject.ps1) once. It validates the whole structure before attaching to COM, captures one document, and executes operations in array order. It does not launch one process per object.

## Schema Version 1

Schema 1 remains the creation/property-editing format. For VBS/C mouse actions on existing objects use the separate [schema 2 event manifest](./event-actions.md), not an `events` field in schema 1.

| Field | Contract |
| --- | --- |
| `schemaVersion` | Integer `1`, not a string. |
| `picture.mode` | `active` for the operator-selected picture, or `new` for one new unsaved picture. |
| `picture.name` | Required nonempty string in active mode; prohibited in new mode. It is an operator-confirmation label, not a file to open. |
| `picture.width` | Optional integer in `1..10000` pixels (`Document.Width`, manual p. 3205). Sets the picture canvas width with readback so objects placed beyond the default OS screen resolution are not clipped. |
| `picture.height` | Optional integer in `1..10000` pixels (`Document.Height`, manual p. 2862). Sets the picture canvas height with readback. |
| `operations` | JSON array of object operations (nonempty unless `picture.width` or `picture.height` is specified for a canvas-resize batch). One operation per object name, unique case-insensitively. |
| `operations[].action` | `create` or `update`. No event source, arbitrary host code, deletion, saving, or Runtime commands. |
| `operations[].name` | Nonempty, stable object name. Never rename objects merely to replay a failed batch. |
| `operations[].objectType` | Create a standard HMI object. Exactly one of this field or `activeXProgId` is required for create. |
| `operations[].activeXProgId` | Create an installed, registered ActiveX control. Not an `AddHMIObject` type. |
| `operations[].properties` | Optional JSON object mapping verified COM property `Name` keys to scalar strings, numbers, or Booleans. Null, arrays, and nested objects are not supported by this manifest version. |
| `operations[].text` | Optional string assigned using the object's direct `.Text` member. Verify support first, especially for updates; unavailable for ActiveX creation. |
| `operations[].borderColorRgb` | Optional array of exactly three integers in `0..255`, passed to the existing `System.Drawing.Color` border setter. Verify the target object's support. |

Unknown fields are rejected to catch model typos. Geometry in `properties` uses `Left`, `Top`, `Width`, and `Height`: values must be 32-bit integers, with positive width and height. This does not establish installed-version property support or all WinCC value ranges.

> [!IMPORTANT]
> **Layout & `HMIPictureWindow` Sizing Rule**: Before generating any layout picture, confirm the main picture's `width × height` with the operator and set `picture.width` and `picture.height` explicitly (otherwise `Documents.Add(1)` defaults to the OS screen resolution and clips out-of-bounds controls). Every child picture hosted in an `HMIPictureWindow` (for example `LayoutTest\NavBar.Pdl` inside `left_win`) must satisfy `child.width <= hostWindow.Width` and `child.height <= hostWindow.Height`, and all controls must stay within their picture's canvas.

For `properties.BackColor`, use an integer RGB value `R + 256*G + 65536*B` in `0..16777215` (black is `0`). The executor splits it into R, G and B and sets `System.Drawing.Color` through `[System.Drawing.Color]::FromArgb(r, g, b)` on the object's direct `BackColor` setter, because numeric assignment through `Properties.Item('BackColor').Value` can fail with a COM cast error. `BackColor`, `GlobalColorScheme`, `Left`, `Top`, `Width` and `Height` are read back after setting (direct members through `obj.<Name>.Value`, live-verified as Int32/Boolean); a mismatch stops the batch and reports the completed setters. Put `GlobalColorScheme: false` before `BackColor` when disabling global colors. Offline regressions cover black, mixed RGB, white, invalid values and readback mismatch. On 2026-10-15 (V8.0 Upd9) an operator-approved live update of 100 rectangles to black with global colors disabled passed full color and unchanged-geometry readback. The same day, 100 rectangles and 100 circles (50 x 50, step 60, 20 per row) were created in an unsaved picture and set to RGB(100,100,2) with `GlobalColorScheme = False`; all 200 objects read back as expected. **Property assignment route (stability first):** `Left`, `Top`, `Width`, `Height` and `GlobalColorScheme` are set as direct members of the object, as in the manual's VBA examples (`obj.Left = 10`). The generic route `Properties.Item('<Name>').Value` failed intermittently on the target with `InvalidCastException`, HRESULT 0x80004002 (E_NOINTERFACE), on `GlobalColorScheme` and on `Left`; it is still used for other properties. With direct members a single batch can create the objects and set every property at once: 200 objects (100 rectangles, 100 circles, `GlobalColorScheme = False`, RGB(100,100,2)) were created three times in the visible editor with 0 retries and read back 200 of 200. Each assignment is also retried a bounded number of times (five retries, pauses of 0.1, 0.25, 0.5, 1 and 2 s) on a cast error or a COM "server busy" error; every retry is reported in `Results[].Retries` with its exception type and HRESULT, and `RetryCount` totals them. Object creation is never retried. If an assignment still fails after the retries, the batch stops as before and is partial: `update` operations are idempotent, so repair with an `update` batch instead of repeating the `create`. This does not certify other installed versions or saved persistence.

An update requires active mode and at least one property, text, or color value. It cannot specify an object type or ProgID and never falls back to creation. Merge all desired changes for one object into its operation; do not create and update the same name in two entries.

## Initial Creation

Before running this example, verify the geometry keys in the installed WinCC version and activate the intended project and `Process.pdl` picture (an already open picture: the executor's `-ActivatePicture`, see [SKILL.md](../SKILL.md#switching-the-active-picture)):

```json
{
  "schemaVersion": 1,
  "picture": { "mode": "active", "name": "Process.pdl" },
  "operations": [
    {
      "action": "create",
      "name": "circleMain",
      "objectType": "HMICircle",
      "properties": { "Left": 100, "Top": 100, "Width": 250, "Height": 250 },
      "borderColorRgb": [1, 2, 3]
    },
    {
      "action": "create",
      "name": "startButton",
      "objectType": "HMIButton",
      "properties": { "Left": 400, "Top": 100, "Width": 120, "Height": 40 },
      "text": "Start"
    },
    {
      "action": "create",
      "name": "alarmView",
      "activeXProgId": "CCAxAlarmControl.AxAlarmControl.1"
    }
  ]
}
```

The alarm control is inserted only; alarm views, filters, connections, and logging are not configured. Use [object-reference.md](./object-reference.md) and the installed manual for further requirements.

For a new unsaved picture, use this target instead. The executor calls `Documents.Add(1)` once for the batch; it does not name or save the document (save it afterwards with the separate [`-SavePicture -SavePath`](./picture-save.md) step):

```json
{
  "schemaVersion": 1,
  "picture": { "mode": "new" },
  "operations": [
    { "action": "create", "name": "circleMain", "objectType": "HMICircle", "properties": { "Height": 250 } }
  ]
}
```

## Small Later Changes

Use stable names from the original plan and include only the requested changes. Existing objects and unspecified properties are retained:

```json
{
  "schemaVersion": 1,
  "picture": { "mode": "active", "name": "Process.pdl" },
  "operations": [
    { "action": "update", "name": "circleMain", "properties": { "Height": 275 } },
    { "action": "update", "name": "startButton", "text": "Run" }
  ]
}
```

## Commands

Run from this repository's root. Resolve absolute executor paths from the actual skill directory if installed elsewhere. Replace the example manifest paths with the reviewed file:

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -ManifestPath ".\picture-plan.json" -ValidateOnly
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -ManifestPath ".\picture-plan.json" -WhatIf
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -ManifestPath ".\picture-plan.json" -ConfirmedPictureName "Process.pdl"
```

`-ValidateOnly` and `-WhatIf` never attach to COM. Only structural errors are checked: object existence, installed controls, writable properties, and COM value compatibility still need target-machine verification. Use `-Confirm` to request an additional PowerShell confirmation prompt.

`-PreflightOnly`, `-ApprovedPreflightPath`, `-ConfirmedTagDependencies` and `-AllowUnresolvedTagDependencies` are reserved for schemas 2 and 3 ([event-actions.md](./event-actions.md), [dynamics-connections.md](./dynamics-connections.md)); `-AcceptUnverifiedDynamics` for schema 3 only. They do not add readback or preflight to schema 1 and are rejected there. For read-only top-level object inventory use `-InspectPicture -ConfirmedPictureName <picture>` separately.

For active mode, `-ConfirmedPictureName` must equal the manifest's picture name, and the picture must be open under that name (a saved file that is not open: `-OpenPicture`). The executor finds it through the `Documents` listing, not through the picture that has the focus (manual p. 2668), and fails before changing anything if no open picture, or more than one, has that name (`TargetConfirmation = DocumentsListing`). The match is by name only (case, folder and `.pdl` ignored); it does not verify the project or the file on disk, so the caller still confirms the target. Never supply the flag automatically just because it appears in the manifest. The legacy single-object flags carry no picture name and still act on the active picture.

For new mode, omit `-ConfirmedPictureName`; the manifest selects new-picture creation. Batch mode rejects legacy geometry/property flags and `-NewPicture` instead of silently ignoring them.

`-ManifestJson` is also available for in-session invocation in Windows PowerShell STA. Prefer files when crossing shell boundaries to avoid JSON quoting errors:

```powershell
$executor = (Resolve-Path '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1').Path
$json = Get-Content -LiteralPath '.\picture-plan.json' -Raw -Encoding UTF8
& $executor -ManifestJson $json -ValidateOnly
& $executor -ManifestJson $json -ConfirmedPictureName 'Process.pdl'
```

## Results and Failure Handling

Batch mode writes one JSON report to the success/output stream. Invalid JSON/schema or missing picture confirmation throws before connecting. Runtime connection, document, or object failures produce a failed report followed by a terminating error; `powershell.exe -File` therefore exits nonzero. Capture stdout and stderr separately when integrating an external caller.

| Report field | Meaning |
| --- | --- |
| `SchemaVersion` | `1` for the format documented here; `2` is documented separately. |
| `Status` | `Validated`, `NotExecuted`, `Succeeded`, or `Failed`. Success describes in-memory operations, not a saved or Runtime-ready picture. |
| `Validation` | `StructureOnly`; no claim that all installed-version APIs were validated. |
| `PictureMode`, `PictureName`, `TargetConfirmation` | Requested target and manual confirmation mode, not automatically verified COM identity. |
| `Connected` | The application attachment returned successfully during this run; it is not a persistent connection after the script exits. |
| `NewPictureCreated` | One new unsaved picture was returned by `Documents.Add(1)`. |
| `Saved` | Always false in batch modes: a manifest batch never saves. Saving is the separate [`-SavePicture`](./picture-save.md) step, which has its own report. |
| `NeedsReview` | The picture or partial changes should be inspected by the operator. |
| `Succeeded`, `Failed`, `NotRun` | Counts of per-object statuses. A connection-level failure can have zero failed objects and all objects not run. |
| `Results[].Action`, `Name`, `Kind` | Which object and operation the result belongs to. `Kind` is empty for updates because no type is inferred. |
| `Results[].Status` | `Succeeded`, `Failed`, or `NotRun`. Execution stops at the first failed object; later entries remain `NotRun`. |
| `Results[].Created` | Whether the create call returned an object, even if a later setter failed. |
| `Results[].AppliedProperties` | Names of setters that completed before any error; a failing setter itself may still have changed state. |
| `Results[].Error`, `Error` | Per-object and batch error messages. |

There is no transaction, automatic rollback, upsert, overwrite, or retry. A create operation always calls the native add method; existing-name behavior is determined by WinCC, not an idempotency guarantee. Check for existing names in Graphics Designer before execution. After failure, inspect which objects actually exist and which values were applied, then prepare a small update or the still-missing create operations. Do not replay the complete original create manifest.

The executor releases property, object, collection, document, and application references in cleanup. A batch never closes the editor, terminates Grafexe, or persists the picture. After reviewing the result, save with the separate [`-SavePicture`](./picture-save.md) step or in the UI. Unless the user gives another path, save the picture under `<project directory>\GraCS`; the saving rules are in the [session workflow](../../wincc-operations/references/project-session-workflow.md#saving-rules).
