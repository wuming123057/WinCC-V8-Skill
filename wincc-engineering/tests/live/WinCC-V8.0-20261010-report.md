# WinCC Graphics Designer Live Test Report

Date: 2026-10-10. Scope: test the current skill without fixing its implementation.

## Environment and authorization

- Installed WinCC: V8.0 Upd9; Grafexe.exe and WinCCExplorer.exe file version `0800, 0009, 0107, 0001`.
- Installation: `C:\Program Files (x86)\Siemens\WinCC`.
- Windows version: `10.0.19044.0`.
- Windows PowerShell: `5.1.19041.7725`, Desktop, 64-bit, STA.
- Operator-confirmed test project: `C:\Project\Test001\Test001.mcp`.
- Operator approved creating a new unsaved picture, the specific object batch, and read-only diagnostics. Event writes require successful preflight and separate approval.
- First creation changed the editor title from `NewPdl30` to `NewPdl31`; the operator confirmed the new picture and rectangle.
- Last observed title: `NewPdl31.PDL`. The executor never saved; a possible manual save and persistence were not verified.
- Grafexe remained running and responsive. No Runtime activation, tag access, automatic save, close, deletion, rollback, or process termination was performed.

## Result matrix

| Check | Observed result | Evidence level |
| --- | --- | --- |
| Existing offline regression suite | PASS, including simulated 100-object batch; no WinCC calls | Offline only |
| Schema 1 and schema 2 manifest validation | `Validated`, `Connected=false` | Offline only |
| COM attachment to running Graphics Designer | Succeeded with original executor | Target-tested |
| `Documents.Add(1)` and first rectangle creation | `Succeeded`, `Connected=true`, `NewPictureCreated=true` | Target-tested, in memory |
| Existing-object lookup and `-ListProperties` | Succeeded for `skill_live_rect_vbs` | Target-tested |
| Geometry update and three additional object creations | All four operations succeeded | Target-tested, in memory |
| Geometry, button text, circle border-color readback | Matched requested values | Target-tested, in memory |
| Installed action-creation enum resolution | VBS=1, C=0, no lookup error | Target-tested, this installation only |
| `-InspectPicture` | Failed, exit 1: `An HMI object did not return its ObjectName.` | Target-tested failure |
| Schema 2 `-PreflightOnly` | Both rectangles failed at identity reading; `NotRun=2`, `MutationAttempted=false`, exit 1 | Target-tested failure |
| VBS/C action creation, assignment and compilation | Not reached because preflight failed | Unverified |
| Saved persistence, mouse semantics, Runtime execution | Not performed | Unverified |

### Property readback

| Object | Actual Type | Left | Top | Width | Height | Additional readback |
| --- | --- | --- | --- | --- | --- | --- |
| `skill_live_rect_vbs` | `HMIRectangle` | 40 | 40 | 160 | 80 | Name matched |
| `skill_live_rect_c` | `HMIRectangle` | 260 | 40 | 160 | 80 | Name matched |
| `skill_live_button` | `HMIButton` | 40 | 160 | 160 | 40 | `Text.Value = "Live test"` |
| `skill_live_circle` | `HMICircle` | 260 | 160 | 80 | 80 | `BorderColor.Value = 5276180`, equivalent to RGB `[20,130,80]` |

Direct `Text` and `BorderColor` getters can return COM property objects, while their setters worked in this installation. Do not infer getter types from setter success.

## Findings to discuss

### F1: Blocking object-name return-type mismatch

Owner: [Get-WinCCObjectIdentity](../../scripts/New-WinCCGrafexeObject.ps1#L353).

- The implementation assigns `$HmiObject.ObjectName` and requires a string.
- Live read-only diagnostics returned `System.__ComObject` for the direct `ObjectName` getter on the test objects.
- `Properties.Item("ObjectName").Value` returned each correct name as `System.String`.
- This single root cause blocks both inventory and event preflight; these are not two independent defects.
- The acquired property COM reference is not explicitly released in this identity function when its string check fails.
- Proposed direction: use the verified property/value boundary for names, validate the scalar value, and release acquired property references in `finally`. Keep exact identity checks and preflight safeguards.
- Verify against the original manual and the installed V8.0 help before treating the proposed change as a universal version contract.

### F2: Offline fake misses the live property shape

Owner: [New-FakeHmiObject](../New-WinCCGrafexeObject.Tests.ps1#L125).

- The fake sets `ObjectName = $Name` as a scalar string. It therefore passes identity checks that fail with the real COM object.
- Its property collection does not model the observed `ObjectName` property/value boundary.
- Proposed direction: model property-object getters and value access faithfully; add a focused regression for identity reading and reference cleanup. Preserve the suite's isolation from live COM.
- This is a coverage gap, not an additional independently reproduced production failure.

### F3: Failure diagnostics omit the discriminating evidence

- `An HMI object did not return its ObjectName.` does not include the requested name/index or actual returned CLR/COM type.
- The two failures required a separate approved read-only diagnostic to identify the mismatch.
- Proposed direction: include the operation/object index, member name, returned type, and installed-version context; retain the original exception/HRESULT when available.
- For pure preflight failure, distinguish read-only failure from partial mutation warnings. The observed report correctly kept all operations `NotRun` and `MutationAttempted=false`.
- This is a diagnostic improvement, not proof of a second COM defect.

## Constraints and follow-up gates

- The skill references WinCC V8.1; this session tested only V8.0 Upd9. Do not declare general V8.0/V8.1 compatibility from these results.
- Original-PDF lookup was attempted but `uv` was unavailable. No `uv`, `python`, `py`, or `pdftotext` command was found in this shell. No dependency was installed; this is a reference-tool environment limitation, not an executor failure.
- ActiveX insertion, all standard object types, grouped/nested objects, 32-bit PowerShell, duplicate-name behavior, and a real 100-object batch were not tested.
- No event actions were written. The planned tag-free bodies were VBS trace output and C `printf`; syntax and compilation are still unverified on the target.
- Discuss F1/F2 first, then implement only the agreed changes, rerun offline regressions, and repeat original inventory and read-only event preflight.
- Only after a successful full preflight and operator approval should a small VBS/C action batch run. Verify source/prototype/language/compilation, operator saving, reopening, and authorized Runtime behavior as separate stages.
- Before any future invocation, manually confirm the currently active project/picture again; do not reuse `NewPdl31` blindly after a rename or save.

## Reproduction artifacts

- [First object creation manifest](WinCC-V8.0-20261010-create.json): creates a new unsaved picture. Do not replay merely to inspect results.
- [Property batch manifest](WinCC-V8.0-20261010-properties.json): contains already-completed creates. Do not replay the whole batch.
- [Tag-free event manifest](WinCC-V8.0-20261010-events.json): structure-valid, live preflight failed; it is not approved for execution.
- [Read-only diagnostic](Read-WinCCLiveObject.ps1): loads the original executor's attach/release functions by AST, reads member/value types and installed enum constants, and never writes configuration.

Recorded failing command shapes, with the operator-confirmed target at the time:

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -InspectPicture -ConfirmedPictureName "NewPdl31"
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -ManifestPath ".\wincc-engineering\tests\live\WinCC-V8.0-20261010-events.json" -PreflightOnly -ConfirmedPictureName "NewPdl31"
```

The executor, C# helper, existing offline tests, skill instructions, and reference files were not modified during this test session. Only test manifests, the approved read-only diagnostic, and this report were added under `tests/live`.