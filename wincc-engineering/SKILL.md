---
name: wincc-engineering
description: "WinCC 画面批量创建/修改、对象检查、VBS/C 鼠标事件、属性动态（变量连接/脚本+触发器）和直接连接组态（通过 PowerShell COM 驱动 Graphics Designer）；支持预览、预检及冲突处理；手册 VBA 示例的 PowerShell COM 对照；通过 HMIGenObjects.HMIGO 批量创建变量及读取已有变量。"
argument-hint: "[picture plan, object analysis, dynamics, events, or tag creation/query]"
metadata:
  author: XUANJI
  version: "1.5.0"
---

# WinCC Engineering

**Author**: XUANJI | **Version**: 1.5.0 ([Release history](./CHANGELOG.md))

Use for **configuration-time** picture editing and analysis through Graphics Designer COM (`Grafexe.Application`), and separate tag creation/query through `HMIGenObjects.HMIGO`. The members are those of the object model that the Siemens manual documents as VBA; no VBA macro is generated or run. The executor may configure VBS/C bodies for later Runtime execution; it never executes those bodies, writes Runtime tags, or activates Runtime. Use structured plans and the bundled scripts, not ad-hoc generated COM code, a remote service, or MCP.

Key runtime contracts: target pictures are resolved by full `GraCS`-relative name through `Documents` (never by focus); no hidden `Grafexe` instance is auto-started; batches never save (use `-SavePicture`); `Left`/`Top`/`Width`/`Height`/`GlobalColorScheme` use direct-member writes with readback, and `BackColor` uses `[System.Drawing.Color]::FromArgb`. See [CHANGELOG.md](./CHANGELOG.md) for version-by-version evidence notes.

## Choose the Operation

| Request | Surface |
|---|---|
| Create pictures/objects, insert ActiveX, edit properties/text/color | Existing schema 1 manifest or legacy flags |
| Identify existing objects before a "for every rectangle" task | Read-only `-InspectPicture`, actual ObjectName and Type |
| Analyze an active picture's object geometry, colors and COM value types; verify edits | Inventory with `-InspectPicture`, then batch read with [Read-WinCCLiveObject.ps1](./scripts/Read-WinCCLiveObject.ps1) |
| List the open pictures, make an open picture the active one, or open a saved picture file (before inspecting, editing or saving it) | Executor `-ListPictures` / `-ActivatePicture <name>` / `-OpenPicture <absolute .pdl path>`; see [Switching the active picture](#switching-the-active-picture) |
| Create variables or read existing variable definitions | [New-WinCCTagBatch.ps1](./scripts/New-WinCCTagBatch.ps1), separate from Graphics Designer: [hmigo-tag-batch.md](./references/hmigo-tag-batch.md). Before live access, require `CCConfigStudio.exe` or `CCConfigStudio_x64.exe`; otherwise ask the user to open Tag Management. Default ProgID: `HMIGenObjects.HMIGO`. `-ListTags` reads existing definitions without creation. |
| Bind VBS or C to an existing object's mouse event | Schema 2 event manifest, reviewed preflight required |
| Save an open picture in place or to a `GraCS`-relative path | Separate `-SavePicture` step, never part of a batch: [picture-save.md](./references/picture-save.md). Requires `-ConfirmSave` (`-AcceptUnverifiedSave` retained as a backward-compatible alias) |
| Configure a new property dynamic (tag or VBS/C script with a cyclic trigger) or a direct connection | Schema 3 manifest, reviewed preflight and `-AcceptUnverifiedDynamics` ([dynamics-connections.md](./references/dynamics-connections.md)) |
| Tag-trigger scripts, dynamic dialog, animations, changing or deleting existing dynamics | Not supported by the Graphics Designer executor; report the boundary, then use the [unsupported-request path](#when-the-executor-does-not-support-a-request). |
| Anything in another WinCC application: Machine Management, Menu and Toolbar, Text and Graphics Lists, Alarm Logging, Tag Logging, Text Library, Horn (`HornEditor`), User Administrator, User Archive, REST Connector, Audit, Picture Tree | **Reserved, not automated.** Tell the user plainly before doing anything (wording and the application list in the [session workflow](../wincc-operations/references/project-session-workflow.md#2-create-or-modify-content-one-application-at-a-time)); the user makes the change in the editor. Launching it is `wincc-operations`' job. |

Read [picture-manifest.md](./references/picture-manifest.md) for schema 1, [event-actions.md](./references/event-actions.md) for schema 2, [dynamics-connections.md](./references/dynamics-connections.md) for schema 3, and [object-reference.md](./references/object-reference.md) for API evidence and object/control types. For the manual's VBA examples read [powershell-com-bridge.md](./references/powershell-com-bridge.md). Use `wincc-script-reference` for the VBS/C body and precise contracts (it needs only uv, not Python: see its [prerequisite section](../wincc-script-reference/references/source-manual.md#prerequisite-uv-no-python-install-needed)); look a member, enum or example up there before probing the live editor. When available as a sibling, its lookups (`read_manual.py --vba`, `--vba-object`, `--type`, `--example`, `--member`, `--cfunc`, `--hmigo`) and [VBA event contracts](../wincc-script-reference/references/vba-event-actions.md) answer member, signature and example questions.

## Session Setup and Shared Conventions

For the three skills as a whole (which one to use, the standard flow, rules that apply everywhere) start with [wincc-overview](../wincc-overview/SKILL.md). Opening the project, verifying it, launching Graphics Designer or Tag Management, activating or deactivating Runtime, and closing editors and the project afterwards belong to the sibling `wincc-operations` skill, not to the scripts here. The four stages (open, create or modify, run optionally, close), the meaning of `-ConfirmedProject` and `-ConfirmedPictureName`, the acknowledgement switches, and the points not yet observed are in its [project-session-workflow.md](../wincc-operations/references/project-session-workflow.md). In short: use one `-ConfirmedProject` string (the `.mcp` path as `CCStartStop` reports it) in every command and in the tag manifest's `project`; `New-WinCCTagBatch.ps1` only asserts it and cannot see which project Configuration Studio holds. Closing `Grafexe` is the operator's job; this skill saves a picture only through the separate `-SavePicture` step and never closes or kills an editor.

## When the Executor Does Not Support a Request

1. Say plainly which operation is outside the fixed executor (see the table above). Do not invent manifest fields, probe a live picture with `AddAction` or `CreateDynamic`, or run generated COM code on the operator's picture.
2. Find the manual's example with the sibling skill: its [grafexe bridge](../wincc-script-reference/references/grafexe-bridge.md) maps each gap to an example ID, page and objects; `read_manual.py --example <name>` and `--vba <name>` give more.
3. Translate it with [powershell-com-bridge.md](./references/powershell-com-bridge.md), which also lists what is established (target-tested on V8.0 Upd9, executor, unverified) and gives unexecuted PowerShell drafts for the remaining cases.
4. Hand back a draft marked unexecuted, with the verification steps: installed version and type library, enum names resolved on the target, tag existence, backup, readback, `Compiled`, operator save, Runtime test. Extending the executor is a separate, reviewed change with offline tests first.

## Execution Model

Drawing analysis -> complete JSON manifest -> offline validation -> user review -> one PowerShell process -> attach once -> operate serially on one captured picture -> release COM references -> user reviews and saves.

For event batches: object inventory -> explicit object/event/body/tag plan -> offline validation -> one read-only preflight -> user reviews the complete report -> one execution with the approved report -> fresh whole-batch and per-object checks -> source readback and compilation status -> operator saves and tests Runtime.

Each inspection, preflight or execution is one separate, bounded invocation with one attachment. Do not keep a COM connection across invocations, start one process per object, or parallelize edits.

For later changes, submit only the named objects and properties that need updating. Do not recreate the whole picture or keep a connection alive between tasks. Release references without closing Graphics Designer.

## Workflow

1. Identify the intended WinCC project, active picture or explicitly requested new unsaved picture, installed version, and backup. Resolve ambiguity before editing. Never silently modify another active picture.
2. Analyze the drawing with the user first. **Before generating any layout or new picture**, confirm the main picture's target canvas **width and height** (`picture.width`, `picture.height`) with the operator rather than relying on the OS default resolution. For any sub-picture hosted inside an `HMIPictureWindow` (for example `LayoutTest\NavBar.Pdl` inside `left_win`), its `width` and `height` must be **less than or equal to** its host `HMIPictureWindow`'s `Width` and `Height` (`child.width <= hostWindow.Width`, `child.height <= hostWindow.Height`), and every object must stay within its picture canvas (`Left + Width <= picture.width`, `Top + Height <= picture.height`). Produce the complete plan with stable, unique object names, verified types, coordinates, dimensions, labels, and properties. Do not guess tag bindings, alarms, dynamics, layers, or undocumented members; look members and object names up with `wincc-script-reference` (`--vba`, `--vba-object`, `--type`) rather than from memory.
3. Choose the manifest version from the table above. For existing-object event tasks, inspect the actual inventory and confirm top-level versus grouped/nested scope. Do not equate `rect_*` names with all rectangles or guess integer Type mappings.
4. Write a UTF-8 manifest, show its target and full operation/body summary, and run `-ValidateOnly`. This checks structure without COM; it does not prove installed controls, writable properties, valid WinCC syntax or tag existence.
5. For schema 2 and 3, run `-PreflightOnly` on the operator-confirmed picture. Read the entire batch report, including current actions or dynamics, planned outcomes, exact bodies and declared tags. Obtain approval of that report. Picture configuration and tag creation are separate tasks: for picture-editing requests, preserve the requested tag names but do not require tag existence, query Tag Management, or ask the operator to create tags first. Use deferred dependencies by default for configuration-only work. Check tag existence, types and access only when Runtime readiness or tag validation is requested. Nothing may be created during discovery.
6. Obtain approval for the execution command. The operator must check the project and name the open picture with `-ConfirmedPictureName` (it must equal the manifest's `picture.name`); the executor finds that picture among the open pictures and stops if none, or two, match. Schemas 2 and 3 also require `-ApprovedPreflightPath`. When tags are declared in configuration-only work, include `-AllowUnresolvedTagDependencies` in the reviewed execution command without a separate tag-existence confirmation. Use `-ConfirmedTagDependencies` only if the operator actually verified the tags. Never combine these switches or fabricate confirmation. Deferred mode reports `TagDependenciesVerification = "DeferredByOperator"`; it does not create tags or certify Runtime readiness. Schema 3 additionally requires `-AcceptUnverifiedDynamics` until a live report exists. Run the bundled [scripts/New-WinCCGrafexeObject.ps1](./scripts/New-WinCCGrafexeObject.ps1) once for the whole execution using `powershell.exe -NoProfile -STA`. It requires the editor already running and never opens an existing picture file.
7. Read the JSON result. On failure, stop: report the failed object/property, completed setters, and `NotRun` operations. Inspect partial changes before preparing a correction; never blindly replay a create batch. On success, review the result, then save the picture with the separate reviewed `-SavePicture` step ([picture-save.md](./references/picture-save.md)): to the path the user gave, otherwise under `<project directory>\GraCS` (saving rules in the [session workflow](../wincc-operations/references/project-session-workflow.md#saving-rules)). The operator may also save in the UI. Never overwrite an existing picture file without explicit confirmation. `Saved` in a batch report stays false; it becomes true only in the `-SavePicture` report after the file on disk is verified.

## Commands

These examples use the current repository layout. When the package is installed elsewhere, resolve the executor relative to the loaded skill directory; do not assume a `.github/skills` path.

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -ManifestPath ".\picture-plan.json" -ValidateOnly
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" -ManifestPath ".\picture-plan.json" -ConfirmedPictureName "Process.pdl"
```

Use `-WhatIf` instead of execution for an additional structure-only preview. A manifest with `picture.mode = "new"` creates one unsaved picture and does not use `-ConfirmedPictureName` or the legacy `-NewPicture` switch.

Event inventory, preflight and approved execution commands are in [event-actions.md](./references/event-actions.md); schema 3 commands are in [dynamics-connections.md](./references/dynamics-connections.md). `-PreflightOnly` applies to schemas 2 and 3; schema 1 behavior is unchanged. Before producing a mouse-click action, distinguish click, left/right button-down and button-up; do not substitute one trigger for another.

### Picture names and folders

From WinCC V8 the same picture name may exist in several folders under `<project>\GraCS`. Every picture parameter (`-ConfirmedPictureName`, `picture.name`, `-ActivatePicture`, `Read-WinCCLiveObject.ps1`) matches the **whole `GraCS`-relative path** (`folder\Name.Pdl`), ignoring case, `/` vs `\`, and `.pdl`:

| Request | Matches |
|---|---|
| `Electronics\Framework\Start.Pdl` | Exactly that picture |
| `Start.Pdl` (no folder) | Only a picture directly in `GraCS`, or an unsaved one; **never** `Electronics\Start.Pdl` |
| `Framework\Start.Pdl` (partial folder) | Nothing: must start at `GraCS` |
| Full path | Only `-OpenPicture` accepts one; `-ActivatePicture` refuses it |

Zero or multiple matches fail closed and list open pictures. Full rules and live evidence: [picture-switching-and-names.md](./references/picture-switching-and-names.md).

### Switching the active picture

Named modes (`-ManifestPath`, `-InspectPicture`, `-SavePicture`, `Read-WinCCLiveObject.ps1`) resolve pictures via `Documents`, so focus does not matter. Use these read-only switching modes when bringing a picture to the front or opening a saved `.pdl`:

| Situation | Parameter | How |
|---|---|---|
| Open picture (saved or unsaved) | `-ActivatePicture <name>` | Saved: `Documents.Open` by file path; unsaved: `WM_MDIACTIVATE` |
| Saved `.pdl` file, open or not | `-OpenPicture <absolute path>` | `Application.Documents.Open(path, hmiOpenDocumentTypeVisible)` |
| List open pictures | `-ListPictures` | Reads `Documents` (`Name`, `Path`, `Active`), not stale window titles |

```powershell
$executor = ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1"
powershell.exe -NoProfile -STA -File $executor -ListPictures
powershell.exe -NoProfile -STA -File $executor -ActivatePicture NewPdl36
powershell.exe -NoProfile -STA -File $executor -OpenPicture "C:\Project\Test001\GraCS\NewPdl38.pdl"
```

Details, error contracts, and V8.0 Upd9 live evidence: [picture-switching-and-names.md](./references/picture-switching-and-names.md).

### Read-only picture analysis

For whole-project structure see [wincc-analysis](../wincc-analysis/SKILL.md). To read named objects and canvas dimensions (`PictureWidth`, `PictureHeight`) of one open picture, first run `-InspectPicture -ConfirmedPictureName <name>` and pass actual object names to [Read-WinCCLiveObject.ps1](./scripts/Read-WinCCLiveObject.ps1) in one STA call:

```powershell
$names = @('rect_001', 'circle_001')
& '.\wincc-engineering\scripts\Read-WinCCLiveObject.ps1' `
    -ConfirmedPictureName 'Process.pdl' -ObjectNames $names
```

Returns `PictureWidth`, `PictureHeight`, direct-member types, `ObjectName`, geometry, colors, `Text`, `HMIPictureWindow` properties (`PictureName`, `Caption`, `CaptionText`, `AdaptPicture`, `AdaptSize`, `ScrollBars`, `Visible`), and installed action-creation constants. Does not inspect event bodies/dynamics or mutate pictures. Its old `tests/live` path remains a forwarding compatibility entry.

### Saving a picture

Use after a batch (or for a new unsaved picture) in Windows PowerShell STA, as its own invocation. Preflight first, review the report, then save. Details, rules, the observations from the target and what is still open: [picture-save.md](./references/picture-save.md). **Saving takes no path**: name the picture the way the editor does, `folder\Name.Pdl` relative to `GraCS` (see [Picture names and folders](#picture-names-and-folders)). The executor completes it with the project's GraCS folder, which it reads from the editor (`Application.ApplicationDataPath`, observed to return the local folder `C:\Project\ElectronicsDemoHDNew\GraCS\`), so neither the UNC/local-share problem (`SaveAs` through a UNC path returned E_FAIL) nor `Get-WinCCProjectPaths.ps1` is involved.

```powershell
$executor = ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1"
# a picture that already has a file: saved in place under its own name (no -SavePath)
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "Electronics\Framework\Start.Pdl" -PreflightOnly
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "Electronics\Framework\Start.Pdl" -ConfirmSave
# a new, unsaved picture: give it its name relative to GraCS (the folder must exist, or add -CreateFolder)
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "NewPdl41" -SavePath "Electronics\Framework\MyPicture.Pdl" -PreflightOnly
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "NewPdl41" -SavePath "Electronics\Framework\MyPicture.Pdl" -ConfirmSave
# a new folder below GraCS: -CreateFolder creates the missing folder(s) (NewGR here), never GraCS itself
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "NewPdl2" -SavePath "NewGR\NewPdl2.Pdl" -CreateFolder -PreflightOnly
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "NewPdl2" -SavePath "NewGR\NewPdl2.Pdl" -CreateFolder -ConfirmSave
```

`-ConfirmedPictureName` is the **open picture to save** (check its name with `-ListPictures`). Without `-SavePath` a picture that already has a file is saved in place; with `-SavePath` (a name relative to GraCS: no drive, no leading backslash, no `..`, no wildcards, `.Pdl` extension) it is saved under that name. An absolute drive or UNC path is still accepted, but it is not needed. The folder of the target must already exist unless `-CreateFolder` is given (relative `-SavePath` only; it creates just the missing folders below GraCS, the preflight creates nothing and reports `FolderMissing`, the save reports `FolderCreated`). An existing target needs `-AllowOverwrite` after the operator confirms replacing it. If a report says `Failed` with `FileFoundAfterError = true`, WinCC wrote the file but returned an error: have the operator verify the picture. WinCC also writes a companion `<name>.json` and, on re-saving, a `<name>.sav` backup next to the picture; these are WinCC's own files. After a `SaveAs` the editor window title can stay stale, so check names with `-ListPictures`, not the title. Live-tested 2026-10-15 and 2026-11-29: new pictures saved into a new subfolder (`NewGR`, `LayoutTest`) and in-place saves succeeded. Execution requires `-ConfirmSave` (legacy alias `-AcceptUnverifiedSave` remains accepted).

### Tag creation and reading

Use [New-WinCCTagBatch.ps1](./scripts/New-WinCCTagBatch.ps1) in Windows PowerShell STA. Paths below are relative to this repository root:

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCTagBatch.ps1" -ListTags -ConfirmedProject "DemoProject" -Filter "rect_*"
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCTagBatch.ps1" -ManifestPath ".\tags.json"
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCTagBatch.ps1" -ManifestPath ".\tags.json" -PreflightOnly
powershell.exe -NoProfile -STA -File ".\wincc-engineering\scripts\New-WinCCTagBatch.ps1" -ManifestPath ".\tags.json" -Execute -ConfirmedProject "DemoProject" -AcceptUnverifiedHmigo
```

Review the manifest, preflight result and execution command before creation. Keep the process prerequisite, project confirmation, conflict rejection, target enum resolution and readback. This is a supported entry point, but not yet live-verified; `-AcceptUnverifiedHmigo` acknowledges that limitation. Do not automatically run it to test installation. See the [tag reference](./references/hmigo-tag-batch.md) for the manifest and evidence limits.

## Boundaries and Verification

- No automatic save, close, deletion, Runtime activation, process killing, rollback, or retry. Batches never save; saving a picture is only the separate, reviewed `-SavePicture` step. Never run unreviewed automation against production.
- Object creation is not tag binding, alarm/trend configuration, or finished Runtime behavior. Event source assignment is not tag creation or proof of Runtime behavior. Reject unsupported requirements rather than silently dropping them.
- Action creation enums come from the attached instance's type library through [GrafexeTypeLibrary.cs](./scripts/GrafexeTypeLibrary.cs); VBA constants do not exist in PowerShell and screenshot numbers are never used. Schema 3 resolves every enum it needs (creation types, cycle, trigger, link types) the same way and fails the preflight if one is missing. If resolution fails, stop; never probe AddAction or CreateDynamic on the live picture. The same helper reads any other enum constant by name read-only, see [powershell-com-bridge.md](./references/powershell-com-bridge.md#reading-enumerations-from-the-type-library).
- Schema 2 preserves existing actions by default. It skips an identical compiled single script, rejects other existing behavior, and replaces a single same-language script only with explicit `replaceSingle` and matching reviewed old source. No automatic delete or append. Schema 3 is stricter: it only adds to a property with no dynamic and an event with no actions, and never replaces, deletes or appends.
- A changed manifest, current snapshot or enum mapping invalidates an approved preview. Stop and request a fresh review; do not silently regenerate approval.
- In-memory source readback and `Compiled=True` do not prove tag existence, saving, correct button semantics, or PLC writing. Tags are operator-verified or explicitly deferred; the executor does not parse arbitrary bodies to discover dependencies. Before Runtime use, create missing tags and verify names, types, access and intended initial values. Deferred mode never bypasses compilation, readback or WinCC errors: if WinCC rejects a missing tag, stop and report partial changes instead of silently substituting another binding.
- COM can block during editor shutdown. Ask the user to inspect the editor; do not force-terminate Grafexe or use a zero window handle as proof that killing it is safe.
- Releasing references does not close the editor or undo changes. The executor captures one document for the whole batch and stops on the first object failure.
- Never test the skill against a live project merely for validation. On a machine without WinCC, use the offline suites only: the executor suite removes the three real COM attach/type-library/release functions by AST before invoking the executor, then substitutes in-memory fakes. It checks schema 1 behavior, VBS/C event plans, schema 3 dynamics and direct connections, snapshot approval, conflicts, readback, failures, resource cleanup and a 100-object batch. The second suite replaces the HMIGO script's live backends and checks process prerequisites, existing-tag reads and creation logic. This is logic validation, not actual WinCC compatibility or Runtime certification.

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-engineering\tests\New-WinCCGrafexeObject.Tests.ps1"
powershell.exe -NoProfile -STA -File ".\wincc-engineering\tests\New-WinCCTagBatch.Tests.ps1"
powershell.exe -NoProfile -STA -File ".\wincc-engineering\tests\New-WinCCGrafexeObject.PictureSwitch.Tests.ps1"
```

No Python, Node.js or WinCC installation is needed for this offline suite. Target-machine checks are listed separately in [event-actions.md](./references/event-actions.md#target-machine-verification).
