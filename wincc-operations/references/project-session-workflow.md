# Project Session Workflow and Shared Conventions

How `wincc-operations`, `wincc-engineering` and `wincc-script-reference` work together in one WinCC V8 session. This file is the single source for the cross-skill workflow and for the meaning of `-ConfirmedProject`; the other skills link here instead of repeating it.

Evidence labels used below: **target-tested** (observed on the operator's target), **manual-confirmed** (Siemens manual), **offline-tested** (fake-backed suite only), **unverified**.

## Roles

| Skill | Owns | Does not |
|---|---|---|
| `wincc-operations` | Opening, activating, deactivating and closing the project (`CCStartStop`), checking which project is open, launching and closing editors | Edit pictures, tags or scripts |
| `wincc-engineering` | Content changes through COM: pictures and objects, events, dynamics, direct connections (Graphics Designer), tags (`HMIGO`), read-only analysis; switching, opening and saving a picture as separate reviewed steps | Open, activate or close projects, launch or close editors, close pictures, save as part of a batch |
| `wincc-script-reference` | Lookup of VBS, C and VBA APIs and manual examples, code generation | Run anything against WinCC |
| `wincc-analysis` | Read-only analysis of the project's structure: start picture, picture inventory, later navigation and layout (see its tiers) | Change anything; its deeper tiers will read pictures through `wincc-engineering` |

## What Needs What

| Needs | Work |
|---|---|
| Nothing from WinCC: no installation, no open project | `wincc-script-reference` lookups and code drafting; writing a manifest and running engineering's `-ValidateOnly` or `-WhatIf` (no COM); the offline test suites |
| A WinCC installation | `wincc-operations` (registry, `CCStartStop`) |
| An open project and the editor running | Every COM mode of `wincc-engineering` |

## Workflow

```text
any time       lookup and drafting                 wincc-script-reference (no WinCC needed)
1. open        Info -> Open                        operations
2. create /    launch editor -> [operator opens    operations, operator, engineering
   modify      picture] -> inspect -> validate ->
               preflight -> review -> execute ->
               read back -> save per application   (pictures and tags automated;
                                                    other applications reserved)
3. run         Activate -> [operator tests] ->     operations, operator   (optional)
   (optional)  Deactivate
4. close       close editors -> Close project      operations, operator
```

Stage 3 is not part of every task. A task that only creates or edits content ends after stage 2 and goes to stage 4.

### Any time: look up and draft

Use `wincc-script-reference` before, during or without a WinCC session to find APIs and manual examples, choose the language (Runtime VBS, Runtime C or configuration-time VBA) and draft script bodies and manifests. Its lookups read local tables, never WinCC. A drafted manifest can be checked with engineering's `-ValidateOnly` without COM. Nothing from this stage touches a project.

### 1. Open the project

Check what is open first, so nothing is opened over another project. The `Info` report also shows whether Runtime is active (`Runtime active: no` was observed on the target):

```powershell
$project = 'D:\Siemens\WinCC Projects\Demo\Demo.mcp'
& '.\wincc-operations\scripts\Invoke-WinCCProjectCommand.ps1' -Action Info -LogPath "$env:TEMP\wincc-info.txt"
& '.\wincc-operations\scripts\Invoke-WinCCProjectCommand.ps1' -Action Open -ProjectPath $project
```

`CCStartStop /o` is unsupported on a client without its own project (manual-confirmed). Do not open a second project while another is open without the operator's decision.

### 2. Create or modify content, one application at a time

Content lives in the WinCC application that owns it. For each application: launch it with operations, change content with the matching engineering entry point where one exists, then apply that application's saving rule. Today only **pictures** and **tags** are automated; the other applications are reserved.

| Application | `-Application` ID | Automated by | Saving |
|---|---|---|---|
| 画面 (Graphics Designer) | `Grafexe` | **`wincc-engineering`**: schemas 1, 2 and 3, `-InspectPicture`, `Read-WinCCLiveObject.ps1`, `-ListPictures` / `-ActivatePicture` / `-OpenPicture` (activate an open picture, or open a saved one) | The picture file: [saving rules](#saving-rules) |
| 变量管理 (Tag Management) | `TagManagement` | **`wincc-engineering`**: `New-WinCCTagBatch.ps1` (create, `-ListTags`) | No save |
| 计算机和系统管理 | `MachineManagement` | Reserved | No save |
| 菜单和工具栏 | `MenuToolbar` | Reserved | No save |
| 文本和图形列表 | `ResourceList` | Reserved | No save |
| 报警记录 | `AlarmLogging` | Reserved (manual contract: `read_manual.py --hmigo`) | No save |
| 报警器 | `HornEditor` | Reserved | No save |
| 变量记录 | `TagLogging` | Reserved (manual contract: `read_manual.py --hmigo`) | No save |
| 文本库 | `TextLibrary` | Reserved (manual contract: `read_manual.py --hmigo`) | No save |
| 用户管理器 | `UserAdministrator` | Reserved | No save |
| 用户归档 | `UserArchive` | Reserved | No save |
| REST Connector | `RestConnector` | Reserved | No save |
| Audit | `AuditEditor` | Reserved | No save |
| 画面树 | `PictureTree` | Reserved | **The user saves** |

`CCScriptEditor` and `GlobalCScriptEditor` can also be launched by operations but are not part of this list; no saving rule has been given for them, so ask the operator.

**Reserved means no script in these skills changes that application.** Launching it with operations works (target-tested for all 13 Configuration Studio plugins, 2026-10-15), and `wincc-script-reference` can look up manual APIs; an extracted contract exists only for Tag Management, Tag Logging, Text Library and Alarm Logging (`--hmigo`), none for the others. When a request targets a reserved application, say so before doing anything:

> Only pictures (Graphics Designer) and tags (Tag Management) are automated today. *\<Application\>* is reserved: I can launch it for you and look up its manual API, and draft code that is clearly marked as not run, but no script here will change it. The change itself is made in the editor.

Do not invent manifest fields, reuse the picture or tag scripts for another application, or run generated COM against a live project.

**Steps for an automated application:**

1. **Launch the editor.** The launcher verifies the open project through `CCStartStop /out:` before starting anything and refuses otherwise:

   ```powershell
   & '.\wincc-operations\scripts\Manage-WinCCApplication.ps1' -Action Launch -Application Grafexe -ConfirmedProject $project
   & '.\wincc-operations\scripts\Manage-WinCCApplication.ps1' -Action Launch -Application TagManagement -ConfirmedProject $project
   ```

   Launching an editor opens no project and no picture. For picture work, the operator opens the intended picture in Graphics Designer, or engineering opens a saved one with `-OpenPicture`; a manifest with `picture.mode = "new"` creates a new one. Engineering then finds the picture by name among the open pictures (`-ConfirmedPictureName`, see below), whichever picture has the input focus.

2. **Run the content work with `wincc-engineering`.** Pictures and tags are separate tasks and may run in either order: picture configuration can name tags that do not exist yet (deferred dependencies), but tags must exist before Runtime. Each engineering command is one bounded invocation with one COM attachment. Use `wincc-script-reference` for the script body and member contracts.

3. **Save as the saving rules say.** Batches never save, and engineering never closes or activates Runtime. A picture is saved by the separate `-SavePicture` step or by the operator.

Edit with Runtime deactivated. This is a conservative rule: the sources used here do not document editing pictures or tags while Runtime is active, and the engineering scripts do not test Runtime state. Read `Runtime active:` from the `Info` report first.

#### Saving rules

| Application | Rule |
|---|---|
| Graphics Designer (pictures) | Save with the name the user gave, **relative to `GraCS`** (`folder\Name.Pdl`); if the user gave none, ask (the default folder is `<project directory>\GraCS`, a picture directly in it). A picture that already has a file is saved in place under its own name. Done by the separate `-SavePicture` step or by the operator. **No path is passed**: the executor completes the name with the project's GraCS folder from the editor. |
| 画面树 (Picture Tree) | The user saves. |
| Every other application, including 报警器 (`HornEditor`) | No save step: every operation takes effect in real time (operator-stated). |

Picture names include their folder (`Electronics\Framework\Navigation.Pdl`), and the same name can exist in several folders; see [Picture names and folders](../../wincc-engineering/SKILL.md#picture-names-and-folders).

**The local project folder** is still needed when something outside the editor must write or read pictures, or when an absolute path is used. `CCStartStop` reports the project as a UNC path even when the share is on this computer (`\\SERVER2023\WinCC_Project_Test001\Test001.mcp`), and on the target `SaveAs` through that UNC path returned E_FAIL (the file was written anyway), while the local path of the same folder works. [Get-WinCCProjectPaths.ps1](../scripts/Get-WinCCProjectPaths.ps1) reads the `Info` report and does the conversion: a UNC server that is this computer is resolved to the share's local folder through `Win32_Share` (`C:\Project\Test001`). It changes nothing:

```powershell
$paths = & '.\wincc-operations\scripts\Get-WinCCProjectPaths.ps1'
$paths | Format-List ProjectFile, Resolution, LocalProjectFile, PictureFolder, PictureFolderExists, Warning
```

| `Resolution` | Meaning | `PictureFolder` |
|---|---|---|
| `LocalShare` | UNC on this computer, resolved to a local folder (target-tested: `C:\Project\Test001\GraCS`) | Local |
| `LocalPath` | The report already gave a drive path | Local |
| `UncUnresolved` | UNC on this computer but the share was not found; the local folder is unknown | UNC, with a warning; ask the operator for the local folder |
| `RemoteUnc` | The project is on another computer; there is no local path | UNC, with a warning |

Show any `Warning` to the operator before saving through a UNC path. `-ConfirmedProject` keeps the `CCStartStop` form (the UNC path); only picture save paths use the local one. Check `PictureFolderExists` before saving.

- **Saving a picture:** the engineering executor's separate `-SavePicture` step ([picture-save.md](../../wincc-engineering/references/picture-save.md)). Preflight first, review the report, then save. Run it in `powershell.exe -NoProfile -STA`:

  ```powershell
  # a new, unsaved picture: its name relative to GraCS (the folder must exist, or add -CreateFolder to create missing folders below GraCS)
  & '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1' -SavePicture -ConfirmedPictureName 'NewPdl41' -SavePath 'Electronics\Framework\MyPicture.Pdl' -PreflightOnly
  # review the report, then:
  & '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1' -SavePicture -ConfirmedPictureName 'NewPdl41' -SavePath 'Electronics\Framework\MyPicture.Pdl' -AcceptUnverifiedSave
  ```

  `-ConfirmedPictureName` is the open picture to save (`NewPdl41` is a new, unsaved picture; `-ListPictures` shows the names), `-SavePath` the name it is saved under, relative to GraCS. For a picture that already has a file, omit `-SavePath`: it is saved in place (`-ConfirmedPictureName 'Electronics\Framework\Start.Pdl'`). An existing target needs `-AllowOverwrite` after the operator confirms replacing it. The step is offline-tested only apart from the observations in `picture-save.md` (hence `-AcceptUnverifiedSave`); say a picture is saved only when the report shows `Status = Saved`, and the operator may still confirm it in the editor. If the report says `Failed` but `FileFoundAfterError` is true, WinCC wrote the file before returning an error: the operator verifies the picture in the editor.
- The operator can instead save in Graphics Designer (Save or Save As) under the same name. Never overwrite an existing picture file without the operator's explicit confirmation.
- The `GraCS` default is the operator's convention; `PictureFolderExists` only shows that the folder exists, not that WinCC accepts the file.
- **Real time:** in the Configuration Studio applications, including 报警器 (`HornEditor`), the operator states that every operation takes effect in real time. There is nothing to save, and no pending state that closing the editor would discard. Treat each change as already applied: confirm before changing, and do not expect an undo. This was not tested here.
- Tag Management needs no save step: `New-WinCCTagBatch.ps1` commits each tag itself (`CommitTag`).
- Changes in the reserved applications are made by the user in the editor; follow the rules above.

### 3. Run the project (optional)

Activating starts Runtime, which can write to PLCs, start archiving and run the scripts just configured, so it is consequential: obtain the operator's explicit confirmation immediately before.

```powershell
& '.\wincc-operations\scripts\Invoke-WinCCProjectCommand.ps1' -Action Activate
# the operator tests Runtime
& '.\wincc-operations\scripts\Invoke-WinCCProjectCommand.ps1' -Action Deactivate
```

- Before activating: pictures saved, tags created with the intended types, access and start values, and project backed up. Engineering's readback and `Compiled = True` prove none of this; they do not certify Runtime readiness.
- `Deactivate` is `/d`. In a redundant system use `DeactivateRedundancyChecked` (`/td`) unless the operator decides otherwise. A maintenance stop is not ordinary deactivation: it leaves archive segments connected except the current one (manual-confirmed).
- A project backup (`BackupProject`, `/b`) needs Runtime running, so it belongs in this stage if wanted.
- Runtime test results are the operator's. Neither skill asserts that Runtime behavior is correct.

### 4. Close the project

Closing an editor discards an unsaved picture or picture tree, so confirm with the operator first and make sure the saving rules of stage 2 were applied: the picture saved to its path, and the picture tree saved by the user if it was edited. Changes in the other applications are already applied in real time and are not lost by closing.

1. **Close editors.**
   - Configuration Studio plugins (Tag Management and the others): `Manage-WinCCApplication.ps1 -Action Close -Application <ID> -ConfirmedProject $project`. It stops only the instance this launcher recorded (PID, image path, start time) and it force-stops that process.
   - `Grafexe`, `CCScriptEditor` and `GlobalCScriptEditor` can be launched but **not** closed by `Manage-WinCCApplication.ps1`. The operator closes them in the editor after saving. Do not kill Grafexe: COM can block during shutdown.
2. **Deactivate Runtime** if stage 3 ran or Runtime is active (`Info` shows `Runtime active:`).
3. **Close the project:** `Invoke-WinCCProjectCommand.ps1 -Action Close` (`/c`), which works only when the project is deactivated (manual-confirmed). Whether `/c` succeeds or prompts while Graphics Designer is still open is unverified, so close the editors first.

## Shared conventions

### `-ConfirmedProject`

The identity of the project the operator intends to change.

- **Value:** the full path of the `.mcp` file exactly as `CCStartStop` reports it on the `Opened Project:` line. Use the same string in every command and in the tag manifest's `project` field. A bare project name is accepted by operations but leaves room for a different project with the same name.
- **Who checks it:**

  | Script | Check |
  |---|---|
  | `Manage-WinCCApplication.ps1 -Action Launch` | Verified against `CCStartStop /out:`; fails closed (target-tested) |
  | `Manage-WinCCApplication.ps1 -Action Close` | Selects the tracked instance recorded for that project; no re-verification |
  | `New-WinCCTagBatch.ps1 -ListTags` / `-Execute` | Operator assertion: must equal the manifest's `project` exactly (case-sensitive); the script checks only that a Configuration Studio process runs, not which project it holds |
  | `New-WinCCGrafexeObject.ps1` | Has no project parameter; uses `-ConfirmedPictureName` |

- **Consequence:** `HMIGO` attaches to whatever project Configuration Studio holds. The project check belongs to stage 2, step 1 (operations). Run it in the same session, directly before tag creation, and do not rely on a `-ConfirmedProject` that nobody verified.
- **Known gap in the check itself:** `Test-WinCCProjectInfo` accepts a match on the file name or on the name without extension even when a full path was given (`ProjectEvidence = ProjectLabelPathLeaf`). Two projects with the same file name in different folders, for example a restored copy, therefore pass the check. Until it is tightened, compare the launcher's `MatchedProject` output with the intended path yourself; `ProjectEvidence = ProjectLabel` means the full value matched.

### `-ConfirmedPictureName`

The name of the **open picture** to act on (for example `Process.pdl`, or `NewPdl41` for a new, unsaved picture; `-ListPictures` shows the names). Engineering finds it through the `Documents` listing, so the picture that has the input focus does not matter, and it fails if no open picture, or more than one, has that name. This identifies the picture in the editor; it still cannot prove which file is on disk.

### Acknowledgement and approval switches

| Switch | Meaning |
|---|---|
| `-ConfirmedPictureName`, `-ConfirmedProject` | The picture (looked up among the open pictures) or the project the operator says is the target |
| `-ApprovedPreflightPath` | A reviewed `-PreflightOnly` report for this exact manifest |
| `-ConfirmedTagDependencies` | The operator actually verified the tags |
| `-AllowUnresolvedTagDependencies` | Tags are deliberately not required yet; never combined with the previous switch |
| `-AcceptUnverifiedDynamics`, `-AcceptUnverifiedHmigo`, `-AcceptUnverifiedSave` | The operator accepts that the feature has no live evidence yet. Remove from the reviewed command only when a live report exists |
| `-SavePath`, `-AllowOverwrite`, `-CreateFolder` | Where a picture is saved; replacing an existing file is allowed only with the second switch, after the operator confirms; the third creates missing folders below GraCS for a relative `-SavePath` |
| `-WhatIf` | Structure-only preview, no COM and no process side effects (operations still reads the registry) |

None of these may be inferred from a manifest or filled in by the assistant; the operator supplies them.

### Side-effect classes

| Class | Examples | Rule |
|---|---|---|
| Read-only | `GetInstallInfo`, `Info`, `-InspectPicture`, `Read-WinCCLiveObject.ps1`, `-ListTags`, `Get-WinCCProjectPaths.ps1`, `Get-WinCCPictureInventory.ps1`, any `--page`/`--api` lookup | Run after the target is confirmed; no approval chain. Reading that opens or closes pictures (planned deeper analysis) is not in this class: it is announced first and needs a yes |
| Reviewed change | Schema 1/2/3 batches, tag creation, `-SavePicture` | Validate, preflight, review, then execute once |
| Consequential | `Activate`, `Deactivate`, maintenance stop, force-stop of an editor, `/c`, restore, ServiceMode changes, scheduled-task replacement | Explicit operator confirmation immediately before |

## Not yet observed

Record the result of each in a live report; until then they are **unverified**:

1. An editor started by `Manage-WinCCApplication.ps1 -Action Launch -Application Grafexe` can be attached by `New-WinCCGrafexeObject.ps1`: **target-tested 2026-10-15** (same user; the executor then created, inspected, saved, switched and opened pictures). Launching `Grafexe` is not among the 13 plugin launches verified earlier; it was observed separately, after a fix for an empty argument list.
2. `HMIGO` creation and listing while Tag Management was launched by operations.
3. Editing pictures or tags while Runtime is active, and activating while editors are still open or pictures unsaved.
4. `CCStartStop /c` while Graphics Designer is still open.
5. Behavior on a WinCC version other than the target's, including the `/out:` report format (operations fails closed on unknown formats).
6. In-place `Document.Save()` (never run live), and what `-SavePicture` assumes about `Name`, `Path` and `Modified`, listed in [picture-save.md](../../wincc-engineering/references/picture-save.md#assumptions-and-what-is-still-open). `SaveAs` to a local path is target-tested.
7. That every operation in the Configuration Studio applications, including `HornEditor`, takes effect in real time. This is operator-stated and was not tested by these skills.

Related: [ccstartstop-reference.md](./ccstartstop-reference.md), `wincc-engineering` [hmigo-tag-batch.md](../../wincc-engineering/references/hmigo-tag-batch.md) and [event-actions.md](../../wincc-engineering/references/event-actions.md), `wincc-script-reference` [grafexe-bridge.md](../../wincc-script-reference/references/grafexe-bridge.md).
