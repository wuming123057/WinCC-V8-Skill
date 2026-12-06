---
name: wincc-operations
description: "Manage Siemens SIMATIC WinCC installation information, engineering applications, projects and Runtime operations from PowerShell. Read WinCC installation details from the Setup registry key, launch Grafexe, global VBS/C editors and CCConfigStudio plugins (and close launcher-tracked CCConfigStudio plugins only), and use CCStartStop.exe for open, activate, deactivate, inspect, ServiceMode, backup, restore and scheduled Runtime backups."
argument-hint: "[action, project or backup path, redundancy and scheduling requirements]"
metadata:
  author: XUANJI
  version: "1.7.0"
---

# WinCC Operations

**Author**: XUANJI | **Version**: 1.7.0

Create reviewable PowerShell commands for WinCC project administration with `CCStartStop.exe`. The bundled scripts implement the command surface documented in *WinCC: Using WinCC (Part 1)*, section 1.5, February 2025. They do not use Graphics Designer COM automation.

The skill also reads installation values from `HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Siemens\WinCC\Setup` and launches explicitly selected WinCC engineering tools only after `CCStartStop /out:<temporary-file>` reports the requested project as open. Launching an editor does not open a project itself.

## Workflow

1. Identify the requested action and all project, backup, log, account, and schedule paths. Ask for missing destructive-operation inputs rather than guessing.
2. Read [references/ccstartstop-reference.md](./references/ccstartstop-reference.md) for the exact switch and its preconditions.
3. Let [scripts/Resolve-WinCCStartStopPath.ps1](./scripts/Resolve-WinCCStartStopPath.ps1) read `Inst_Path` from `HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Siemens\WinCC\Setup` and append `bin\CCStartStop.exe`. The execution scripts use this full path by default. Pass `-CommandPath` only to explicitly override registry discovery, such as when managing a different installed version.
4. Generate a command with [scripts/Invoke-WinCCProjectCommand.ps1](./scripts/Invoke-WinCCProjectCommand.ps1). Show the command for review first. Use `-WhatIf` when appropriate, but note that the wrapper still reads the registry and verifies that `CCStartStop.exe` exists.
5. For periodic Runtime backups, use [scripts/Register-WinCCScheduledBackup.ps1](./scripts/Register-WinCCScheduledBackup.ps1). Confirm the destination, account context, start time, and whether the task must run while the user is logged out.
6. Report the native exit code and output. Do not claim that activation, deactivation, backup, restore, or task registration succeeded without target-machine output.

## Using with wincc-engineering

New to the three skills or unsure which to use? Start with [wincc-overview](../wincc-overview/SKILL.md). When the task changes pictures or tags, the session has four stages: open the project, create or modify content, optionally run the project, close the project. This skill opens and verifies the project and launches the editor, `wincc-engineering` edits through COM, this skill activates and deactivates Runtime when asked and closes things afterwards, and `wincc-script-reference` can be used at any time without WinCC. The step order, what `-ConfirmedProject` means in each script, which editors this skill cannot close (`Grafexe`, `CCScriptEditor`, `GlobalCScriptEditor`), and the points not yet observed are in [references/project-session-workflow.md](./references/project-session-workflow.md). Keep one `-ConfirmedProject` string (the `.mcp` path as `CCStartStop` reports it) across all commands. Only pictures (Graphics Designer) and tags (Tag Management) are automated by `wincc-engineering` today; the other Configuration Studio applications are reserved, and the workflow document lists them with their saving rules: pictures go to the user's path or `<project directory>\GraCS` (saved by the engineering `-SavePicture` step or by the operator), the picture tree is saved by the user, and the other applications, including `HornEditor`, need no save because their operations take effect in real time.

## Project paths

`CCStartStop` reports the open project as a UNC path even when the share is on this computer, and saving a picture through that UNC path returned E_FAIL on the target. `Get-WinCCProjectPaths.ps1` is read-only: it reads the `Info` report and returns the project file as reported, a `Resolution`, the local project directory (a UNC server that is this computer is resolved to the share's folder through `Win32_Share`) and `PictureFolder` (`<project directory>\GraCS`) with `PictureFolderExists` and any `Warning`. Details and the resolution table are in the [workflow](./references/project-session-workflow.md#saving-rules).

It also finds the **start picture**: each computer has a folder named after its Own Name (the `Own Name:` line of the same report), and `<project>\<Own Name>\GraCS\GraCS.ini` (UTF-16 LE) holds `[General] BasePicture`, relative to `<project>\GraCS`. The output adds `OwnNameFolder`, `GraCSIniPath`, `BasePicture`, `BasePicturePath`, `BasePictureExists`, `OwnNameCandidates`, `GraCSIni` (all settings) and `StartPictureWarning`. With several computer folders and no Own Name nothing is guessed. `-ProjectFile <.mcp> [-OwnName <name>]` does the same for a project folder without `CCStartStop`, for example a project that is not open. Only the file system is read. What to do with the start picture (the picture inventory and structure analysis) is the job of [wincc-analysis](../wincc-analysis/SKILL.md).

```powershell
& ".\wincc-operations\scripts\Get-WinCCProjectPaths.ps1" | Format-List
```

## Unified Task and Offline Test Runner

`Invoke-WinCCTask.ps1` provides a reviewable single entry point for running offline test suites, validating manifests, resolving project paths, running picture navigation analysis, and exporting Markdown audit reports without WinCC:

```powershell
# Run core WinCC offline test suites (script-reference, engineering incl. PictureSwitch, analysis, operations)
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action TestAll -CoreOnly

# Run all offline test suites including optional CAD workflow skills
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action TestAll

# Validate a schema 1, 2, or 3 manifest without COM
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action ValidateManifest -Path ".\picture-plan.json"

# Resolve project paths and start picture offline
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action ResolvePaths -ProjectFile "C:\Project\Demo\Demo.mcp"

# Run picture navigation analysis and print Mermaid graph (accepts -Path or -ProjectFile)
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action AnalyzePictures -Path "C:\Project\Demo\GraCS" -StartPicture "Start.pdl" -AsMermaid

# Build offline Picture Tree or grouped Mermaid architecture diagram (add -GroupByRole for flat PCS 7 OS projects)
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action PictureTree -ProjectFile "C:\Project\Demo\Demo.mcp" -AsTree
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action PictureTree -ProjectFile "C:\Project\Demo\Demo.mcp" -AsMermaid -GroupByRole

# Export a combined Tier 1 + Tier 2 Markdown audit report outside the project folder
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Invoke-WinCCTask.ps1" -Action ExportReport -ProjectFile "C:\Project\Demo\Demo.mcp" -OutputPath "D:\Reports\Demo-Audit.md"
```

## Installation information and engineering applications

Read the WinCC Setup key and all its values without changing the registry:

```powershell
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Manage-WinCCApplication.ps1" -Action GetInstallInfo
```

The result includes the registry path, `Inst_Path`, and the other values found under that key. Missing keys, access failures, or an empty `Inst_Path` are reported as errors; no guessed install path or `PATH` fallback is used.

After opening the intended WinCC project, launch one application with the fixed allow-listed application ID. The launcher queries `CCStartStop` using the documented `/out:<file>` project-information function, and requires a project-name/path entry that exactly matches `-ConfirmedProject`. The target's observed line `Opened Project: <project path>` is supported. If CCStartStop fails, the report is empty, or its format does not contain an unambiguous match, the launcher refuses to start the application. It never falls back to an operator assertion or starts an editor first. The temporary report is removed whether the check passes or fails.

```powershell
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Manage-WinCCApplication.ps1" -Action Launch -Application Grafexe -ConfirmedProject "DemoProject"
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Manage-WinCCApplication.ps1" -Action Launch -Application TagManagement -ConfirmedProject "DemoProject"
```

Application IDs and installed executable resolution:

| Application IDs | Executable | Resolution / arguments |
|---|---|---|
| `Grafexe`, `CCScriptEditor`, `GlobalCScriptEditor` | `Grafexe.exe`, `CCScriptEditor.exe`, `gsccs.exe` | `<Inst_Path>\bin\<executable>` |
| `MachineManagement`, `TagManagement`, `AlarmLogging`, `TagLogging`, `TextLibrary`, `UserAdministrator`, `UserArchive`, `HornEditor`, `PictureTree`, `ResourceList`, `MenuToolbar`, `RestConnector`, `AuditEditor` | Prefer `CCConfigStudio_x64.exe`, otherwise `CCConfigStudio.exe` | `<CommonProgramFiles(x86)>\Siemens\Bin\CCConfigStudio*.exe`, with the matching fixed `StartPlugIn=<ID>` argument |

Configuration Studio IDs map to these modules: `MachineManagement` (计算机和系统管理), `TagManagement` (变量管理), `AlarmLogging` (报警记录), `TagLogging` (变量记录), `TextLibrary` (文本库), `UserAdministrator` (用户管理器), `UserArchive` (用户归档), `HornEditor` (报警器), `PictureTree` (画面树), `ResourceList` (文本和图形列表), `MenuToolbar` (菜单和工具栏), `RestConnector` (REST Connector), and `AuditEditor` (Audit).

`GetInstallInfo` does not require a project confirmation. `Launch` requires `-ConfirmedProject`, successfully matching CCStartStop output, and is protected by `ShouldProcess`/`-WhatIf`. The CCStartStop output and launch/close cycle for all 13 Configuration Studio plugins were verified on the target on 2026-10-15. A successful project-info match confirms the requested name/path only; it does not prove other installation versions' application compatibility. No executable is started automatically when a request is only to prepare or explain a command.

### Close a tracked Configuration Studio application

Configuration Studio plugins run in separate process instances on the target system. The launcher records each started plugin's PID, process image path, start time, application ID and confirmed project in `%LOCALAPPDATA%\WinCC-Operations\managed-applications.json`. Close only accepts the allow-listed Configuration Studio IDs; it never kills all processes by executable name.

```powershell
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Manage-WinCCApplication.ps1" -Action Close -Application TagManagement -ConfirmedProject "DemoProject"
powershell.exe -NoProfile -File ".\wincc-operations\scripts\Manage-WinCCApplication.ps1" -Action Close -Application TagManagement -ConfirmedProject "DemoProject" -ProcessId 12345
```

The first command closes the unique tracked instance for that app/project. If multiple instances match, specify the exact `-ProcessId`. Before stopping, the script checks whether the PID still exists: if absent, it returns `AlreadyClosed`, does not call `Stop-Process`, and removes only the stale tracking entry. This means the instance is already closed outside this command; the PID check cannot identify who closed it. If present, the script rechecks image name, full path, and original process start time to guard against PID reuse, rechecks immediately before `Stop-Process -Id <pid> -Force`, verifies exit, and removes only that tracking entry. `-WhatIf` does not stop the process or clear tracking. Instances started outside this launcher are not tracked and are deliberately refused; launch through this skill before using its close action. Closing is consequential: force-stop may discard unsaved work. Obtain explicit user confirmation and warn before executing. All 13 Configuration Studio plugin launches and PID-specific closes completed successfully on the target on 2026-10-15; all test PIDs exited and their tracking entries were cleared.

## Common commands

Run these in PowerShell on the WinCC computer:

```powershell
$tool = '.\wincc-operations\scripts\Invoke-WinCCProjectCommand.ps1'

& $tool -Action Open -ProjectPath 'D:\Siemens\WinCC Projects\Quick_Start.mcp'
& $tool -Action Activate
& $tool -Action DeactivateRedundancyChecked
& $tool -Action MaintenanceStopRedundancyChecked
& $tool -Action Close
& $tool -Action Info -LogPath 'D:\Temp\LogWinCC_01.txt'
```

Use `Deactivate` for `/d`, `DeactivateRedundancyChecked` for `/td`, `MaintenanceStop` for `/md`, and `MaintenanceStopRedundancyChecked` for `/tmd`. In a redundancy system, prefer the checked variants unless the operator explicitly decides otherwise.

Back up and restore projects or Audit databases only after satisfying the documented state and folder requirements:

```powershell
& $tool -Action BackupProject -Destination '\\server01\projectbackups'
& $tool -Action RestoreProject -Source '\\server01\projectbackups\ProjectBackup' -Destination 'D:\Test\RestoredProject'
& $tool -Action BackupAudit -Destination '\\server01\projectbackups'
& $tool -Action RestoreAudit -Source '\\server01\projectbackups\ProjectBackup' -Destination 'D:\Test\RestoredProject'
```

For ServiceMode, never place a plaintext password in source, chat output, shell history, logs, or a scheduled-task argument. The wrapper accepts a `SecureString` and redacts verbose output, although `CCStartStop.exe` ultimately receives the documented plaintext `/password:` process argument:

```powershell
$password = Read-Host 'Current Windows password for the ServiceMode user' -AsSecureString
& $tool -Action ConfigureServiceModeUser -Domain 'plant011' -UserName 'operator02' -Password $password
```

Omit `-Domain` to configure a local user. Omit both `-Domain` and `-UserName` to apply a changed Windows password to the currently configured ServiceMode user. The project must already be configured for ServiceMode, open, and deactivated.

## Periodic backups

The reference procedure schedules repeated `CCStartStop /b /to:<folder>` execution while Runtime is active. Register a daily task for the current user, running only while that user is logged on:

```powershell
& '.\wincc-operations\scripts\Register-WinCCScheduledBackup.ps1' `
    -Destination '\\server01\projectbackups' `
    -DailyAt '02:00'
```

Both execution scripts resolve the executable to `<Inst_Path>\bin\CCStartStop.exe` before invoking it. If the registry value is unavailable or points to an installation without that file, stop and report the exact registry or file error; do not fall back to a same-named executable from `PATH`.

For unattended execution, pass `-TaskUser` and a securely prompted `-TaskPassword`. The account must have WinCC permissions and access to the destination share. Use a managed service account or your organization's credential-management process where possible; never hard-code the password.

## Safety rules

- `CCStartStop /o` cannot open a project on a client without its own project.
- `/c` works only after the project is deactivated.
- `/td` and `/tmd` abort when the redundancy partner state is unsuitable; do not silently retry with unchecked `/d` or `/md`.
- Project backup `/b` requires Runtime to be running. Restore `/r` requires Runtime deactivated and no project open.
- Backup destinations and local restore destinations must already exist. Add protected network paths to Windows Credential Manager before network backup or restore.
- Run backup and restore commands from an elevated PowerShell session as required by the WinCC documentation and local policy.
- Maintenance stop leaves archive segments connected except for the current segment; do not describe it as equivalent to ordinary deactivation.
- Treat restore, deactivation, maintenance stop, close, ServiceMode changes, and scheduled-task replacement as consequential operations. Obtain explicit confirmation before execution.
- Never execute these commands merely to test the skill. Static script parsing is sufficient when no WinCC environment is available.
- Offline-test application mappings and registry-derived path selection with `powershell.exe -NoProfile -STA -File ".\wincc-operations\tests\Manage-WinCCApplication.Tests.ps1"`; tests use temporary files and do not launch WinCC. Project path resolution has its own suite, `.\wincc-operations\tests\Get-WinCCProjectPaths.Tests.ps1`, which is read-only and does not contact WinCC.
