# CCStartStop Reference

Source: *WinCC: Using WinCC (Part 1)*, section 1.5, "Managing WinCC projects via the Windows prompt," Siemens system manual A5E54073212-AB, 02/2025, pages 35-41. This reference preserves the command semantics from the supplied Chinese PDF, kept as [通过 Windows 提示符管理 WinCC 项目.pdf](../../wincc-script-reference/manuals/通过%20Windows%20提示符管理%20WinCC%20项目.pdf) in `wincc-script-reference` (physical page 1 is printed page 35; read it with `read_manual.py --pdf <that file> --page N`, see its [source notes](../../wincc-script-reference/references/source-manual.md#source-identity)); verify installed-version help if the target WinCC release differs.

## Executable discovery

Read the `Inst_Path` value from:

```text
HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Siemens\WinCC\Setup
```

Build the executable path as `<Inst_Path>\bin\CCStartStop.exe`, verify that it is a file, and invoke that full path from PowerShell. Do not select `CCStartStop.exe` from `PATH` when registry discovery fails. The bundled execution scripts perform this lookup automatically unless an explicit full path is supplied with `-CommandPath`.

## Parameters

| Operation | Native arguments | Requirements and behavior |
| --- | --- | --- |
| Show help | `/?` | Displays the parameter list. |
| Open project | `/o <full-project-file-path>` | Opens an `.mcp` project in WinCC Project Manager. Unsupported on a client without its own project. |
| Activate Runtime | `/a` | Activates the currently open project in Runtime. |
| Deactivate Runtime | `/d` | Deactivates Runtime. To deactivate only Graphics Runtime, use the SIMATIC WinCC system-tray icon instead. |
| Checked deactivation | `/td` | Checks redundancy state first; aborts deactivation when, for example, the redundancy partner has failed. |
| Maintenance stop | `/md` | Deactivates Runtime but leaves archive segments connected except for the current segment. |
| Checked maintenance stop | `/tmd` | Checks redundancy state first and aborts when the partner state is unsuitable. |
| Close project | `/c` | Closes the open project; executes only when the project is deactivated. |
| Show project info | `/i`, or no argument | Displays information about the open project. |
| Log project info | `/out:<file>` | Writes project information to the specified log file. |
| Configure ServiceMode user | `/su [/domain:<domain>] [/user:<name>] /password:<password>` | ServiceMode only. Requires a valid ServiceMode configuration and an open, deactivated project. Omit domain for a local user. Omit domain and user to update the configured user's changed Windows password. The supplied password must match the current Windows password. `/o <project>` may precede `/su`. |
| Back up project | `/b /to:<folder>` | Includes the SQL database and all project files. Runtime must be running and the destination folder must exist. Local and UNC folders are supported. |
| Restore project | `/r /from:<backup-folder> [/to:<local-folder>]` | Runtime must be deactivated, no project may be open, and an explicit local destination must already exist. Without `/to`, restores to the standard WinCC project folder. |
| Back up Audit | `/bAudit /to:<folder>` | Destination folder must exist. Local and UNC folders are supported. |
| Restore Audit | `/rAudit /from:<backup-folder> /to:<local-folder>` | Runtime must be deactivated and the local destination folder must exist. |

For backup and restore through a password-protected network path, add that path to Windows Credential Manager. The manual's backup and restore procedure starts an elevated command prompt.

## Verifying a project before launching an editor

The application launcher uses the registry-derived `CCStartStop.exe /out:<temporary-file>` before every editor launch. It requires a nonempty report and an exact project-name or project-path match against `-ConfirmedProject`; it does not rely on a process name or operator assertion alone. A failed command, missing/empty report, different project, or unknown report format blocks launch. The temporary report is removed in `finally`.

The manual documents that `/out:` writes project information but does not specify its text schema. On the target, the report was observed as:

```text
Opened Project: \\SERVER2023\WinCC_Project_ElectronicsDemoHDNew\ElectronicsDemoHDNew.mcp
Runtime active: no
Projecttype: Single-User Project
Own Name: SERVER2023
Own redundancy state: Uninitialized
```

The launcher's parser accepts the explicit `Opened Project:` line as well as unambiguous `Project Name`/`Project Path` (and German equivalents) records. Other formats intentionally fail closed. This target's project check was used successfully before launching all 13 supported Configuration Studio plugins on 2026-10-15; other WinCC versions should be checked against their actual report format.

## Wrapper action mapping

| `-Action` | Native switch |
| --- | --- |
| `Open` | `/o` |
| `Activate` | `/a` |
| `Deactivate` | `/d` |
| `DeactivateRedundancyChecked` | `/td` |
| `MaintenanceStop` | `/md` |
| `MaintenanceStopRedundancyChecked` | `/tmd` |
| `Close` | `/c` |
| `Info` | `/i` or `/out:` when `-LogPath` is supplied |
| `ConfigureServiceModeUser` | `/su`, `/domain:`, `/user:`, `/password:` |
| `BackupProject` | `/b /to:` |
| `RestoreProject` | `/r /from: [/to:]` |
| `BackupAudit` | `/bAudit /to:` |
| `RestoreAudit` | `/rAudit /from: /to:` |

## Periodic backup model

The manual does not define a special periodic-backup switch. It instructs the operator to schedule repeated execution of:

```text
CCStartStop /b /to:\\<server>\<backup-folder>
```

The project must be running in Runtime at each trigger. Task Scheduler history and the backup folder should be monitored separately; successful task launch alone does not prove that a valid WinCC backup was created.
