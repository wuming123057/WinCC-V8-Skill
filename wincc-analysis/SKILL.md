---
name: wincc-analysis
description: "WinCC V8 项目结构只读分析：定位起始画面、盘点 GraCS 下所有 PDL 画面并增量对比（Tier 1），离线分析画面窗口、导航目标、可达性和孤立画面（Tier 2）。Live COM 深度检查尚未实现。用于「分析/梳理/文档化 WinCC 项目或画面结构」；不修改项目，修改画面用 wincc-engineering。"
argument-hint: "[project to analyze; Tier 1 inventory or Tier 2 offline navigation]"
metadata:
  author: XUANJI
  version: "0.3.0"
---

# WinCC Analysis

**Author**: XUANJI | **Version**: 0.3.0 (Tiers 1-2 + offline Picture Tree available; live COM inspection not implemented)

Read-only analysis of a WinCC V8 project's structure: which picture is the start picture, which pictures exist, and how offline evidence indicates they lead to one another. Tiers 1 and 2 are available and do not open pictures or use COM. Live COM inspection is planned, not implemented. This skill never changes a project. Changing content is `wincc-engineering`; opening the project and finding its paths is `wincc-operations`; looking up APIs is `wincc-script-reference`. Start with [wincc-overview](../wincc-overview/SKILL.md) if unsure which skill applies. The skills must stay in sibling folders: the scripts here call `..\..\wincc-operations\scripts\`.

Analysis is split into tiers. Use the cheapest available tier that answers the question. Tier 2 is an offline file analysis; report scope and likely duration when useful, but do not imply that it opens pictures or requires WinCC.

## Tiers

| Tier | Answers | Source | Needs | Status |
|---|---|---|---|---|
| **1. Quick** | Which picture starts Runtime; which `.pdl` files exist (all subfolders), how big, which changed since a saved inventory | `GraCS.ini` and the file system | Nothing running; any project folder | **Available** (target-tested) |
| **2. Navigation & Hierarchy** | Picture windows, direct-connection `SetProperty` links, navigation targets, reachable pictures, orphan pictures, Mermaid diagram, and offline Picture Tree | Companion `<picture>.json` (WinCC V8 UTF-16 LE), script calls (`OpenPicture`, `ScreenName`), `.pdl` references | Nothing running (offline); any project GraCS folder | **Available** (`Get-WinCCPictureNavigation.ps1`, `Get-WinCCPictureTree.ps1`) |
| **3. Live COM Inspection** | Deep properties/controls traversed across Graphics Designer documents | Planned Graphics Designer COM inspection | Open project, Graphics Designer running | **Not implemented; do not run or imply it is available** |
| Picture Tree (offline vs PTM DB) | Offline `GraCS` folder tree + start-picture/disconnected navigation hierarchy trees (`Get-WinCCPictureTree.ps1`); also infers PCS 7 / WinCC Picture Tree Navigator links from `@PTN_*.Pdl` containers when present. The underlying PTM SQL database has no documented Siemens API and is not queried | Offline files, companion JSON & `@PTN_*.Pdl` (PTM DB not queried) | Nothing running (offline) | **Offline tree + `@PTN_*` inference available**; PTM DB **not queried** |

Details, evidence limits and the planned Tier 3 design: [picture-structure.md](references/picture-structure.md).

## Quick tier (available now)

Run in Windows PowerShell; the project may be open (`CCStartStop /i` supplies the project and the Own Name) or given as a folder.

```powershell
# the open project
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureInventory.ps1"

# any project folder, without opening it; save the result outside the project
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureInventory.ps1" `
    -ProjectFile "C:\Project\Demo\Demo.mcp" -OwnName "SERVER2023" -OutputPath "D:\Analysis\Demo-inventory.json"

# later: what changed since that inventory
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureInventory.ps1" -ComparePath "D:\Analysis\Demo-inventory.json"
```

How the start picture is found (`Get-WinCCProjectPaths.ps1` in `wincc-operations` does it, [details](../wincc-operations/SKILL.md#project-paths)): the project folder has one folder per computer, named after its **Own Name** (`CCStartStop /i`, line `Own Name:`). `<project>\<Own Name>\GraCS\GraCS.ini` is UTF-16 LE and its `[General] BasePicture` is the start picture, relative to `<project>\GraCS` and possibly inside a subfolder (`Electronics\Framework\Start.Pdl`). With several computer folders and no Own Name nothing is guessed.

The result is JSON: `StartPicture` (value, full path, whether it exists), `Totals`, `Folders` (pictures per folder), `Pictures` (relative path, size, `LastWriteTimeUtc`, `Fingerprint`, `IsStartPicture`, `HasBackup`), `Changes` (`Added`, `Removed`, `Changed`, `Unchanged`, with `-ComparePath`) and `Warnings`. The `.sav` files next to pictures are WinCC's backups: counted, not listed. Report `Warnings` to the user: a missing or empty `BasePicture`, a missing file, an ambiguous computer folder.

Live-tested 2026-10-15 on `ElectronicsDemoHDNew` (25 pictures in 4 folders, start picture `Electronics\Framework\Start.Pdl`) and, for the start picture, by reading the 13 non-empty `GraCS.ini` files of 10 projects; the multi-computer projects (`SERVER2023` and `WIN-G4HH3981HD9`) are reported as ambiguous without an Own Name.

## Tier 2: Navigation, Hierarchy & Orphans (`Get-WinCCPictureNavigation.ps1`)

Reads companion `<picture>.json` (WinCC V8) and embedded script navigation calls (`OpenPicture`, `ScreenName`) offline across `<project>\GraCS` and all subfolders. Identifies which pictures are reachable from the start picture, flags orphan pictures (unreachable), unresolved targets, and produces a Mermaid navigation graph:

```powershell
# Analyze GraCS folder directly
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureNavigation.ps1" -PictureFolder "C:\Project\Demo\GraCS" -StartPicture "Start.pdl"

# Output Mermaid flowchart directly
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureNavigation.ps1" -PictureFolder "C:\Project\Demo\GraCS" -StartPicture "Start.pdl" -AsMermaid

# Export a combined Tier 1 + Tier 2 Markdown audit report outside the project folder
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Export-WinCCProjectReport.ps1" -ProjectFile "C:\Project\Demo\Demo.mcp" -OutputPath "D:\Reports\Demo-Audit.md"

# Build offline Picture Tree (folder tree + cycle-safe navigation/PictureWindow tree + disconnected subtrees)
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureTree.ps1" -ProjectFile "C:\Project\Demo\Demo.mcp" -AsTree

# Output folder-grouped Mermaid architecture diagram directly (solid=read, dashed=inferred); add -GroupByRole for flat PCS 7 OS projects
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureTree.ps1" -ProjectFile "C:\Project\Demo\Demo.mcp" -AsMermaid
powershell.exe -NoProfile -File ".\wincc-analysis\scripts\Get-WinCCPictureTree.ps1" -ProjectFile "C:\Project\Demo\Demo.mcp" -AsMermaid -GroupByRole
```

## Prompting rules

### Tiers 1-2: offline file analysis

These tiers read project files only; they do not open or close pictures, drive Graphics Designer, use COM, or start Runtime. No confirmation is required merely because the request is Tier 2. State the project/folder scope and likely duration when useful. Report findings as read, inferred or unknown; never present an inference as a reading.

### Tier 3: live COM inspection

Tier 3 is **not implemented**. Do not attempt it, promise it, or describe it as an available workflow. If it is implemented in the future, any operation that opens/closes pictures or drives Graphics Designer must first be explained and approved. That explanation must cover:

1. **Scope**: project, number of pictures and folders, and analysis depth.
2. **What will happen**: whether pictures will be opened, read and closed; only documents opened by the analysis may be closed.
3. **What will not happen**: no save or picture changes, no closing of pictures already open before the run, and no Runtime.
4. **Duration**: estimate from measured time per picture; if unknown, say so and measure a small initial batch.
5. **Risks**: opening a picture can run its `Document_Opened` VBA event or mark an older-format picture as modified; an open picture's file may be locked; a hung editor is not killed.
6. **Operator preparation**: no unsaved Graphics Designer work and whether to leave the editor alone during execution.
7. **Stopping and recovery**: explain how to stop and whether partial results can resume.

For any future approved live run, report progress and afterwards list pictures read, skipped and failed, anything left open or reported as modified, and where the snapshot was written.

## Rules

- Read-only. Output is written only to a path the user gives, outside the WinCC project folder (the scripts refuse a path inside it).
- Label every statement as **read** (from `GraCS.ini`, the file system or COM), **inferred** (for example a picture's role, or a destination parsed from script text) or **unknown**. Roles such as "main picture" are the user's to confirm.
- Look APIs up in `wincc-script-reference` before relying on a member; do not probe a live editor to find out.
- A picture is identified by its path relative to `GraCS`, `folder\Name.Pdl`, never by file name alone: from V8 the same name can exist in several folders (`Electronics\Start.Pdl` and `Electronics\Framework\Start.Pdl` in `ElectronicsDemoHDNew`). Compare names case-insensitively, with `\`, without the extension; a bare name means a picture directly in `GraCS`. The inventory's `RelativePath` is this identity. See [Picture names](references/picture-structure.md#picture-names).

## Tests

```powershell
powershell.exe -NoProfile -STA -File ".\wincc-analysis\tests\Get-WinCCPictureInventory.Tests.ps1"
powershell.exe -NoProfile -STA -File ".\wincc-analysis\tests\Get-WinCCPictureNavigation.Tests.ps1"
powershell.exe -NoProfile -STA -File ".\wincc-analysis\tests\Get-WinCCPictureTree.Tests.ps1"
powershell.exe -NoProfile -STA -File ".\wincc-analysis\tests\Export-WinCCProjectReport.Tests.ps1"
powershell.exe -NoProfile -STA -File ".\wincc-operations\tests\Get-WinCCProjectPaths.Tests.ps1"
```

All suites use temporary folders and never contact WinCC.
