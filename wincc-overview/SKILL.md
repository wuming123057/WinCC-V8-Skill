---
name: wincc-overview
description: "WinCC V8 技能总入口：介绍四个核心技能和两个 CAD 工作流技能的分工、标准流程与跨技能注意事项。端到端或不确定该用哪个技能的 WinCC 请求先用本 skill。"
argument-hint: "[what you want to do in WinCC: look up an API, open a project, create or edit pictures or tags, analyze the structure, save, run]"
metadata:
  author: XUANJI
  version: "1.3.0"
---

# WinCC Overview

**Author**: XUANJI | **Version**: 1.3.0

Entry point for the four core WinCC skills and the two CAD workflow skills; including this overview, the workspace contains seven skills. It says which skill to use, in what order, and which rules hold across all of them. It deliberately holds no command details: those stay in the skills and are linked, so they cannot drift apart. Tested against WinCC V8.0 Upd9 on Windows PowerShell 5.1.

## The seven skills (including this overview)

| Skill | What it is for | Needs WinCC | Main entry points |
|---|---|---|---|
| [wincc-script-reference](../wincc-script-reference/SKILL.md) | Look up VBS, ANSI-C and VBA APIs/examples offline (V8.1), plus WinCC V8.2 JavaScript (Global Script only); draft script code with evidence | No | `read_manual.py` modes `--vba`, `--vba-object`, `--example`, `--member`, `--cfunc`, `--hmigo`, `--page`, `--ops`, `--js-guide`, `--js-ref` (run with `uv run --script`) |
| [wincc-operations](../wincc-operations/SKILL.md) | Open, check, activate, deactivate, back up and close a project (`CCStartStop`); launch supported editors and close launcher-tracked Configuration Studio plugins; project, picture and start-picture paths; task runner | WinCC installed / Test runner offline | `Invoke-WinCCProjectCommand.ps1`, `Manage-WinCCApplication.ps1`, `Get-WinCCProjectPaths.ps1`, `Invoke-WinCCTask.ps1` |
| [wincc-engineering](../wincc-engineering/SKILL.md) | Change content through COM: create and edit pictures and objects, events, dynamics, direct connections, tags; inspect, switch, open and save pictures; manifest templates | Open project, editor running | `New-WinCCGrafexeObject.ps1` (manifests, `-InspectPicture`, `-ListPictures`, `-ActivatePicture`, `-OpenPicture`, `-SavePicture`), `Read-WinCCLiveObject.ps1`, `New-WinCCTagBatch.ps1`, [templates](../wincc-engineering/references/templates/README.md) |
| [wincc-analysis](../wincc-analysis/SKILL.md) | Read-only analysis of the project's structure: start picture, picture inventory (all subfolders), picture windows, navigation, offline Picture Tree (incl. PCS 7 `@PTN_*.Pdl`), and orphans | Tiers 1-2: no. Tier 3: not implemented | `Get-WinCCPictureInventory.ps1` (Tier 1), `Get-WinCCPictureNavigation.ps1` (Tier 2), `Get-WinCCPictureTree.ps1`, `Export-WinCCProjectReport.ps1` |
| [wincc-cad-parser](../wincc-cad-parser/SKILL.md) | Extract equipment blocks and text tags from AutoCAD .dxf drawings into draft_layout.json; visual review in standalone editor.html | No (runs with ezdxf) | `parse_dxf.py`, `editor.html` |
| [wincc-schema-builder](../wincc-schema-builder/SKILL.md) | Translate explicitly confirmed CAD layout to a Schema 1 manifest and validate it offline; hand off any live drawing to the separately approved engineering workflow | Manifest generation/validation: no. Live drawing: open project/editor and separate approval | `build_schema.py`, `Invoke-WinCCAutoDraw.ps1` (offline validation) |

Only **pictures** (Graphics Designer) and **tags** (Tag Management) are automated. The other Configuration Studio applications are reserved: say so plainly, launch the editor and look up the manual if asked, and leave the change to the user.

## Which skill for which request

| Request | Use |
|---|---|
| How does a VBS/C/VBA API work, find an example, write a script body or a VBA routine | `wincc-script-reference` |
| Open or close a project, is Runtime active, activate or deactivate, backup or restore, scheduled backup | `wincc-operations` |
| Launch Graphics Designer, Tag Management or another editor | `wincc-operations` |
| Where is the project on disk, which folder do pictures go to | `wincc-operations` (`Get-WinCCProjectPaths.ps1`) |
| Parse an AutoCAD `.dxf` drawing into equipment outlines and review in browser | `wincc-cad-parser` |
| User explicitly confirms they reviewed and exported a CAD layout, and provides the accessible `confirmed_layout.json` | `wincc-schema-builder`; live drawing still needs the separate `wincc-engineering` approval workflow |
| Create or change many objects, properties, colors, texts in a picture | `wincc-engineering` (schema 1 manifest) |
| Attach a VBS/C action or a tag/script dynamic to existing objects | `wincc-engineering` (schema 2 or 3) after `wincc-script-reference` for the body |
| Create tags or read existing tag definitions | `wincc-engineering` (`New-WinCCTagBatch.ps1`) |
| Which pictures are open, make one active, open a saved one, read its objects, save it | `wincc-engineering` |
| Which picture starts Runtime, which pictures a project has (all subfolders), what changed since the last look | `wincc-analysis` (`Get-WinCCPictureInventory.ps1`, reads files only, no editor needed) |
| How pictures fit together: picture windows, navigation flow, orphan pictures, Mermaid graph | `wincc-analysis` (`Get-WinCCPictureNavigation.ps1`, offline companion json & scripts) |
| Offline Picture Tree (folder tree, cycle-safe navigation tree, PCS 7 `@PTN_*.Pdl`, grouped Mermaid architecture diagram) | `wincc-analysis` (`Get-WinCCPictureTree.ps1` with `-AsTree` or `-AsMermaid [-GroupByRole]`) |
| Export comprehensive Markdown audit report with Mermaid diagram | `wincc-analysis` (`Export-WinCCProjectReport.ps1`) |
| Standard HMIPictureWindow, navigation button or dynamic manifest templates | `wincc-engineering` ([templates](../wincc-engineering/references/templates/README.md)) |
| Run all offline regression tests or validate manifests | `wincc-operations` (`Invoke-WinCCTask.ps1`) |
| Something the executor does not support (close a picture, Global Script, other editors) | Say so, find the manual example in `wincc-script-reference` ([grafexe bridge](../wincc-script-reference/references/grafexe-bridge.md)), hand back a draft marked unexecuted |
| A whole job, from nothing to a saved picture | `wincc-operations`, `wincc-engineering` and `wincc-script-reference`, in the order below |

## The standard flow

```text
any time     look up and draft                         wincc-script-reference
1. open      Info -> Open the project                  wincc-operations
2. create    launch editor -> (open or create the      wincc-operations, then
   or modify  picture) -> inspect -> validate ->        wincc-engineering
              preflight -> review -> execute ->
              read back -> save per application
3. run       Activate -> operator tests -> Deactivate  wincc-operations (optional)
4. close     operator closes editors -> Close project  operator, wincc-operations
```

Stage 3 is not part of every task. The step-by-step version, the per-application saving rules and the list of what has not been observed yet are in the [session workflow](../wincc-operations/references/project-session-workflow.md); read it before a session that changes a project.

Typical jobs:

- **Create pictures and save them.** Check `Info`, open the project if needed, launch Graphics Designer, confirm the main picture's canvas `width × height` with the operator first (and strictly keep every child picture's `width`/`height` `<=` its host `HMIPictureWindow`), write a schema 1 manifest (`picture.mode = "new"` with explicit `width`/`height`), run `-ValidateOnly`, execute once, read back with `-InspectPicture` and `Read-WinCCLiveObject.ps1`, then `-SavePicture` to the user's path or `<project>\GraCS`.
- **Add behavior to existing objects.** Look up the manual example, write the VBS or C body, build a schema 2 or 3 manifest, `-PreflightOnly`, review the whole report, execute with the approved report, read back, save.
- **Create tags.** Make sure Tag Management is launched against the intended project, run the tag manifest with `-ListTags` first, then create. Tags and pictures are separate tasks; a picture may name tags that do not exist yet.
- **Edit an existing saved picture.** `-OpenPicture` with its local path, then work on it by name.
- **Understand an existing project.** Run the `wincc-analysis` quick tier: it finds the start picture and lists every picture, reading files only. Save the inventory outside the project to compare later. Tier 2 navigation analysis is also available offline; live COM inspection is planned but not built.

## Rules that apply everywhere

1. **Look up before acting.** An API, member, enum, signature or example comes from `wincc-script-reference`, not from memory, a guess, or probing a live editor. The only requirement there is uv, which supplies Python and `pypdf` by itself ([prerequisite and troubleshooting](../wincc-script-reference/references/source-manual.md#prerequisite-uv-no-python-install-needed)). Read the cited page and the next one.
2. **Confirm the target; never fill it in.** The project is the full `.mcp` path as `CCStartStop` reports it (`-ConfirmedProject`), the same string in every command. The picture is an **open** picture, named as the editor shows it, including its folder (`-ConfirmedPictureName`, see rule 9); the executor finds it through the `Documents` listing, not through whichever picture has the focus, and stops if none or two match. The acknowledgement switches (`-ApprovedPreflightPath`, `-ConfirmedTagDependencies`, `-AllowUnresolvedTagDependencies`, `-AcceptUnverified...`, `-AllowOverwrite`) come from the operator, never from the assistant or a manifest.
3. **Read, then change, once.** Inspect or preflight, show the plan and the complete report, get approval, then run one bounded invocation with one COM attachment. Do not run COM per object, in parallel, or as ad-hoc generated code against a live project.
4. **Stability before speed.** Object creation is never retried; a transient property error is retried a bounded number of times and reported; every typed property is read back. On a failure, stop, report what was changed and what was not run, inspect the picture, and repair with an `update` batch. Never replay a create batch.
5. **Saving is its own step, and takes no path.** Batches never save. A picture is saved by `-SavePicture` or by the operator: a picture that already has a file in place (no `-SavePath`), a new one under a name relative to `GraCS` (`-SavePath Electronics\Framework\New.Pdl`; a folder that does not exist yet is created only with the explicit `-CreateFolder`, and only below `GraCS`). The executor completes the name with the project's GraCS folder from the editor, so no absolute or UNC path is involved. Never overwrite an existing file without the operator's confirmation. The picture tree is saved by the user; the other applications take effect in real time.
6. **Do not force editors.** `wincc-operations` cannot close Graphics Designer, and killing it can block COM; the operator closes it after saving. The executor never starts a hidden Graphics Designer: if none is running it stops and asks for a launch. Activating Runtime, deactivating it, restore and `/c` are consequential: explicit confirmation immediately before. Edit with Runtime deactivated.
7. **Say what is verified.** Use the labels manual-confirmed, target-tested (with the date), offline-tested and unverified. An offline suite proves logic, not WinCC compatibility. `Compiled = True`, a readback or a `Saved` report does not prove Runtime behavior.
8. **Analysis is on demand, and announced.** Reading a whole project's pictures is slow and is not needed every time: use the cheapest tier that answers the question. Anything that opens or closes pictures or runs long is explained first (scope, what will and will not happen, time, risks, what the user must do, how to stop) and needs a yes; see the [prompting rules](../wincc-analysis/SKILL.md#prompting-rules-mandatory).
9. **A picture is identified by its path under `GraCS`, never by its file name alone.** From WinCC V8 the same picture name may exist in several folders under `<project>\GraCS`. Graphics Designer and every reference (picture window `PictureName`, `GraCS.ini` `BasePicture`, scripts) use `folder\Name.Pdl` relative to `GraCS`, one folder per level: `Electronics\Framework\Navigation.Pdl`. A picture directly in `GraCS` has just its name. Observed in real projects: `Electronics\Start.Pdl` and `Electronics\Framework\Start.Pdl` in one project, `Report.Pdl` and `Test\Report.Pdl` in another. So: write, match, open, save and cite pictures with their folder; compare case-insensitively with `\` and without the extension; a bare name means a picture directly in `GraCS` and never a subfolder picture; when only a name is given and it could mean several pictures, stop and ask which; never act on "the first match". The executor enforces this in every place that takes a picture name. The rule is operator-stated and seen in the project files and the live editor (`Document.Name` carries the folder); the manual's examples use plain names and say that VBS `ScreenName` is entered **without** `.PDL` (p. 694). Details and what was tested: [engineering](../wincc-engineering/SKILL.md#picture-names-and-folders).

## Environment

- WinCC V8.0 Upd9 is the version the live evidence comes from; another version is unverified.
- COM work runs in `powershell.exe -NoProfile -STA`. Do not use PowerShell 7 or MTA for it.
- `wincc-script-reference` needs only uv. If `uv --version` fails, install it (WinGet or the official installer); no global Python or pip.
- Do not pass `-Confirm:$false` through `powershell.exe -File` (the switch value cannot be converted); it is normally not needed. Use `-ManifestPath` for large manifests rather than inline JSON.
- Run the offline suites after changing a script (commands are in each skill's `SKILL.md`). They never contact WinCC.

## What to hand back

State what was done and what was not, the evidence label for each claim, anything left for the operator (open or close an editor, save the picture tree, test Runtime), and the files written. If a request fell outside the automated applications or operations, say so first and give the draft or the manual page instead.
