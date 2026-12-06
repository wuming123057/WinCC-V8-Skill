---
name: wincc-script-reference
description: "WinCC V8.1/V8.2：快速查询 VBS/C/VBA 的 API 与手册示例，说明 WinCC V8.2 新增的 JavaScript（目前仅限全局脚本/与画面无关操作），生成有据可依的代码，并为 wincc-engineering 缺少的接口提供案例；基于本地 PDF 手册的索引、示例目录和页码查证。"
metadata:
  author: XUANJI
  version: "1.3.0"
---

<!-- argument-hint: [language, topic, API name, or chapter number] -->

# WinCC V8.1 / V8.2 Scripting Reference
**Skill author**: XUANJI | **Version**: 1.3.0 ([Release history](./CHANGELOG.md))

**Manual publisher**: Siemens AG | **V8.1 VBS/C/VBA Edition**: 09/2024 (3,362 printed pages, 38 topics) | **V8.2 Addition**: JavaScript (*JavaScript for Creating Procedures and Actions V8.2* & *JavaScript Reference V8.2*)

Bundled manuals in [manuals/](manuals/):
- WinCC V8.1 scripting manual for VBS, ANSI-C, and VBA (default; indexed by the `.tsv` tables).
- Chinese `CCStartStop` project-management excerpt (`--ops`, physical pages 1–7 = printed pages 35–41).
- **WinCC V8.2 documentation (online-only)** — Siemens provides WinCC V8.2 docs **online only** at [WinCC V8 • WinCC V8](https://docs.wincc.siemens.cloud/). For **WinCC V8.2 JavaScript (Global Script only, picture-independent)**, see [JavaScript V8.2 guide](references/js-v82-global-script.md) and the official online docs ([Procedures & Actions](https://docs.wincc.siemens.cloud/r/Hw4ctqXr_ASHEztscEZYdg/fAqPigOueDmmC72xifHP0w), [JavaScript Reference / HMIRuntime](https://docs.wincc.siemens.cloud/r/IeSoBPE~hCmP0FC0aLEzGQ/Tudw8rBVuP6jO83Pskp95g)); local exports are selectable via `--js-guide` / `--js-ref`.

Pass `--pdf <path>` to target a PDF elsewhere.

## Three Common Jobs

Part of a larger WinCC task (open a project, create pictures, save)? [wincc-overview](../wincc-overview/SKILL.md) shows how this skill fits with `wincc-operations` and `wincc-engineering`.

| Job | Do this |
|---|---|
| Look up an API or example | `read_manual.py --api <name>` for the page, `--example <name>` for example pages, `--member`, `--cfunc`, `--vba`, `--hmigo` for signatures (see Lookup Commands), then `--page N` to read the page |
| Generate VBS, C or VBA code | Follow the workflow in [code recipes](references/code-recipes.md); copy the manual's pattern, label the evidence, list what is unverified |
| Support `wincc-engineering` | When its executor lacks the operation, use the [grafexe bridge](references/grafexe-bridge.md) to find the example and report the boundary |

## How to Use This Skill
- **Requires uv, not Python.** Install uv if `uv --version` fails ([how, and troubleshooting](references/source-manual.md#prerequisite-uv-no-python-install-needed)); everything else is restored by uv on the first run. Always run the reader as `uv run --script .\wincc-script-reference\scripts\read_manual.py <mode> ...`.
- **Look up first.** For any API, member, enum or example question, run the lookup commands below before answering, generating code, or probing a live editor. Do not search the `.tsv` tables by hand when a mode exists, and read the page after the one cited when an example is expected there.
- Works without a WinCC installation and without an open project: lookups read only the bundled tables and, for page text, the local PDF in [manuals/](manuals/). It can be used before, during or after a WinCC session; see the [session workflow](../wincc-operations/references/project-session-workflow.md).
- Ask a concrete question such as "VBS action 怎么读标签", "C 全局动作为什么没运行", or "VBA 如何批量改画面对象".
- First classify the task as Runtime VBS, Runtime ANSI-C, or configuration-time VBA. A task that attaches a Runtime script to an object needs both the script and its configuration boundary.
- Read the matching focused reference below before generating API-dependent code. For a member not covered there, use [the local manual lookup](references/source-manual.md); a chapter page range alone is not a verified signature.
- The chapter index mirrors the manual's three parts. Keep conceptual summaries separate from exact API contracts. Do not infer a signature, event key, enum number, or parameter type from a similarly named member.
- Distinguish configuration-time VBA from Runtime VBS/C before proposing code.

## Lookup Commands

All table lookups read the bundled `.tsv` files and never scan the PDF. They find where something is documented; read the cited page (`--page N`) before relying on a signature. Details and limits: [source-manual.md](references/source-manual.md).

| Need | Command |
|---|---|
| Where a topic, member, property or function is documented (printed index) | `read_manual.py --api <name> [--area ...]` |
| Which section covers a topic | `--toc <title>` (354 bookmarks with page ranges) |
| Example code, by API name, title word or the manual's example ID (`VBS104`, `VBA65`, `HMIGO_003`) | `--example <name> [--lang vbs\|c\|vba]` |
| Runtime VBS property, method or control attribute, and which object types have it | `--member <name> [--kind property\|method\|attribute]` |
| ScreenItem `Type` identifier or object type (`HMIRectangle`) | `--type <id or name>` |
| ANSI-C function signature, by name or description word | `--cfunc <name> [--section Geometry\|Color\|Font\|tag\|Alarm]` |
| Graphics Designer VBA event, method, property, object name or listing | `--vba <name> [--kind ...]`; `--vba-object <object>` for what an object page links to |
| Tag Management, Tag Logging, Text Library, Alarm Logging VBA (`HMIGO`) | `--hmigo <name>` |
| Read exact text of one to three pages, or search literal text in a page range | `--page N [--through M]`, `--find <text> --start A --end B` |
| Read the bundled `CCStartStop` project-management excerpt (physical pages 1–7 = printed 35–41) | `--ops --info`, `--ops --page N [--through M]`, or `--ops --find <text> --start 1 --end 7` (or override any PDF with `--pdf <path>`) |
| Read the bundled WinCC V8.2 JavaScript manuals (Global Script only; no TSV tables yet) | `--js-guide --info\|--page\|--find` (*Procedures & Actions V8.2*) or `--js-ref --info\|--page\|--find` (*JavaScript Reference V8.2*); see [js-v82-global-script.md](references/js-v82-global-script.md) for current PDF text-layer status |

## Exact Contracts by Topic

| Task or symbol | Read first |
|---|---|
| `HMIRuntime.Tags`, `Tag.Write`, `TagSet.Write`, tag error/readback semantics | [VBS tag I/O](references/vbs-tag-io.md) |
| `HMIRuntime`, `Screens`, `Screen`, `ScreenItems`, `ScreenItem`, `Item`, `Layers`, `DataSet`, `Project` | [Runtime VBS object model](references/vbs-runtime-objects.md) |
| Common VBS properties and methods (`BackColor`, `Visible`, `Radius`, `ScreenName`, `Refresh`, ...) with types and pages | [Common VBS members](references/vbs-common-members.md) |
| `GetTagBit`, `SetTagBit`, `State`/`Wait`/`QC`, typed C writers | [ANSI-C tag I/O](references/c-tag-io.md) |
| `GetHeight`, `SetLeft`, `SetVisible`, `GetPropBOOL`, `SetPropChar`, `OpenPicture`, `lpszPictureName` | [ANSI-C picture-object functions](references/c-graphics-objects.md) |
| `HMIObjects`, `AddHMIObject`, `Find`, `Selection`, generic vs typed objects | [Graphics Designer VBA objects](references/vba-object-model.md) |
| VBA object names (ProgIDs), the 35 editor events, common methods, listing members | [VBA members, events and object names](references/vba-members-guide.md) |
| `Events`, `EventType`, `Actions.AddAction`, `SourceCode`, `Compiled`, `Prototype`; mouse actions on existing rectangles and the preview workflow | [VBA event actions](references/vba-event-actions.md) |
| Create or edit tags, Tag Logging archives, Text Library texts, Alarm Logging messages (`HMIGO`) | [VBA in other editors](references/vba-other-editors.md) |
| **WinCC V8.2 JavaScript** (new language, **Global Script only**, picture-independent tag I/O & Windows automation) | [JavaScript V8.2 (Global Script)](references/js-v82-global-script.md) |
| Write Runtime VBS, ANSI-C, or configuration-time VBA | [Code recipes](references/code-recipes.md) |
| `wincc-engineering` lacks the operation (dynamics, triggers, direct connections, tags) | [grafexe bridge](references/grafexe-bridge.md) |
| A signature, enum value or behavior none of the above covers | [Source identity and bounded PDF lookup](references/source-manual.md); label the result **unconfirmed** until the page is read |

### Evidence and execution rules
- Label evidence as **manual-confirmed**, **target-tested**, or **unconfirmed**. The focused references are manual-confirmed, not evidence of live WinCC execution.
- Preserve language, owning object, parameter order/types, enum names, script-body boundaries, and return/error semantics. Treat local COM observations as version-scoped evidence, not universal contracts.
- Source lookup is read-only and local. Do not upload the PDF, embed the full manual, or load thousands of pages into context.
- Do not use `AddAction`, object creation, script assignment, or project activation merely to discover an API on a live picture.
- Preview does not authorize modification. Before external automation, confirm the picture, complete object list, event semantics, tag dependencies, existing-action policy, and batch.
- This reference does not extend another skill's executor. If the fixed executor lacks event support, report that limitation instead of inventing fields or generating an unapproved replacement executor.
- Keep the skill name and folder synchronized as `wincc-script-reference`. Do not assume a different installed copy is identical.

## Core Decision Guide

### Choose the execution language first
| Need | Use | Runs in | Typical surface |
|---|---|---|---|
| Read/write Runtime tags or access Runtime picture objects | VBS | Runtime | Global Script procedures/actions or Graphics Designer actions |
| Call WinCC C functions/subsystems, including facilities such as reporting | ANSI-C | Runtime | Global Script functions/actions or picture C actions |
| **WinCC V8.2+ only**: read/write Runtime tags, run picture-independent cyclic/tag-triggered actions, or automate Windows apps (e.g. Excel, external programs, files/folders) | **JavaScript (V8.2+)** | Runtime (**Global Script only**) | Global Script procedures/actions only — **cannot** be used as picture-level scripts in Graphics Designer |
| Create/edit pictures and objects or automate Graphics Designer/Configuration Studio | VBA | Configuration environment | Global/project/picture VBA document |

VBS and C scripts can coexist in a project but cannot call one another. VBA is not a Runtime script. **JavaScript is new in WinCC V8.2 and is restricted to Global Script (picture-independent operations)** — confirm the target WinCC version is V8.2+ before proposing it. Do not choose a language only by syntax familiarity; choose by the WinCC version, object model, and lifecycle required.

### Separate reusable code from triggered work
- A VBS procedure/module or C function has no trigger; it holds reusable logic and is called by an action or another procedure/function.
- An action is started by its configured event, tag, timer, animation, or other supported trigger. Keep the trigger boundary explicit and make reusable logic callable separately.
- In C, distinguish a global action (runs on project computers) from a local action (runs only on its assigned computer). Confirm where a report, tag watch, or background task must execute.

### Decide scope and dependencies
1. Classify code as global, project-specific, picture-specific, local-computer, or project-wide.
2. For reusable procedures/functions, group related routines into modules/functions with the intended deployment scope.
3. Before copying to another project/computer, verify referenced tags, procedures/functions, DLLs, picture names, and Runtime startup configuration.
4. Do not assume independent Runtime script engines share globals. For VBS Global Script versus Graphics Designer actions, use a supported shared mechanism such as DataSet or internal WinCC tags when synchronization is required.

### Runtime workflow
1. Identify the exact trigger and whether the code is picture-dependent or picture-independent.
2. Verify Global Script Runtime is in the computer startup list for Global Script actions.
3. Reproduce in Runtime and inspect GSC Runtime/action status, activation interval, return value, and error text.
4. Add targeted Trace/printf output for control flow and tag values; use the debugger for step-through and breakpoints.
5. Check engine-specific caveats: VBS errors may not all surface in a dialog/trace; closing a picture does not necessarily stop a dynamic C script that still accesses picture objects.

## Chapter & Topic Index

The 38-chapter summary and topic cross-reference live in [references/chapter-index.md](references/chapter-index.md):
- **Part 1 — VBS (ch01–ch17)**: Runtime VBS overview, procedures/actions, CrossReference, global tags, diagnostics, VBS reference (pp. 128–1020), examples (pp. 1021–1063).
- **Part 2 — ANSI-C (ch18–ch31)**: C function/action types, Global Script startup, DLLs, diagnostics, ANSI-C API reference (pp. 1149–2064).
- **Part 3 — VBA (ch32–ch38)**: Configuration-time VBA in Graphics Designer, Configuration Studio, AddIns, VBA object model (pp. 2217–3212), `HMIGO` other editors (pp. 3213–3308).

## Supporting Files

Guides and contracts (read these; they are written, not generated):
- [references/source-manual.md](references/source-manual.md) — source identity, lookup tools and their limits, how the tables are built, tests
- [references/code-recipes.md](references/code-recipes.md) — verified VBS, C and VBA patterns, traps and manual inconsistencies
- [references/grafexe-bridge.md](references/grafexe-bridge.md) — executor gaps mapped to manual examples
- [references/vbs-tag-io.md](references/vbs-tag-io.md), [references/c-tag-io.md](references/c-tag-io.md) — Runtime tag contracts
- [references/vbs-runtime-objects.md](references/vbs-runtime-objects.md), [references/vbs-common-members.md](references/vbs-common-members.md) — Runtime VBS object model and common members
- [references/c-graphics-objects.md](references/c-graphics-objects.md) — ANSI-C picture-object functions
- [references/vba-object-model.md](references/vba-object-model.md), [references/vba-members-guide.md](references/vba-members-guide.md), [references/vba-event-actions.md](references/vba-event-actions.md) — Graphics Designer VBA objects, members, events and event actions
- [references/vba-other-editors.md](references/vba-other-editors.md) — the `HMIGO` class for Tag Management, Tag Logging, Text Library, Alarm Logging
- [references/js-v82-global-script.md](references/js-v82-global-script.md) — WinCC V8.2 JavaScript overview (Global Script only, picture-independent tag I/O & Windows automation) and V8.2 PDF lookup status
- [glossary.md](glossary.md), [patterns.md](patterns.md), [cheatsheet.md](cheatsheet.md) — terminology, implementation patterns, decision tables

Lookup tables (generated from the PDF by the scripts in `scripts/`; query them with `read_manual.py`, do not load them whole):

| Table | Rows | Query | Built by |
|---|---|---|---|
| [api-index.tsv](references/api-index.tsv), [manual-toc.tsv](references/manual-toc.tsv) | 3,818 / 354 | `--api`, `--toc` | `build_api_index.py` |
| [examples-catalog.tsv](references/examples-catalog.tsv) | 1,184 pages | `--example` | `build_example_catalog.py` |
| [vbs-object-types.tsv](references/vbs-object-types.tsv) | 53 | `--type` | `build_object_types.py` |
| [vbs-members.tsv](references/vbs-members.tsv) | 1,433 | `--member` | `build_vbs_members.py` |
| [c-functions.tsv](references/c-functions.tsv) | 773 | `--cfunc` | `build_c_functions.py` |
| [vba-members.tsv](references/vba-members.tsv), [vba-object-members.tsv](references/vba-object-members.tsv) | 792 / 2,338 | `--vba`, `--vba-object` | `build_vba_members.py` |
| [vba-editor-functions.tsv](references/vba-editor-functions.tsv), [vba-editor-properties.tsv](references/vba-editor-properties.tsv), [vba-editor-enums.tsv](references/vba-editor-enums.tsv) | 38 / 120 / 119 | `--hmigo` | `build_vba_editors.py` |

## Scope & Limits
This skill is a synthesized reference to the 09/2024 WinCC V8.1 scripting manual. It is not a substitute for the complete Siemens help, safety instructions, or version-specific validation. Verify exact object members, function signatures, parameter types, compatibility, and behavior against the linked topic/page in the original manual and the installed WinCC version. Do not assume later WinCC releases behave identically.

**Reference enrichment**: 2026-10-10 (focused contracts) and 2026-10-14 (lookup tables, guides), checked against the local 3,362-page PDF, document A5E54073212-AA. The focused contracts and guides were read from the cited pages. The lookup tables are extracted automatically from the PDF text layer: they locate pages and give signatures, but have known gaps (listed in [source-manual.md](references/source-manual.md)), and diagrams were not extracted. Treat a table row as a pointer and read the page before relying on a detail.
