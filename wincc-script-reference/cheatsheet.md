# WinCC Scripting Cheatsheet

## Pick the language
| If the task needs… | Choose |
|---|---|
| Runtime tags or graphic Runtime objects | VBS |
| WinCC C function library or C action/subsystem integration | ANSI-C |
| Persistent design-time edits to pictures/objects or editor automation | VBA |
| Attach VBS/C to an object's Runtime event | VBA configuration model outside; VBS/C body inside |

## Pick the unit
| Need | Use |
|---|---|
| Reusable code with no trigger | VBS procedure/module or C function |
| Work started by event/tag/timer | Action |
| Shared VBS logic across pictures | Project/standard procedure in a module |
| Execute C work only on one machine | Local action |
| Execute C work across project computers | Global action |

## Before calling it done
- [ ] Preview and execution are separate; no AddAction/source assignment during read-only discovery.
- [ ] Existing actions and object-to-tag mapping were reviewed; no implicit overwrite or duplicate append.
- [ ] VBS SourceCode omits Sub/End Sub; C SourceCode omits function heading/outer braces.
- [ ] Object event and property event index semantics were not mixed.
- [ ] Successful compilation, saved configuration and Runtime behavior are reported separately.
- [ ] Trigger type and owning editor are correct.
- [ ] Global Script Runtime is enabled when Global Script actions require it.
- [ ] Runtime target machine and local/global scope are correct.
- [ ] Referenced tags, routines, picture names, and DLLs exist on the target.
- [ ] CrossReference declaration sections are valid for C actions.
- [ ] No shared-memory assumption crosses VBS Runtime execution areas.
- [ ] Behavior was tested in the intended WinCC V8.1 runtime/configuration environment.

## Diagnose in order
1. Is the action enabled and is its trigger actually firing?
2. Is the required Runtime application in the startup list?
3. Does GSC Runtime show the action status, interval, return value, or error?
4. Do targeted Trace/printf messages show the last reached point and relevant values?
5. Can the debugger reproduce it step by step?
6. Could picture close/reload or an independent script area explain stale/missing state?

## Reference navigation
- VBS objects/methods/properties/examples: manual pp. 128–1063; see ch15–ch16.
- ANSI-C function catalog and structures: pp. 1149–2064; see ch31.
- VBA Graphics Designer object model: pp. 2217–3212; see ch37.
- VBA in other editors: pp. 3213–3308; see ch38.
- These page numbers are physical PDF pages, which equal the printed pagination in the 09/2024 manual.
- Exact contracts: [VBS tag I/O](references/vbs-tag-io.md), [C tag I/O](references/c-tag-io.md), [Runtime VBS objects](references/vbs-runtime-objects.md), [common VBS members](references/vbs-common-members.md), [C picture functions](references/c-graphics-objects.md), [VBA event actions](references/vba-event-actions.md), [VBA members](references/vba-members-guide.md), [VBA other editors](references/vba-other-editors.md).
- Missing member or parameter: use the `read_manual.py` lookups listed in [SKILL.md](SKILL.md#lookup-commands), then read the page; do not guess.

## Common traps
| If you see... | Remember... |
|---|---|
| `tag.Write 1` | Single Tag: value 1, default asynchronous |
| `tagSet.Write 1` | TagSet: synchronous mode, not a common value |
| `SetTagBit` returns TRUE | Function-level result, not proof of PLC writing |
| `Events(1)` | Owner matters: object mouse click versus property change |
| Screenshot `AddAction(1)` | Use documented creation enum; numeric mapping is not established here |
| `script.Compiled = True` | Compilation only; not tag existence, persistence or Runtime validation |
| `ScreenItems("x")` in a Global Script action | Picture-action shortcut only; address objects through `HMIRuntime.Screens(...)` there |
| `ScreenItem.Type = "HMIRectangle"` | Not a rectangle-only filter: rounded rectangle maps to the same object-model type, and identifiers like `HMIBar` are shared |
| `CreateDynamic(...)` with a tag name | Does not create the tag; use the `HMIGO` class in Tag Management |
| Binary tag start value `True`/`False` in VBA | Use `0` or `1`; the boolean words raise an error |
| VBA object `PieSegment` vs Runtime `HMICircleSegment` | VBA ProgIDs and Runtime VBS type identifiers are separate lists |
