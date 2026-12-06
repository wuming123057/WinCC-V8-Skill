# 3.6.1 VBA Graphics Designer Object Model

**Manual pages**: 2217–3212

## Core Idea
This is the detailed VBA object-model reference. Resolve members from the documented object hierarchy rather than guessing names from the editor UI.

## Navigation Map
- ActionDynamic: p. 2219
- HMIObjects: p. 2222
- Languages: p. 2224
- Events: pp. 2225–2262
- Methods: pp. 2263–2409
- Objects and lists: pp. 2410–2665
- Properties: pp. 2666–3212

## Naming Warning
The manual omits the `HMI` prefix in some descriptive headings; code may still require it. It gives `HMISymbolLibrary` as an example. Verify the exact class/member spelling, parameter types, and valid object context in the reference before writing automation.

## Exact Event/Script Contracts

Object creation, search, selection and generic versus typed objects: [Graphics Designer VBA objects](../references/vba-object-model.md) (`HMIObjects`, `AddHMIObject`, `Find`, `Selection`, pp. 2125-2133, 2286). Every member, event and VBA object name: [VBA members guide](../references/vba-members-guide.md) and `read_manual.py --vba <name>`.

Read [VBA event actions](../references/vba-event-actions.md) for:

| Member | Source page(s) |
|---|---|
| `HMIEvent.Actions.AddAction(HMIActionCreationType)` and named C/VBS/direct-connection choices | 2278 |
| `HMIActions`, including multiple actions on an event | 2415-2416 |
| `HMIEvents`, object versus property event indices | 2497-2499, 2168 |
| `EventName` and `EventType` | 2809-2811 |
| `HMIScriptInfo`, C and VBS action ownership | 2604-2606 |
| `Compiled`, read-only compilation result | 2773-2774 |
| `Prototype`, generated function heading | 3001 |
| `ScriptType`, read-only language type | 3023 |
| `SourceCode`, body only for both C and VBS | 3043-3044 |

Do not use internal-only `ActionType` (p. 2667) as an action-creation enum. Exact enum numbers and unverified string event keys still require installed type-library/help evidence.

The original navigation remains valid for APIs outside this focused subset; use [bounded manual lookup](../references/source-manual.md), not a broad keyword scan of summaries. Find a member's page with `read_manual.py --api <name> --area vba-reference`; the index context shows the group (`Properties`, `Methods`, `Events`, `Objects`, `Lists`), so `--api Left` separates the property from other uses.
