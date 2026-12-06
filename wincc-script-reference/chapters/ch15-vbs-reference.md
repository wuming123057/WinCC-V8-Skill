# 1.15 VBS Reference

**Manual pages**: 128–1020

## Core Idea
This is the VBS Runtime object/API catalog, not a single workflow. Use it to verify the exact object, list, property, method, or supported object type required by a script.

## Navigation Map
- Objects/lists and Runtime objects: pp. 130–171 (Alarm, DataItem/DataLogs, HMIRuntime, Screen/ScreenItems, Tag/Tags, and related collections).
- ScreenItem object types: pp. 172–362 (standard, smart, Windows, tube, controls, customized, group objects).
- Properties: pp. 363–884.
- Methods: pp. 885–1017.
- Database-related error appendix: p. 1018 onward.

## API Answer Rule
Before writing code, confirm the V8.1 member name, object ownership, parameter/return types, and whether it applies in Runtime/faceplate context. The manual notes that the Runtime object model may differ for faceplate types. Never invent a property because it seems intuitive.

## Focused Contracts
- [Runtime tag I/O](../references/vbs-tag-io.md): `Tag.Write [Value], [Writemode]`, default asynchronous mode, errors, readback caveats and the different `TagSet.Write` argument.
- [Runtime object model](../references/vbs-runtime-objects.md): `HMIRuntime`, `Screens`/`Screen`, `ScreenItems`/`ScreenItem`, `Item`, `Layers`, `DataSet`, `Project` with signatures, access codes and traps. ScreenItem `Type` identifiers: `read_manual.py --type <id or name>`.
- [Common properties and methods](../references/vbs-common-members.md): position, colour, fill, flash, text and font, shape, picture-window members and the common methods, with types and pages. Any other member: `read_manual.py --member <name>`.
- [Source lookup](../references/source-manual.md): read exact local pages before generating any other member signature.
- [VBA event actions](../references/vba-event-actions.md): attaching a VBS body to an object is configuration work, not a Runtime `HMIRuntime` operation.

Tag object: p. 165; Write method and modes: pp. 1010-1014. The detailed focused reference is manual-confirmed; this catalog's remaining ranges are navigation, not fully extracted contracts.

Find any other member's page with `read_manual.py --api <name> --area vbs-reference` (see [source lookup](../references/source-manual.md#printed-index-and-bookmark-tables)).
