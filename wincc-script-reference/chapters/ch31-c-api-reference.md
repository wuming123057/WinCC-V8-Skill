# 2.15 ANSI-C Function Descriptions

**Manual pages**: 1149–2064

## Core Idea
This is a large C API catalog. Use it for exact V8.1 function signatures, valid contexts, descriptions, examples, enumerations, and structure layouts; do not substitute similarly named APIs from another WinCC release.

## Navigation Map
- Standard functions: pp. 1149–1356 (Alarm, Graphics, Options, Report, UserArc, WinCC, Windows, obsolete functions).
- Internal functions: pp. 1357–1950 (allocate, C library, graphics, tag, WinCC groups).
- Examples: pp. 1951–2036.
- Enumerations/lists: pp. 2037–2047.
- Structure definitions: pp. 2048–2064.

## Lookup Checklist
Confirm parameter type/order, return value, ownership/category, call context, obsolete status, and required headers/includes. Use `lpszPictureName` details at p. 1149 when picture addressing is involved.

## Focused Contracts
- [Typed Runtime tag I/O](../references/c-tag-io.md): basic binary reads, binary/numeric writes, State/Wait distinctions and return-status limits.
- [Picture-object functions](../references/c-graphics-objects.md): `lpszPictureName`, the Geometry, Color, Fill, Flash, Font, State, Pictures and Focus families, `GetProp...`/`SetProp...`, `OpenPicture`. Any signature: `read_manual.py --cfunc <name>`.
- [Source lookup](../references/source-manual.md): exact signatures outside this subset require the local PDF or installed help.
- [VBA event actions](../references/vba-event-actions.md): `SourceCode` takes a C body, not the full generated function.

GetTag behavior: pp. 1820-1823; `GetTagBit`: p. 1880; SetTag behavior: pp. 1890-1891; `SetTagBit`: p. 1928; status codes: p. 2048. A TRUE SetTag return does not alone prove successful process writing.

Find any other function's page with `read_manual.py --api <name> --area c-standard-functions` or `--area c-internal-functions` (see [source lookup](../references/source-manual.md#printed-index-and-bookmark-tables)). Library functions listed with the shared range `1359-1449` need a bounded `--find` inside that range.
