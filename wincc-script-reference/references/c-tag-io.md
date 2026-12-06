# Runtime ANSI-C: Typed Tag I/O

**Evidence**: manual-confirmed, V8.1 09/2024, pp. 1820-1823, 1880, 1890-1891, 1904-1905, 1928-1933 and 2048. See [source lookup](source-manual.md). This is a focused reference, not the entire C library.

## Choose the function by tag type

These are WinCC function signatures as documented, not declarations to paste into an action:

| Configured tag type | Signature | Page |
|---|---|---|
| Binary, read | `BOOL GetTagBit(Tag Tag_Name);` | 1880 |
| Binary, write | `BOOL SetTagBit(Tag Tag_Name, short int value);` | 1928 |
| Unsigned 8-bit, write | `BOOL SetTagByte(Tag Tag_Name, BYTE value);` | 1929 |
| Unsigned 32-bit, write | `BOOL SetTagDWord(Tag Tag_Name, DWORD value);` | 1932 |
| 32-bit floating point, write | `BOOL SetTagFloat(Tag Tag_Name, float value);` | 1933 |
| 64-bit floating point, write | `BOOL SetTagDouble(Tag Tag_Name, double value);` | 1931 |
| Binary, write with status | `BOOL SetTagBitState(Tag Tag_Name, short int value, PDWORD lp_dwstate);` | 1904-1905 |

`Tag_Name` identifies the configured WinCC tag. Do not use `SetTagBit` for every numeric tag merely because the desired value is 1. For signed integers, strings, raw data or other types, retrieve the corresponding exact member from [ch31](../chapters/ch31-c-api-reference.md) and the manual.

`GetTagBit` returns the tag value, not a success flag. A value of `FALSE` can mean a legitimate zero; use a suitable status/quality variant when validity matters.

## Family behavior

| Family | Read behavior | Write behavior |
|---|---|---|
| Plain `GetTagXXX` / `SetTagXXX` | Reads WinCC's tag image; first registration can cost more | Submits a write job and returns without waiting |
| `Wait` | Explicit AS read; takes longer | Waits for actual writing; timing depends on channel/AS |
| `State` | Returns status as well as value | Returns write-request status; completed-device statuses may not be available yet |
| `StateWait` | Direct read plus status | Waits and returns status |
| `QC` variants | Additional quality information where documented | Do not invent a similarly named write function; look up its contract |

pp. 1820-1823 describe registration and trigger-dependent behavior; p. 1820 requires a respective `GetTagXXXWait` function in callbacks. Do not generalize ordinary action reads to callback contexts.

pp. 1890-1891 distinguish request submission, waiting and status. Plain `SetTagBit` returning `TRUE` means the function completed without a function-level error, **not proof that the tag was written successfully** (p. 1928). `State` variants still require evaluation of the returned status; asynchronous status is not device-completion proof.

Original body preview for a confirmed binary tag:

```c
if (!SetTagBit("rect_02", 1))
{
    printf("SetTagBit rect_02: function call failed\r\n");
}
```

This body reports function-level failure only. Use the editor-generated C function prototype and required includes; do not copy a VBS `OnClick` prototype into C. When assigned through VBA `HMIScriptInfo.SourceCode`, omit the **outer** function header/braces; nested control-flow braces remain part of the body.

## Status handling

For `SetTagBitState`, provide a DWORD status location and inspect both the function return and the resulting status according to p. 2048. The documented status table includes no error (`0`), tag missing/unavailable (`2048`), access denied (`4096`) and channel timeout (`8192`). Read the full table and applicable function semantics before interpreting combinations.

Do not turn `FALSE`, access errors or unverified status into a success message. Do not treat queued success or tag-image readback as successful PLC writing.

## Authoring and verification

- Choose local/global/picture scope and event/tag/time trigger explicitly.
- Preserve the generated function signature and return type. A property dynamic and an event action do not necessarily have the same prototype.
- Follow [C action authoring](../chapters/ch29-c-actions.md) for CrossReference declaration sections when tags or pictures must be discoverable.
- Existing tags, channels, called functions and required includes are prerequisites; do not infer them from a body compiling.
- Validate compilation, configuration persistence and Runtime/process behavior independently. Do not activate Runtime or write production tags merely to test the reference.
