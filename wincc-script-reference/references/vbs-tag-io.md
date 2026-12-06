# Runtime VBS: Tag Reads and Writes

**Evidence**: manual-confirmed, V8.1 09/2024, pp. 165 and 1010-1014. See [source lookup](source-manual.md). Examples below are compact original task examples, not live-tested scripts.

## Ownership and dependencies

`HMIRuntime.Tags("tagName")` returns a Runtime Tag object. This is not a VBA Graphics Designer configuration object, and obtaining a Tag object does not create a configured WinCC tag.

Confirm the tag exists, its type accepts the requested value, and writing is permitted. A tag's name matching an object's name is a project convention, not automatic binding. Define missing-tag policy before execution; do not silently create tags.

## Tag.Write contract

```vb
tag.Write [Value], [Writemode]
```

| Parameter | Meaning |
|---|---|
| `Value`, optional | Value to write; if omitted, uses the Tag object's `Value` property |
| `Writemode`, optional | `0` or omitted: asynchronous (default); `1`: synchronous |

Original preview for an object named `rect_02`:

```vb
HMIRuntime.Tags("rect_02").Write 1
```

This is the **script body**. The Graphics Designer event editor supplies the event procedure; configuration via `HMIScriptInfo.SourceCode` also accepts only the body, not `Sub ... End Sub`. See [VBA action configuration](vba-event-actions.md).

Use a literal tag name when generating one reviewed action per object. If names are generated dynamically, confirm the Runtime object's `ObjectName` member and escaping, and account for cross-reference visibility. Do not assume a VBA object and a Runtime event argument expose the same members.

### Error and completion semantics

- pp. 1010-1011: use `LastError` and `ErrorDescription` to inspect the call. `Value` retains the requested value even on failure.
- p. 1012: asynchronous writes update the tag image immediately but do not acknowledge successful PLC writing.
- p. 1012: `Value` is not necessarily the current process value; use `Read` to refresh it. Verify the exact Read mode in the manual when direct device readback is required.
- p. 1013: synchronous examples pass `Write value, 1`, or `Write , 1` after setting `Value`.
- Do not use the Tag object's initial `LastError = 0` or post-write `Value = 1` as proof of successful process writing.
- Choosing synchronous mode changes timing and can block a click action. Do not change the user's requested behavior merely to make verification easier.

Original error-aware asynchronous body:

```vb
Dim tag
Set tag = HMIRuntime.Tags("rect_02")
tag.Write 1
If tag.LastError <> 0 Then
    HMIRuntime.Trace "Write rect_02 failed: " & tag.LastError & " " & tag.ErrorDescription & vbCrLf
End If
```

This reports an observable call error; it does not certify PLC completion. For a process-write requirement, separately test the channel, device and fresh readback in a permitted test environment.

## TagSet is not a Tag.Write alias

For several tags, the TagSet API groups writes (pp. 1013-1014):

```vb
Dim tags
Set tags = HMIRuntime.Tags.CreateTagSet
tags.Add "rect_02"
tags.Add "rect_03"
tags("rect_02").Value = 1
tags("rect_03").Value = 1
tags.Write
```

Set values on the individual members first. `TagSet.Write` does **not** take a common value argument. Its optional argument is the write mode: `tags.Write 1` means synchronous mode, not "set every tag to 1". Do not use this grouped example to replace independent per-object click actions.

## Completion checklist

1. Preview exact object-to-tag mapping and body.
2. Verify event binding separately from the script.
3. Check tag existence, type, permissions and call errors.
4. Inspect saved configuration and test Runtime behavior separately.
5. Report what was observed: compilation, in-memory configuration, persistence, tag image, or actual device result.
