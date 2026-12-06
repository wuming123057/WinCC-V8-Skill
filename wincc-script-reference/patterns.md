# Patterns

## Classify before coding
**When to use**: At the start of a WinCC scripting change.
**How**: Identify lifecycle (configuration vs Runtime), target object model, execution scope, trigger, and dependencies; then choose VBA, VBS, or ANSI-C.
**Trade-offs**: Correct classification avoids unsupported cross-language calls and wrong lifecycle assumptions.

## Trigger thin, logic reusable
**When to use**: Logic is shared by multiple actions or pictures.
**How**: Put reusable work in a procedure/function; let a small action respond to the configured trigger and call it.
**Trade-offs**: Requires explicit dependency deployment and naming, but reduces duplication.

## Group VBS modules by loading boundary
**When to use**: Organizing many VBS procedures.
**How**: Group procedures by related picture/system function; avoid both many tiny modules and one oversized module. Consider which module an action causes Runtime to load.
**Trade-offs**: Better locality and startup performance can conflict with maximum reuse.

## Declare ANSI-C action references
**When to use**: CrossReference must find tags or pictures referenced by C action calls.
**How**: Populate the action's `WINCC:TAGNAME_SECTION` and `WINCC:PICNAME_SECTION` using the documented `#define` aliases; use those aliases in relevant WinCC calls.
**Trade-offs**: Boilerplate is required, but reference tracing becomes reliable.

## Synchronize through supported shared state
**When to use**: VBS actions in separate Runtime areas need to coordinate.
**How**: Do not rely on shared script globals. Use a supported DataSet object or internal WinCC tags, and account for independent action processing.
**Trade-offs**: State becomes explicit and observable; data ownership and update ordering still need design.

## Diagnose from runtime evidence
**When to use**: An action appears delayed, skipped, or faulty.
**How**: Check trigger configuration and Runtime startup; inspect action state/interval/return/error; add targeted `HMIRuntime.Trace(...)` in VBS or `printf` in C; step through with the debugger where available.
**Trade-offs**: Instrumentation adds noise and overhead; keep trace focused and remove or gate verbose output after diagnosis.

## Deploy with dependencies
**When to use**: Copying actions/functions/modules to another project or computer.
**How**: Transfer the correct unit (VBS module, C function/action, or containing picture), then verify tags, called routines, DLLs, startup list, and target computer scope.
**Trade-offs**: More checks up front prevent silent missing references and Runtime failures.

## Keep configuration automation separate
**When to use**: A request creates or edits design-time pictures/objects.
**How**: Use VBA in the appropriate global/project/picture document. Use VBS/C for Runtime behavior instead.
**Trade-offs**: Keeps persistent configuration changes out of Runtime-only scripts.

## Configure a reviewed Runtime script body
**When to use**: Add a VBS or ANSI-C action to an existing picture object.
**How**: Read [VBA event actions](references/vba-event-actions.md); inspect the target object/event and existing actions, verify tags, preview one complete batch, then create or update only the approved action. SourceCode receives the body, not the generated wrapper. Read back, inspect Compiled, and verify saving and Runtime separately.
**Trade-offs**: Preview/preflight costs more than blindly appending actions but avoids duplicate behavior, incorrect triggers and unapproved overwrites.

## Follow the contract back to its source
**When to use**: A chapter summary lacks a signature or parameter meaning.
**How**: Use [bounded local PDF lookup](references/source-manual.md), read the matched page and continuation, and record language, owner, types, return/error meaning and version. If extraction is ambiguous, inspect the page/help rather than guessing.
**Trade-offs**: Focused lookup preserves token budget without treating a page index as complete API evidence.
