# 1.13 Diagnostics

**Manual pages**: 98–126

## Core Idea
Diagnose VBS Runtime behavior with multiple evidence sources: performance/system tags, GSC Runtime, GSC Diagnostics trace output, and a debugger. No single channel reports every script failure.

## Workflow
1. Check whether the action is scheduled/running and inspect VBS performance tags, especially pending-action queue counts.
2. Add focused `HMIRuntime.Trace(...)` output around branch points and tag values; inspect chronological output in GSC Diagnostics.
3. Use GSC Runtime to inspect Global Script action status and timing.
4. Use the debugger for breakpoints, stepping, and inspecting values.

## Caveats
The manual warns that some VBS Runtime errors are not shown through trace or an error dialog. Absence of a message is not proof of success. System tags include separate global/local requested-tag and queued-action counts; each queue can hold up to 20,000 pending entries.

**Reference**: debugger workflow begins on printed page 107; trace/system tags begin on pages 98–100.
