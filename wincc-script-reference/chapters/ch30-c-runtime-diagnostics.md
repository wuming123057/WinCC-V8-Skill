# 2.14 Runtime Behavior of Actions

**Manual pages**: 1137–1148

## Core Idea
Use runtime observability rather than inferring action execution from the editor: GSC Runtime exposes action state/timing/return/error details, while GSC Diagnose presents Trace/`printf` output in call order. The manual also names `apdiag.exe` as a diagnostic tool.

## Workflow
1. Put GSC Runtime and GSC Diagnose windows in a diagnostic process picture and open it in Runtime.
2. Inspect action status, activation interval, return value, start/next-start times, and error.
3. Add targeted `printf` calls (including useful tag values) and follow the call path in GSC Diagnose.
4. Compare local/global assignment, trigger, and Runtime startup state.

## Object Lifetime Warning
A dynamic C script accessing picture objects may not stop automatically when the picture closes. Further object access/string processing can fail; review action lifetime and object validity.
