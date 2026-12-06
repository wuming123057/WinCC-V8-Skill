# 1.4 Actions

**Manual pages**: 23–25

## Core Idea
A VBS action is started by a trigger: an object event, tag change, timer, animation, or another supported Runtime event. A procedure is not independently triggered; actions call procedures to reuse logic.

## Design Checklist
1. Identify whether the action is picture-bound or configured in Global Script.
2. Choose the trigger whose semantics match the requirement; verify what change/event causes execution.
3. Keep action code focused on trigger-specific inputs and orchestration; move repeated logic into a procedure.
4. Check Runtime activation and action dependencies before testing.

## Important Scope Note
The manual distinguishes VBS actions from ANSI-C local/global actions. Do not transfer the C local/global terminology to VBS without checking the specific editor and Runtime semantics.

## Connects To
See [authoring and trigger types](ch10-vbs-actions-authoring.md), [Runtime activation](ch11-vbs-runtime-startup.md), and [diagnostics](ch13-vbs-diagnostics.md).
