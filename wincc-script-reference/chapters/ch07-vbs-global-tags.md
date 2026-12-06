# 1.7 Using Global Tags in VBS

**Manual pages**: 31–32

## Core Idea
VBS global tags are not a universal shared-memory area. Global Script and Graphics Designer actions, and even cyclic/tag-triggered versus event-triggered picture actions, can execute in independent Runtime areas.

## Runtime Rules
- In Graphics Designer, call the procedure that declares/contains the global tag from each relevant action category so the module is loaded in that Runtime area.
- In Global Script, activate a procedure from the defining module in a global action so Global Script Runtime loads the module.
- Do not infer shared state from the word “global”. For synchronization across independent areas, use a supported DataSet object or internal WinCC tags.

## Troubleshooting
If a tag appears undefined or stale, check which Runtime engine/action category owns the code, whether the defining module is loaded there, and whether synchronization is explicit.
