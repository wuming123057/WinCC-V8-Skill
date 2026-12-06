# 1.5 Multiple Use of Procedures and Actions

**Manual pages**: 26–28

## Core Idea
Reusable VBS procedures can be standard (available to projects on the computer) or project-specific; VBS actions remain associated with their defining project. Deployment must include the containing module and dependencies.

## Transfer Checklist
- Copy a procedure's containing `.bmo` module, not an isolated procedure.
- Global Script actions are stored separately (`.bac`); actions authored in Graphics Designer belong to the picture and travel with that picture.
- A copied action may need to be opened/saved or Runtime/editor refreshed before it is available as expected.
- Verify every referenced tag and called procedure exists on the target. Missing procedures cause Runtime errors; unavailable tags can prevent execution.

## Connects To
See [modules and procedures](ch03-vbs-modules-procedures.md) and [procedure authoring](ch09-vbs-procedures.md).
