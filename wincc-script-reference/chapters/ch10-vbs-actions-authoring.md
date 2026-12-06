# 1.10 Creating and Editing Actions

**Manual pages**: 67–94

## Core Idea
A VBS action binds Runtime code to a trigger. Action authoring therefore includes both the code and the event/tag/timer/animation configuration that causes it to run.

## Authoring Checklist
1. Choose the owning editor and target object/project.
2. Create the action and keep trigger-specific work clear.
3. Select and configure the appropriate trigger; verify tag references and interval/event semantics in the WinCC UI.
4. Call reusable procedures rather than duplicating substantial logic.
5. Save, test in Runtime, and inspect diagnostics.

The manual covers animation, timer, and tag triggers, editing/deleting triggers, action metadata, password protection, saving, and renaming. It does not make VBS actions equivalent to ANSI-C local/global actions.

**Reference**: trigger procedures start on printed page 82; timer and tag setup are on pages 89–90.
