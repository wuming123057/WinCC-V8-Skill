# 1.8 VBScript Editors

**Manual pages**: 33–47

## Core Idea
VBS can be authored centrally in Global Script or in Graphics Designer for picture/object actions. The editor is part of the execution-scope decision, not merely a UI preference.

## Choose the Editor
- **Global Script**: picture-independent procedures/actions and shared project logic.
- **Graphics Designer**: actions attached to graphic-object properties/events and picture-dependent behavior.
- Menus/toolbars have their own configuration and update lifecycle; some changes only take effect after picture/configuration reload or Runtime restart, as specified by the manual.

## Editing Notes
The chapter covers editor windows, toolbars, action/procedure deletion, and navigation. Before removing code, inspect call sites and triggers; after moving code, verify module and picture ownership.

## Connects To
See [authoring procedures](ch09-vbs-procedures.md), [authoring actions](ch10-vbs-actions-authoring.md), and [Runtime diagnostics](ch13-vbs-diagnostics.md).
