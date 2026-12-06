# 3.6.2 VBA in Other WinCC Editors

**Manual pages**: 3213–3308

## Core Idea
The manual documents VBA access beyond Graphics Designer for selected Configuration Studio editors. Each editor has its own supported object model and configuration scope.

## Navigation Map
- Tag Management: starts p. 3215
- Tag Logging: starts p. 3231
- Text Library: starts p. 3274
- Alarm Logging: starts p. 3291

## Use
Identify the target editor first, then read its section and verify the exact interface in the installed V8.1 environment. Do not assume the Graphics Designer object model applies to these editors, or that all editor operations are exposed.

All four editors are driven through one class, `HMIGO` (`Dim obj As New HMIGO`), not through the Graphics Designer object model. Functions, object properties and enumerations are in [vba-other-editors.md](../references/vba-other-editors.md); query them with `read_manual.py --hmigo <name>`.
