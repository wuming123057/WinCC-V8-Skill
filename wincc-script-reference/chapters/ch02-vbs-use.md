# 1.2 Using Visual Basic Script in WinCC

**Manual pages**: 14–18

## Core Idea
VBS is a Runtime programming interface for tags, graphical Runtime objects, and picture-independent actions. It is not the configuration-time language for permanently creating or editing pictures.

## Choose the Right Boundary
- Use VBS for Runtime tag reads/writes, object dynamics, event responses, language changes, and supported external automation scenarios.
- Use Global Script for project-level procedures/actions; use Graphics Designer for picture/object actions.
- VBS and ANSI-C may coexist, but neither script type can invoke the other.
- ANSI-C provides access to some WinCC subsystems that VBS does not expose in the same way; decide from the needed API surface.
- VBA runs in the configuration environment and is used to adapt/automate editors and persistent configuration.

## Caveats
- Windows Script Host automation objects may be created through `CreateObject`, but WinCC does not provide direct access to the WSH object itself; Windows-specific adaptations are not guaranteed by WinCC.
- VBS and C use different path escaping conventions. Verify literals in the language being used.

## Connects To
See [editor choice](ch08-vbs-editors.md), [VBA scope](ch33-vba-scope.md), and [C overview](ch18-c-overview.md).
