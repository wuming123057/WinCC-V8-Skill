# 3.2 Using VBA in WinCC

**Manual pages**: 2066–2074

## Core Idea
VBA executes during configuration and can be organized as global, project-specific, or picture-specific code. The storage location controls reuse and available references.

## Scope Map
- **Global**: `GlobalTemplateDocument`, stored in local `@GLOBAL.PDT`; intended for projects on that computer.
- **Project**: `ProjectTemplateDocument`, stored as `@PROJECT.PDT` in the project; available to its pictures and can reference global template code.
- **Picture**: `This Document`, stored with the picture PDL; can use project-level procedures.

Picture-specific VBA executes before project-specific VBA. Avoid duplicate macro names that make behavior depend on this precedence. Export/import can move code, but external library references may need to be re-established on the destination computer.
