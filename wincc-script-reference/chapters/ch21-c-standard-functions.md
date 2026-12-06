# 2.4 Characteristics of Standard Functions

**Manual pages**: 1071–1072

## Core Idea
Standard functions are WinCC-supplied functions available across projects on the local computer. The manual allows editing/protection, but warns that modified standard functions can be replaced during reinstall or upgrade.

## Operational Rule
- Prefer project functions for project-specific logic.
- If a standard function must be changed, preserve a controlled backup and compare/reapply after maintenance.
- Verify its supported call contexts and installed version before depending on it.

**Manual detail**: standard functions reside under the WinCC installation `\aplib` subdirectories and use `.fct` files.
