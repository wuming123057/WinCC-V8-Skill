# 1.16 Examples of VBScript

**Manual pages**: 1021–1063

## Core Idea
Use examples as configuration patterns, then adapt object names, tags, and Runtime assumptions to the target project. The manual groups WinCC-specific Runtime examples and general automation examples.

## Example Map
- WinCC: accessing graphic objects, object colors, language switching, Runtime/picture changes, Trace diagnostics, tag reads/writes, object-property writes, server actions, database backup, and controls.
- General: database connections, MS Automation, and starting external applications.

## Safe Adaptation
1. Identify the example's execution context and trigger.
2. Replace all sample names with verified project objects/tags.
3. Check security, permissions, and external-application support; Windows automation behavior is not universally guaranteed by WinCC.
4. Test in a non-production Runtime before deployment.

**Reference**: WinCC examples pp. 1021–1056; general examples pp. 1057–1063.

Condensed, verified patterns for object access, Trace, language and picture changes are in [code recipes](../references/code-recipes.md#runtime-vbs). Find any example page with `read_manual.py --example <name> --lang vbs` or by its ID (for example `VBS139`).
