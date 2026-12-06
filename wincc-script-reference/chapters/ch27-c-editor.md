# 2.11 The Global Script Editor (ANSI-C)

**Manual pages**: 1081–1099

## Core Idea
Global Script is WinCC's editor for C functions/actions. The chapter documents editing, views, font settings, save-as, deleting items, headers, compilation, search, and printing.

## Reliable Edit Loop
1. Open the intended project/function/action in Global Script.
2. Preserve WinCC-generated headers and action framework.
3. Edit and compile using the editor's supported workflow.
4. Fix compile errors before testing Runtime behavior.
5. Save and verify the correct project/local/global item was changed.

The manual also describes project language/code-page settings. For non-ASCII strings, confirm the configured C-script language/code page rather than relying on the workstation's ambient locale.
