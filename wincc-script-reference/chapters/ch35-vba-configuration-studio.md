# 3.4 VBA in the WinCC Configuration Studio

**Manual pages**: 2194–2204

## Core Idea
Configuration Studio supports a VBA interface for accessing supported editors and automating configuration data operations, including create/change/delete operations described by the editor object model.

## Safe Use
- Confirm that the target editor and item are exposed by the V8.1 automation interface.
- Use the chapter's example as a starting point, not as a guarantee that every editor exposes identical members.
- Test changes against a project copy and validate the resulting configuration in the editor.
- Keep automation idempotent or make duplicate creation detectable before rerunning.

**Reference**: pp. 2194–2204.
