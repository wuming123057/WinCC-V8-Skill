# 2.2 Creating Functions and Actions

**Manual pages**: 1066–1069

## Core Idea
C functions have no trigger and can be reused by actions and supported WinCC editors. Actions are activated by a trigger and carry the Runtime execution boundary.

## Type Selection
| Type | Ownership/availability | Notes |
|---|---|---|
| Project function | Current project | User-created reusable function |
| Standard function | Installed WinCC environment, shared across projects on the computer | User-modifiable; preserve changes before upgrade/reinstall |
| Internal function | Built-in | Not user-editable/renamable |
| Local action | Assigned computer | Runs only there; requires Global Script Runtime |
| Global action | Project computers in client-server project | Runs across the project scope |

Confirm the specific function's supported call contexts in the manual before using it from a given editor.
