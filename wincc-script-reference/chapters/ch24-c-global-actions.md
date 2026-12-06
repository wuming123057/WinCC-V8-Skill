# 2.7 Characteristics of Global Actions

**Manual pages**: 1075

## Core Idea
A global C action is trigger-driven and, in a client-server project, executes on all project computers. Choose it only when that distribution is intended; do not use it for work that must run once on a designated node.

## Deployment Checks
- Confirm the configured project computer scope and avoid duplicate side effects on multiple nodes.
- Ensure Global Script Runtime starts where the action must execute.
- Check referenced tags, functions, DLLs, and trigger state on each target.

**Manual detail**: global actions use `.pas` files in the Global Script action area.
