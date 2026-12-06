# 2.6 Characteristics of Local Actions

**Manual pages**: 1074

## Core Idea
A local C action has at least one trigger and executes only on its assigned computer. Use it when a task such as report printing must be constrained to a particular server/workstation.

## Runtime Checks
- Assign the intended computer explicitly.
- Ensure Global Script Runtime is in that computer's startup list.
- Confirm trigger and dependencies on that machine.

**Manual detail**: local actions use `.pas` files under the project's computer-specific `Pas` directory.
