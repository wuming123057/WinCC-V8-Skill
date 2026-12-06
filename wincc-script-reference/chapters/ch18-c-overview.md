# 2.1 Creating Functions and Actions with ANSI-C

**Manual pages**: 1065

## Core Idea
ANSI-C supports reusable functions and triggered Runtime actions. Actions perform background/picture-specific work when triggered; functions are called by actions or other WinCC facilities and do not have a trigger.

## Decide
- Use a function for reusable code with a callable interface.
- Use an action when execution must be initiated by a configured trigger.
- Select Global Script for centrally managed functions/actions; determine whether the action is global or assigned to one computer.
- Check the function's permitted call sites before relying on it in Dynamic Dialogs, Tag Logging, Alarm Logging, or other editors.

## Connects To
See [function/action distinction](ch19-c-function-types.md) and [Runtime diagnostics](ch30-c-runtime-diagnostics.md).
