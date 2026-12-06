# 2.8 Adding Global Script Runtime to Startup

**Manual page**: 1076

## Core Idea
Global Script actions will not execute in Runtime unless the Global Script Runtime application is enabled in the target computer's startup list. The manual distinguishes this from function availability.

## Verify
1. Open the Computer editor in WinCC Configuration Studio.
2. Select the target computer and inspect its Runtime startup applications.
3. Enable Global Script Runtime where the actions are expected to execute.
4. Restart/test Runtime and inspect the action in GSC Runtime.

Check every relevant project computer, particularly when global actions are involved.
