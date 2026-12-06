# 1.11 Activating Global Actions in Runtime

**Manual page**: 95

## Core Idea
Picture-independent Global Script actions need the Global Script Runtime application enabled in the Runtime computer's startup configuration. Picture-bound actions instead run through the picture Runtime path when the picture/event is active.

## Verify
- Confirm the action is in Global Script and its trigger is configured.
- Confirm Global Script Runtime is included in the target computer's startup list.
- Confirm the correct Runtime computer is being tested and inspect GSC Runtime for action state.

Do not confuse the ability to call a function with the startup requirement for executing a Global Script action.
