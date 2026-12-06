# Glossary

- **Action** — Triggered Runtime script unit; unlike a function/procedure, it has a configured start condition.
- **ANSI-C action** — Runtime C script started by a trigger; may be local or global.
- **Channel method** — Method exposed by a WinCC channel for use through the configured channel interface.
- **CrossReference** — WinCC feature for finding tag/picture references; C actions require the documented declaration sections for recognition.
- **DataSet** — WinCC object named by the VBS section as one option for synchronization across independent Runtime script areas.
- **Global action (C)** — Action executed on all project computers in a client-server project.
- **Global Script** — WinCC editor/runtime subsystem for project-independent-of-picture functions/actions; Runtime component must be started for its actions.
- **Global tag (VBS)** — Tag declared for use by VBS procedures/actions, subject to module-loading and execution-area rules.
- **GSC Diagnose / GSC Diagnostics** — Runtime diagnostics window that displays script trace output in execution order.
- **GSC Runtime** — Runtime window for inspecting and controlling Global Script actions and their status.
- **Local action (C)** — Action executed only on its assigned computer.
- **Module (VBS)** — File grouping related procedures; loading modules has Runtime performance implications.
- **Project function/procedure** — Reusable code available only within its WinCC project.
- **Standard function/procedure** — Installed shared code available across projects on the local computer; back up modifications before upgrade/reinstall.
- **Trigger** — Event, tag, timer, animation, or other configured condition that starts an action.
- **VBA** — Configuration-time automation language for Graphics Designer and supported Configuration Studio editors.
- **VBS / VBScript** — Runtime scripting language with WinCC interfaces to tags and graphical Runtime objects.

## Language and lifecycle distinctions
- **Function/procedure**: reusable code, no trigger of its own.
- **Action**: triggered execution unit.
- **VBA**: runs in configuration tools, not WinCC Runtime.
- **VBS and C**: Runtime code; they coexist but are not mutually callable.
