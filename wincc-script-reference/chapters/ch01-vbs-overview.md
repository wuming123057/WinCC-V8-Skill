# 1.1 VBS for Creating Procedures and Actions

**Manual pages**: 13

## Core Idea
VBS makes the WinCC Runtime environment dynamic through reusable procedures and triggered actions, including picture-bound behavior and picture-independent work.

## Use This Chapter When
You need the VBS mental model before choosing an editor or implementation path. Treat this opening section as a map: editing, procedure/action authoring, Runtime activation, diagnostics, object model, and examples are expanded in later chapters.

## Decision Notes
- Runtime behavior belongs to VBS or C script, not configuration-time VBA.
- Separate reusable code from trigger-driven behavior: procedures hold reusable logic; actions provide the Runtime entry point.
- Identify whether the behavior belongs to an object/picture or to Global Script before choosing where to configure it.

## Connects To
- [VBS use and language boundaries](ch02-vbs-use.md)
- [Procedures and modules](ch03-vbs-modules-procedures.md)
- [Actions](ch04-vbs-actions.md)
- [Diagnostics](ch13-vbs-diagnostics.md)
