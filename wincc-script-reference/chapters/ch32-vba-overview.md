# 3.1 Automated Configuration

**Manual page**: 2065

## Core Idea
VBA automates WinCC configuration, primarily by extending Graphics Designer and supported Configuration Studio editors. It is not the Runtime language for tag/object dynamics.

## Suitable Work
Use VBA to automate repeated design-time edits, create/edit pictures and objects, configure editor behavior, and access supported automation interfaces. Use VBS/C when the intended behavior must execute in Runtime.

## Decision Gate
If the change must persist in the configured project, investigate VBA and the editor's object model. If it must react during Runtime, choose VBS or C based on required WinCC interfaces.
