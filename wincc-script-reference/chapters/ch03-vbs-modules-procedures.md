# 1.3 Modules and Procedures

**Manual pages**: 19–22

## Core Idea
A procedure centralizes code used in multiple places; a module groups related procedures. Runtime loads the module containing a called procedure, so module organization affects both maintainability and loading cost.

## Design Rules
- Group by a meaningful boundary such as a system/picture area or reusable function family.
- Avoid loading many modules for one picture and avoid an unnecessarily large module; both can increase loading time.
- Procedures have no trigger. Call them from actions or other procedures.
- Standard procedures are computer-wide; project procedures belong to one project and travel with its project module.
- Protect modules with a password only when the deployment/security requirement calls for it; retain the source according to local change-control policy.

## Failure Checks
If a procedure cannot be resolved after copying, verify that its containing `.bmo` module is in the correct standard/project location and refresh the Global Script navigation view or restart the editor. Confirm all referenced tags exist at the destination.

## Connects To
See [cross-project reuse](ch05-vbs-reuse.md) and [procedure authoring](ch09-vbs-procedures.md).
