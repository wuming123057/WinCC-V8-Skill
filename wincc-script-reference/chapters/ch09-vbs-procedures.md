# 1.9 Creating and Editing Procedures

**Manual pages**: 48–66

## Core Idea
Procedures are reusable VBS code stored in modules. Choose project or standard scope based on who must use the procedure and how it will be deployed.

## Authoring Workflow
1. Create/select the intended project or standard module.
2. Define a procedure with a clear responsibility and stable interface.
3. Add module information and, where justified, password protection.
4. Save and confirm the procedure appears in the intended module/navigation scope.
5. Call it from an action or another procedure; verify its module is loaded at Runtime.

## Maintenance
- Project procedures travel with the project; standard procedures are computer-level and need deliberate backup during WinCC reinstall/upgrade.
- Keep related routines together but account for module load time.
- Rename only after checking references.

**Reference**: “How to Write Procedure Codes” begins on printed page 54; standard/project behavior is on page 57.
