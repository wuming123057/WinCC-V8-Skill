# 2.12 Creating and Editing Functions

**Manual pages**: 1100–1113

## Core Idea
A C function is a reusable unit without a trigger. Choose project, standard, or internal function according to ownership and editability; invoke it only from documented supported contexts.

## Authoring Loop
1. Select the appropriate function category and create/edit the function.
2. Keep its interface explicit; consult the V8.1 function/type reference for exact declarations.
3. Use internal functions as supplied; avoid editing standard functions unless there is a backup/upgrade plan.
4. Compile, save, and test each call site.
5. For functions from external sources, validate dependencies, headers, DLL compatibility, and deployment.

**Reference**: function authoring and compile/save workflow are pp. 1100–1113.
