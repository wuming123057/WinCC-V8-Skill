# 2.9–2.10 Global C Tags and DLLs

**Manual pages**: 1077–1080

## Global C Tags
A global C tag is declared at function-file scope before a function definition. The manual states it is visible to functions/actions in Runtime and created when Runtime starts. Use this only for state whose lifetime/scope matches that Runtime model; do not treat it as cross-computer shared state.

## DLL Functions
WinCC can expose functions from DLLs by adding the required declaration/pragmas before the function or action. The manual's example begins with:

```c
#pragma code("<Name>.dll")
```

Treat the DLL name, declaration, calling convention, architecture, deployment location, and dependencies as installation-specific. Verify the complete documented declaration and test on the actual Runtime computer; this short chapter summary is not a DLL ABI recipe.
