# 3.5 AddIns

**Manual pages**: 2205–2216

## Core Idea
Graphics Designer AddIns package application-specific code in a DLL and expose additional functions after registration/loading. They support reusable extensions across configuration workstations.

## Operational Path
1. Confirm the AddIn is built for the supported host/runtime and prerequisites are installed.
2. Register the DLL as documented for its technology; the manual gives `regsvr32` as an example for registered components.
3. Use the Graphics Designer AddIn Manager to load/unload it or enable startup loading.
4. Validate behavior and dependencies on every workstation.

Treat DLL registration and binary provenance as security-sensitive; use only trusted, version-compatible AddIns.
