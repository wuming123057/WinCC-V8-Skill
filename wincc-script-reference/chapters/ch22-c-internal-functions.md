# 2.5 Characteristics of Internal Functions

**Manual pages**: 1073

## Core Idea
Internal functions are built-in WinCC functions. They have no trigger and can be called from supported functions/actions, but users cannot create, edit, or rename them.

## Use
Treat the installed WinCC V8.1 function reference as authoritative for signatures and availability. If behavior needs customization, wrap a supported internal function in a project function rather than attempting to modify the built-in implementation.

**Manual detail**: internal functions use `.icf` files and reside in WinCC installation `\aplib` subdirectories.
