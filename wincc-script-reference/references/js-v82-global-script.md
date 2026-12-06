# JavaScript in WinCC V8.2 (Global Script Only)

> [!IMPORTANT]
> - **Version boundary**: JavaScript is a **new programming language introduced in WinCC V8.2** (in addition to ANSI-C and VBScript). Do **not** propose JavaScript for WinCC V8.0 or V8.1 targets.
> - **Scope boundary**: **JavaScript can currently only be used in Global Script** (picture-independent procedures and actions). It is **not** available for Graphics Designer picture-level object events or picture property dynamics; use VBS or ANSI-C for picture-dependent scripts, and VBA for configuration-time Graphics Designer automation.

## Capabilities & Use Cases (WinCC V8.2)

JavaScript provides a programming interface in WinCC Runtime for tag access and picture-independent operations:

1. **Tag access (WinCC Runtime)**
   - Read and write tag values (for example, reading or setting controller values and setpoint specifications).
2. **Picture-independent Global Script actions**
   - Triggered cyclically or by tag value changes (for example, daily export of values to a Microsoft Excel workbook).
3. **Customizing the Microsoft Windows environment**
   - Uses automation objects in the user environment to:
     - Transfer data to other applications such as Microsoft Excel.
     - Launch external applications from WinCC.
     - Create files and folders.

## Official Siemens Online References (WinCC V8.2 — Online-Only Docs)

> [!NOTE]
> **WinCC V8.2 documentation is published online-only** at [WinCC V8 Online Documentation](https://docs.wincc.siemens.cloud/) (unlike V8.1, there is no standalone Siemens offline PDF manual for V8.2). Use the official online portal as the primary authoritative source for all WinCC V8.2 features, including JavaScript:

- [WinCC V8 • WinCC V8 (Portal Root)](https://docs.wincc.siemens.cloud/)
- [JavaScript for Creating Procedures and Actions • WinCC V8](https://docs.wincc.siemens.cloud/r/Hw4ctqXr_ASHEztscEZYdg/fAqPigOueDmmC72xifHP0w)
- [Description HMIRuntime (JavaScript) • JavaScript Reference • WinCC V8](https://docs.wincc.siemens.cloud/r/IeSoBPE~hCmP0FC0aLEzGQ/Tudw8rBVuP6jO83Pskp95g)

## Local V8.2 PDF Exports & Lookup Status

`read_manual.py` supports `--js-guide` and `--js-ref` if complete text-layer local PDF exports are placed in [manuals/](../manuals/):

| Manual | Selector | Local PDF status (checked 2026-12-06) |
|---|---|---|
| `JavaScript for Creating Procedures and Actions V8.2.pdf` | `--js-guide` | **Not bundled** (the earlier 6 MiB truncated/corrupted export was removed); use the [Siemens online docs](https://docs.wincc.siemens.cloud/r/Hw4ctqXr_ASHEztscEZYdg/fAqPigOueDmmC72xifHP0w) or supply a complete PDF with `--pdf`. |
| [JavaScript Reference V8.2.pdf](../manuals/JavaScript%20Reference%20V8.2.pdf) | `--js-ref` | **22 pages, image-only (0/22 pages with extractable text)**; `--info` works, while `--page` / `--find` require an OCR/text-layer PDF or the [Siemens online docs](https://docs.wincc.siemens.cloud/r/IeSoBPE~hCmP0FC0aLEzGQ/Tudw8rBVuP6jO83Pskp95g). |

### Lookup commands (once complete text-layer PDFs are in place)

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --js-guide --info
uv run --script $reader --js-guide --page 1 --through 3
uv run --script $reader --js-ref --info
uv run --script $reader --js-ref --find 'Tags' --start 1 --end 22
```

## Evidence & Authoring Rules

- The bundled TSV lookup tables (`--api`, `--member`, `--cfunc`, `--vba`, `--hmigo`, `--example`) index the **WinCC V8.1 VBS/ANSI-C/VBA manual only** and do not cover V8.2 JavaScript.
- Do **not** guess WinCC V8.2 JavaScript API signatures, object names, or WinCC Unified JS idioms (`HMIRuntime.Tags.SysFct`, etc.) without verifying them in the WinCC V8.2 *JavaScript Reference* manual or installed V8.2 help; label any unverified JS API detail as **unconfirmed**.
- `wincc-engineering` does **not** automate Global Script (VBS, C, or JavaScript); hand back reviewed scripts for operator entry in the WinCC V8.2 Global Script editor.
