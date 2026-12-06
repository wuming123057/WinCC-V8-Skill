# HMIGO Tag Batch

**Status: supported skill entry point; manual-confirmed contract (pp. 3213-3230), offline-tested against fakes only. The operator supplied `HMIGenObjects.HMIGO` as the ProgID; target execution is not yet verified.** The script is separate from the Graphics Designer executor: [scripts/New-WinCCTagBatch.ps1](../scripts/New-WinCCTagBatch.ps1). Its offline suite is [tests/New-WinCCTagBatch.Tests.ps1](../tests/New-WinCCTagBatch.Tests.ps1). Promotion to the supported script directory is not a claim of successful live testing; retain `-AcceptUnverifiedHmigo` for creation until that evidence exists.

It exists because the dynamics and scripts of [dynamics-connections.md](./dynamics-connections.md) and [event-actions.md](./event-actions.md) name tags but never create them. Picture configuration can precede tag creation; tags need to be resolved for Runtime operation, not as a prerequisite to editing a picture. Tag creation is configuration-time work through `HMIGO`, separate from Graphics Designer.

## Configuration Studio prerequisite and existing variables

Before any live read, preflight or creation, require `CCConfigStudio.exe` or `CCConfigStudio_x64.exe` to be running. If neither is present, stop before creating COM and ask the user to open Tag Management in the intended WinCC project. Do not launch or terminate the editor automatically. A process name proves neither project identity nor COM bitness: retain operator project confirmation and report COM registration errors.

Use `HMIGenObjects.HMIGO` by default; `-ProgId` is an explicit installation-specific override. Offline validation and `-WhatIf` do not require the process or COM.

Read existing variables without a manifest:

```powershell
.\scripts\New-WinCCTagBatch.ps1 -ListTags -ConfirmedProject 'DemoProject'
.\scripts\New-WinCCTagBatch.ps1 -ListTags -ConfirmedProject 'DemoProject' -Filter 'rect_*'
```

Run inside Windows PowerShell STA. This mode calls `ListTag`, then `GetTag`/`CloseTag` for each matching name, returning name, numeric type, connection, group and configured start value (not a Runtime value). It never calls `CreateTag` or `CommitTag`. It uses one HMIGO instance, stops on a read/close failure with a failed report, and releases COM. `ExistingTagCount` counts all listed names; `Results` contains matching records. An empty successful list differs from an error. It does not validate picture bindings or read PLC values.

## What It Does and Does Not Do

| Does | Does not |
| --- | --- |
| Validates a tag manifest offline (names, types, start values, duplicates) | Guess the HMIGO ProgID or any enum number |
| Read-only preflight: resolves enums from the HMIGO type library, lists existing tags and connections | Modify, overwrite or delete an existing tag |
| Creates new tags with `CreateTag`, optional `TagStart`, `CommitTag`, `CloseTag`, then reads each back with `GetTag` | Create connections, set group properties beyond the name, change the data type of an existing tag, or touch Tag Logging, Text Library and Alarm Logging |
| Stops at the first failure and reports what was attempted | Roll back: a failed batch leaves earlier tags, and the failed one is closed but not deleted |

## Optional registration diagnostics

The manual says the class is `HMIGO` in `HMIGenObjects.dll` ("HMI GeneralObjects 1.0 Type Library"), but prints no ProgID. The operator supplied `HMIGenObjects.HMIGO`. If registration or bitness fails, this optional snippet reads the registry; do not guess another class or silently fall back.

```powershell
foreach ($hive in 'HKLM:\SOFTWARE\Classes\CLSID', 'HKLM:\SOFTWARE\Classes\WOW6432Node\CLSID') {
    if (-not (Test-Path $hive)) { continue }
    foreach ($key in Get-ChildItem $hive) {
        $server = Get-ItemProperty -Path (Join-Path $key.PSPath 'InprocServer32') -ErrorAction SilentlyContinue
        if ($null -eq $server -or "$($server.'(default)')" -notlike '*HMIGenObjects*') { continue }
        $progId = Get-ItemProperty -Path (Join-Path $key.PSPath 'ProgID') -ErrorAction SilentlyContinue
        [pscustomobject]@{
            Hive    = $hive
            Clsid   = $key.PSChildName
            ProgId  = if ($progId) { $progId.'(default)' } else { $null }
            Server  = $server.'(default)'
        }
    }
}
```

If the only match is under `WOW6432Node`, the server is 32-bit and the script must run in 32-bit Windows PowerShell (`C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -STA`). That is expected, not tested. A class listed without a ProgID cannot be created by the script; report that instead of using the CLSID.

## Manifest

```json
{
  "schemaVersion": 1,
  "kind": "hmigoTags",
  "project": "DemoProject",
  "tags": [
    { "name": "Motor1_Run", "type": "TAG_BINARY_TAG", "start": 0, "group": "Motors" },
    { "name": "Motor1_Speed", "type": "TAG_SIGNED_32BIT_VALUE", "connection": "PLC1", "address": "DB1,DD0", "group": "Motors" },
    { "name": "Motor1_Temp", "type": "TAG_FLOATINGPOINT_NUMBER_32BIT_IEEE_754", "start": 20.5 }
  ]
}
```

| Field | Rule |
| --- | --- |
| `project` | The WinCC project the operator expects to be open. HMIGO attaches to whatever project is open; `-ConfirmedProject` must match this text. It is an operator assertion, not verified through COM. |
| `name` | Letters, digits, underscore; not starting with a digit; up to 128 characters. Deliberately conservative: the manual does not list the characters WinCC forbids. Unique, ignoring case. |
| `type` | One of the 14 `HMIGO_TAG_TYPE` names printed on p. 3224 (`TAG_BINARY_TAG`, `TAG_SIGNED_8BIT_VALUE` ... `TAG_DATE_TIME`). The enum number is read from the type library at run time. |
| `connection` | Optional. Must already exist, otherwise the tag cannot be created (p. 3225). Omitted means an internal tag. |
| `address` | Optional, needs `connection`. A PLC address such as `DB1,DD0`; append `,QC` for the quality code (p. 3225). |
| `group` | Optional. A missing group is created by `CreateTag`; the tag lands outside all groups when omitted (p. 3225). |
| `start` | Optional start value. Binary: the number `0` or `1`, never `true`/`false` (p. 3216). Numeric types: a number. Text types: a string. Not accepted for raw data, text reference or date/time. |

Changing the type of an existing tag means deleting and recreating it, and the tag must not be open for editing (p. 3216). This script never changes existing tags. Keep Tag Management / Configuration Studio running; do not confuse closing an individual tag's edit session with shutting down Configuration Studio.

## Commands

```powershell
# 1. Offline validation, no COM object
.\scripts\New-WinCCTagBatch.ps1 -ManifestPath .\tags.json

# 2. Read-only preflight (Configuration Studio and intended project open)
.\scripts\New-WinCCTagBatch.ps1 -ManifestPath .\tags.json -PreflightOnly

# 3. Create (runs the same preflight first, stops on any conflict)
.\scripts\New-WinCCTagBatch.ps1 -ManifestPath .\tags.json `
    -Execute -ConfirmedProject 'DemoProject' -AcceptUnverifiedHmigo
```

Run with `powershell.exe -NoProfile -STA -File <script>`. Preflight rejects a manifest when any tag name already exists (ignoring case) or a named connection is missing, and nothing is created in that case.

## Translation of the Manual Example

HMIGO_003 (p. 3226) in VBA, and what the script does for each step:

| VBA | PowerShell COM in the script |
| --- | --- |
| `Set objHMIGO = New HMIGO` | `[Activator]::CreateInstance([Type]::GetTypeFromProgID($ProgId, $true))` |
| `TAG_SIGNED_32BIT_VALUE` (global constant) | Read from the instance's type library with the same reader as the executor |
| `objHMIGO.CreateTag name, type` | `[System.__ComObject].InvokeMember('CreateTag', InvokeMethod, ..., $hmigo, args)`; skipped optional arguments are `[Type]::Missing` |
| `objHMIGO.ObjectStateTag` | Must equal `OBJECT_OPENED` after `CreateTag` |
| `objHMIGO.TagStart = 1`, `CommitTag` | The same, then `CloseTag` |
| `Set objHMIGO = Nothing` | `ReleaseComObject` in `finally` |
| `ListTag TAG_NAMES, arr, "*"` | `ListTag($type, [ref]$list, '*')` |

## Unverified assumptions

These assumptions are covered by offline fakes only. Record live results during operator testing; do not describe script promotion as live certification.

1. Target registration/bitness of the operator-supplied `HMIGenObjects.HMIGO` (see the optional diagnostics).
2. A PowerShell-created HMIGO instance exposes type information, so `ReadConstants` can find `TAG_NAMES`, `TAG_CONNECTIONS`, `OBJECT_OPENED` and the tag types. If it does not, the preflight fails; there is no numeric fallback.
3. `ListTag` accepts a PowerShell `[ref]` for its Variant-array argument and returns the names as strings.
4. `CreateTag` accepts `[Type]::Missing` for skipped optional arguments through `InvokeMember`.
5. `CommitTag` is accepted right after `CreateTag` and makes the tag persistent. The manual's HMIGO_003 shows `CreateTag` leaving the object `OPENED` without a commit, so whether `CommitTag` is required or harmless is open.
6. `GetTag` after `CloseTag` re-opens the tag so `TagName`, `TagType`, `TagConnection`, `TagGroupName` and `TagStart` can be read. For an internal tag `TagConnection` may read back as something other than empty; the script compares the connection only when the manifest gives one.
7. Group and connection names compare equal ignoring case.

First live run: use a throwaway project, one internal tag, `-PreflightOnly` then `-Execute`, and keep the JSON reports.
