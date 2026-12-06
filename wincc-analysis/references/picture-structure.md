# Picture Structure: Sources, Status and Design

What is known about where a WinCC V8 project's picture structure can be read, how sure each source is, and how the available offline analysis and planned live analysis work. Evidence labels: **target-tested** (observed on the operator's machine), **manual-confirmed** (Siemens manual, page given), **inferred** (reasoned, not observed), **unknown**.

## Sources

| Information | Source | Evidence | Status |
|---|---|---|---|
| Start picture | `<project>\<Own Name>\GraCS\GraCS.ini`, `[General] BasePicture` | Target-tested: read from the 13 non-empty `GraCS.ini` files of 10 projects (2026-10-15) | Implemented (tier 1) |
| Own Name | `CCStartStop /i` report, line `Own Name:` | Target-tested | Implemented (via `wincc-operations`) |
| Picture files | Every `.pdl` under `<project>\GraCS`, including subfolders; `.sav` beside them are WinCC backups | Target-tested on two projects | Implemented (tier 1) |
| Companion `<picture>.json` | WinCC may write it next to a saved picture (UTF-16). The one examined (`NewGR\NewPdl2.json`, written by a save on 2026-10-15) has the top-level keys `v`, `props`, `propLinks`, `items`, `dynamics`, `graphiclibrary`, `textlibrary`, `fontlibrary`, `resourcelists`, `events`, `functionlists`, `scriptmodules`; its `ObjectName` is `NewGR\NewPdl2` | Target-tested, partial: `ElectronicsDemoHDNew` has 10 `.json` for 28 `.pdl` (`Start.Pdl` has none) and saves in `Test001` produced none, so it is not always present | Tier 2 parses known companion JSON fields when present; picture-window coverage on a live project remains unverified |
| Runtime window settings (full screen, border, stack size, ...) | Same `GraCS.ini`, sections `[RuntimeWindows]`, `[MainWindow]`, `[Performance]`, `[RuntimeOptions]` | Target-tested (read); meaning of each key not looked up | Returned as read, not interpreted |
| A picture's size, layers, objects, types and geometry | Graphics Designer COM (`Document`, `HMIObjects`) | Target-tested by `wincc-engineering` (`-InspectPicture`) for top-level objects of an open picture | Top level only; groups not entered |
| Picture windows and the picture each shows | Companion JSON item fields `PictureName` or `ScreenName`; `PictureWindow.PictureName` (VBA, p. 2983); the Runtime name is `ScreenName` (VBS, p. 694) | Offline parser supports known JSON field shapes; manual-confirmed property; live picture-window coverage not verified | Tier 2 parses references when those fields exist; missing JSON or unsupported shapes can leave references undiscovered |
| Layout | Picture windows' `Left`, `Top`, `Width`, `Height` | Inferred: complex pictures are split into picture windows (operator's practice) | Planned |
| Navigation by script | Literal C `OpenPicture(...)` and VBS `BaseScreenName` / `ScreenName` patterns in companion JSON or `.pdl` text; manual pages 1165, 415 and 694 | Offline parser uses pattern matching; manual-confirmed calls | Implemented in Tier 2 as heuristic extraction; destinations are **inferred**, dynamic names and other script forms may remain unresolved |
| Navigation by direct connection | `HMIDirectConnection` with `SourceLink` / `DestinationLink` (pp. 2475, 2613, 2690, 2954) | Manual-confirmed objects; how a **constant** source (for example `Start.Pdl`) is exposed is **unknown** | Planned; to be checked on the target |
| Dynamic picture names | A dynamic (tag or script) on a picture window's `PictureName` | Dynamics are readable (`wincc-engineering` schema 3 preflight reads them) | Planned: record "dynamic", do not resolve |
| Picture tree | None found: no `Picture Tree` entry in the manual lookup tables, and no picture-tree file in the project folder (only a report template `@AUDIT_Picture_Tree_Manager.RPL`). The project database (`*.mdf`) probably holds it | Unknown | Not built; reading the database directly is not supported by Siemens and is not planned |

## Picture names

From V8 the same picture name may exist in several folders under `GraCS`, and the editor and all references name a picture `folder\Name.Pdl` relative to `GraCS`, one folder per level (`Electronics\Framework\Navigation.Pdl`; a picture directly in GraCS has just its name). **Operator-stated, seen in the files** (`ElectronicsDemoHDNew`: `Electronics\Start.Pdl` and `Electronics\Framework\Start.Pdl`; `Test001`: `Report.Pdl` and `Test\Report.Pdl`) **and in the live editor** (`Document.Name` carries the folder). The manual's examples use plain names.

How the analysis resolves a reference to a picture:

1. **Identity** = the relative path, compared case-insensitively, with `\` as separator, without a leading `\` and without the `.pdl` extension. The inventory's `RelativePath` is the same thing, so a snapshot key, a `GraCS.ini` `BasePicture` and a picture window's `PictureName` can be compared directly.
2. **A bare name is not a leaf match.** `Start.Pdl` is the picture directly in GraCS; it is never `Electronics\Start.Pdl`. A reference that carries no folder resolves only to a picture without one, and if that picture does not exist the reference is **unresolved** (reported), not guessed.
3. **Script text**: VBS `ScreenName` is entered **without** `.PDL` (manual p. 694), so a literal found in a script is matched without the extension. C `OpenPicture` takes a picture name (p. 1165). Whether a script literal may carry a folder is not documented; a literal with a folder is matched as a relative path, one without as rule 2. Mark every destination parsed from script text as **inferred**.
4. **Server prefix**: `Serverprefix::Name` appears in the manual's examples (pp. 1025, 1165); strip it for matching and keep it in the report.
5. **Duplicates**: several pictures sharing a file name are normal. Report them (they are where a name-based reading would go wrong) and never merge them.

## `GraCS.ini`

- UTF-16 LE with a BOM. A 2-byte file is an empty ini: empty `GraCS.ini` files also exist in the project-level `GraCS` folder and in `PAS`; only `<computer>\GraCS\GraCS.ini` is used.
- Multi-computer projects have one computer folder each (observed `SERVER2023` and `WIN-G4HH3981HD9`). The Own Name picks the folder; an unknown or missing Own Name with several folders is reported, never guessed.
- `BasePicture` forms observed: `Electronics\Framework\Start.Pdl` (subfolder), `NewPdl0.Pdl`, `Introduction.Pdl`, `ZHM_Start.Pdl`, `Startscreen.PDL` (plain name), empty (two projects).
- The value is relative to `<project>\GraCS`. A value that resolves outside that folder is rejected.

## Tier 2: available offline analysis and limits

`Get-WinCCPictureNavigation.ps1` scans `.pdl` files and companion JSON files offline. It parses known picture-window fields from JSON and uses pattern matching for literal C `OpenPicture(...)` and VBS `ScreenName` / `BaseScreenName` references. It resolves targets using paths relative to `GraCS`, reports unresolved targets and pictures unreachable from the start picture, and can output a Mermaid graph. Script-derived destinations are **inferred**, not observed Runtime navigation.

The parser does not use Graphics Designer or COM. It cannot provide a full geometric layout, inspect direct connections, resolve dynamic picture names, or guarantee that every picture-window/action representation is recognized. Companion JSON is not present for every picture; absence of a parsed edge is not proof that no navigation exists. Offline behavior is covered by `tests\Get-WinCCPictureNavigation.Tests.ps1`.

## Tier 3: planned live inspection (not implemented)

If implemented, live inspection should keep COM access in `wincc-engineering`, capture a snapshot keyed by full picture path and inventory fingerprint, and read picture properties, object geometry (including groups), picture windows, action source and direct connections. Only pictures opened by the run may be closed; never close a picture that was already open or one that reports `Modified`, and never save. A proposed scan would open pictures by full path, hidden, one at a time, then close them; path-based lookup is required because duplicate file names exist in different folders. From that snapshot, the analysis could walk navigation, mark dynamic or unresolved names, and report layout and orphan pictures.

These are design notes, not an available workflow. See the [prompting rules](../SKILL.md#prompting-rules) before any future implementation that opens/closes pictures or drives Graphics Designer.

## Live checks needed before Tier 3 is built (read-only; ask the user first)

On a project with picture windows and navigation (`ElectronicsDemoHDNew`, 25 pictures, is the candidate):

1. Does a hidden (`Invisible`) document expose `HMIObjects`, `Properties`, `Events` and the actions' source text?
2. The time to open, read and close one picture, to turn the picture count into an estimate.
3. The exact form of `PictureName` (with or without extension and subfolder, case) and of an empty one.
4. How a direct connection with a constant source and a picture window as destination appears in `SourceLink` / `DestinationLink`.
5. How objects inside groups are reached, and how many buttons sit inside groups.
6. Whether opening a picture marks it `Modified`, or runs its `Document_Opened` event.
7. Whether closing a hidden document leaves anything open or locked.
8. Whether a picture tree or start-picture setting can be reached any other way than the database.
