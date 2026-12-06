# Picture Names, Folders, and Switching the Active Picture

Detailed rules, COM behavior, and live target observations for picture naming and picture-switch operations in [New-WinCCGrafexeObject.ps1](../scripts/New-WinCCGrafexeObject.ps1).

## Picture Names and Folders

**Rule (operator-stated, and seen in project files).** From WinCC V8 the same picture name may exist in several folders under `<project>\GraCS`. The editor and every reference name a picture `folder\Name.Pdl` relative to `GraCS`, one folder per level (`Electronics\Framework\Navigation.Pdl`); a picture directly in `GraCS` has just its name. Real example (`ElectronicsDemoHDNew`): `Electronics\Start.Pdl` and `Electronics\Framework\Start.Pdl`. A picture is therefore identified by this relative path, never by its file name alone. The manual's examples use plain names and say VBS `ScreenName` is entered without `.PDL` (p. 694).

**Observed live (V8.0 Upd9, 2026-10-15).** For a picture in a subfolder `Document.Name` carries the folder (`Electronics\Framework\Start.Pdl`), `Document.Path` is the full file path, and the editor window title has the same form as `Name`. An unsaved picture has no folder (`NewPdl41`).

**Matching contract.** Every place that takes a picture name (`-ConfirmedPictureName`, `picture.name`, `-ActivatePicture`, `Read-WinCCLiveObject.ps1`) compares the whole relative name, ignoring case, `/` versus `\` and `.pdl`:

| Request | Matches |
|---|---|
| `Electronics\Framework\Start.Pdl` (also `electronics/framework/start`) | Exactly that picture |
| `Start.Pdl` (no folder) | Only a picture directly in `GraCS`, or an unsaved one; **never** `Electronics\Start.Pdl` |
| `Framework\Start.Pdl` (part of the folder path) | Nothing: the name must start at `GraCS` |
| A full path | Only `-OpenPicture` takes one (it compares the stored path); `-ActivatePicture` refuses it, other modes compare it with the document's file path |

A name that matches no open picture fails and lists the open pictures; two matches fail and list their paths. The executor never falls back to a picture of another folder. If the folder of a document cannot be established, a folder-qualified request does not match it (fail closed).

## Switching the Active Picture

Modes that name a picture (manifests, `-InspectPicture`, `-SavePicture`, `Read-WinCCLiveObject.ps1`) find it through the `Documents` listing by `-ConfirmedPictureName`, so focus does not matter. The picture switch modes exist for legacy single-object flags and operator work in the editor.

The manual documents `Application.ActiveDocument` only as a getter returning the picture with input focus (p. 2668), and `Document` has no `Activate` method (V8.0 Upd9, observed 2026-10-15; the manual's only `Activate` methods belong to `View` and `Application`, p. 2263).

- **`-ActivatePicture <name>`**: whole relative name (`NewGR\NewPdl2.Pdl`, `Electronics\Start.Pdl`; case, `/` vs `\` and `.pdl` ignored). Saved picture uses `Documents.Open` by its file path (brings forward, no copy); unsaved picture uses `WM_MDIACTIVATE` to its MDI child window. Templates (`@GLOBAL.PDT`) match by bare name. Result: `Activated`, `AlreadyActive`, or `Failed` with `ActiveBefore`/`ActiveAfter`.
- **`-OpenPicture <absolute path>`**: requires an existing absolute drive or UNC `.pdl` path, no wildcards; use local `PictureFolder` from `Get-WinCCProjectPaths.ps1`. Uses `Application.Documents.Open(path, hmiOpenDocumentTypeVisible)` (p. 2371; constant read from type library, `1`). Result: `Opened` or `AlreadyOpenActivated`.
- **`-ListPictures`**: reads `Pictures` from the `Documents` listing (`Name`, `Path`, `Active`); window titles are not used because they can stay stale after `SaveAs`.
- These modes never read or write picture content, never save, never close, and never start a hidden Grafexe instance. `-WhatIf` reports `NotExecuted` without connecting.

## Live Evidence (V8.0 Upd9)

- **2026-10-15**: Tested `-OpenPicture`, `-ActivatePicture`, `-ListPictures`, and `-InspectPicture` across saved, unsaved, subfolder (`Electronics\Start.Pdl`, `NewGR\NewPdl2.Pdl`), and template (`@GLOBAL.PDT`) pictures, including refusal of bare names for subfolder pictures, missing files, relative paths, wildcards, and non-`.pdl` paths.
- **2026-11-29**: Verified `-OpenPicture` (including idempotent `AlreadyOpenActivated` on `Startscreen.PDL`), `-ActivatePicture` across unsaved pictures, and `-InspectPicture` on non-focused pictures (`TargetConfirmation = DocumentsListing`).
- Offline regression suite: `tests\New-WinCCGrafexeObject.PictureSwitch.Tests.ps1`.
