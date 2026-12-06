# Saving a Picture (`-SavePicture`)

`New-WinCCGrafexeObject.ps1 -SavePicture` saves one **open picture** of Graphics Designer, named with `-ConfirmedPictureName` and found through the `Documents` listing (so the picture with the input focus does not matter; a name that matches no open picture, or two, fails before anything is written). It is a separate, bounded invocation with one COM attachment, never part of a manifest batch: schema 1, 2 and 3 batches still never save (`Saved` stays false there).

**Evidence status: manual-confirmed contracts (`Document.Save` p. 2386, `Document.SaveAs` p. 2387, and the read-only `Document.Name`, `Path`, `Modified`, pp. 2948, 2972, 2947), offline-tested, and live-verified on V8.0 Upd9 (2026-10-15 & 2026-11-29)** (see [Observed on the target](#observed-on-the-target)). Execution requires explicit `-ConfirmSave` after reviewing `-PreflightOnly` (`-AcceptUnverifiedSave` is kept as a backward-compatible alias).

## Modes

**Saving takes no path.** A picture is named the way the editor names it, `folder\Name.Pdl` relative to `GraCS` (see [Picture names and folders](../SKILL.md#picture-names-and-folders)); the executor completes the folder itself from `Application.ApplicationDataPath`.

| Command | What it does |
| --- | --- |
| `-SavePicture -ConfirmedPictureName Electronics\Framework\Start.Pdl -PreflightOnly` | Read-only: reports the named picture's name, folder and modified flag, the target file and whether it exists. Saves nothing |
| `-SavePicture -ConfirmedPictureName Electronics\Framework\Start.Pdl -ConfirmSave` | Saves a picture that already has a file under its current name (`Document.Save()`), **without any path** |
| `-SavePicture -ConfirmedPictureName NewPdl41 -SavePath Electronics\Framework\MyPicture.Pdl [-AllowOverwrite] -ConfirmSave` | Saves the open picture `NewPdl41` under that name relative to GraCS (`Document.SaveAs(<GraCS folder>\Electronics\Framework\MyPicture.Pdl)`), for example a new unsaved picture |
| `-SavePicture ... -SavePath <relative .pdl name> -CreateFolder` | As above, and creates the missing folders below GraCS first (for example `NewGR`); relative `-SavePath` only |
| `-SavePicture ... -SavePath <absolute .pdl path>` | Still accepted (drive or UNC); not needed |
| `-WhatIf` with any of the above | Offline structure preview; no COM, no file access |

```powershell
$script = '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1'

# 1. Read-only: review the target before anything is written ('NewPdl41' is the open, unsaved picture; see -ListPictures)
powershell.exe -NoProfile -STA -File $script -SavePicture -ConfirmedPictureName 'NewPdl41' `
    -SavePath 'Electronics\Framework\MyPicture.Pdl' -PreflightOnly

# 2. Save after the operator reviewed that report
powershell.exe -NoProfile -STA -File $script -SavePicture -ConfirmedPictureName 'NewPdl41' `
    -SavePath 'Electronics\Framework\MyPicture.Pdl' -ConfirmSave
```

A relative `-SavePath` has no drive and no leading backslash, no `.`, `..` or empty segment, no wildcard and a `.Pdl` extension; `/` is read as `\`. The report shows `TargetName` (the relative name), `PictureFolder` (what the editor returned) and `TargetPath` (the completed full path). If the editor returns no usable GraCS folder the save fails and asks for an absolute `-SavePath`; nothing is guessed.

## Observed on the target

V8.0 Upd9, project `\\SERVER2023\WinCC_Project_Test001\Test001.mcp` (share on this computer, local folder `C:\Project\Test001`), 180 objects, new unsaved picture `NewPdl32`:

| Observation | Consequence |
| --- | --- |
| `SaveAs` with the UNC path `\\SERVER2023\WinCC_Project_Test001\GraCS\NewPdl32.pdl` **returned E_FAIL**, yet the file was written (344 064 bytes), the editor title changed to `NewPdl32.PDL`, and the picture was no longer modified. A check right after the call saw no file, probably a cached directory listing | Never save through a UNC path when the folder is on this computer. Use the local path (confirmed live on 2026-10-15 for three pictures). A COM error is now followed by a disk check, see below |
| Before saving, `Document.Name` was `NewPdl32` and `Document.Path` was also `NewPdl32` | An unsaved picture reports only its name as `Path` |
| After saving, `Document.Name` was `NewPdl32.PDL` and `Document.Path` was the **full file path** `C:\Project\Test001\GraCS\NewPdl32.PDL`, not the folder the manual describes | In-place saving accepts a rooted `Path` that is an existing file, or a folder joined with `Name`, and refuses anything else |
| Graphics Designer keeps the saved file open: it could not be opened for reading by another process | Verify with the editor and file metadata, not by reading the file |
| `ApplicationDataPath` (p. 2687) was not read; there was no active picture when it was considered | **Read 2026-10-15 on `ElectronicsDemoHDNew`:** `Application.ApplicationDataPath` = `C:\Project\ElectronicsDemoHDNew\GraCS\` (the project's local GraCS folder, with a trailing backslash; the manual describes it as the path of the active picture), and `Application.ProjectName` = the local `.mcp` path. The executor uses it to complete a relative `-SavePath` |
| **Subfolder pictures (2026-10-15, `ElectronicsDemoHDNew`):** `Electronics\Start.Pdl` and `Electronics\Framework\Start.Pdl` (same file name, different folders) were opened: `Document.Name` is `Electronics\Start.Pdl` / `Electronics\Framework\Start.Pdl` (the folder is in the name), `Document.Path` the full file path, the window title the same as `Name`, `Modified` False. A `-SavePicture -PreflightOnly` by `Electronics\Framework\Start.Pdl` without `-SavePath` reported `Mode = Save` and that picture's own file as the target | Picture names include the folder; in-place saving needs no path. Not saved (preflight only) |
| **Local-path `SaveAs`, run by the assistant (2026-10-15 13:21–13:22):** three new unsaved pictures with 200 objects each (`NewPdl40`, `NewPdl38`, `NewPdl37`) were saved to `C:\Project\Test001\GraCS\<name>.pdl`. Each run: preflight first (active name checked, target free), no COM error, `Saved`, `FileVerified`, `IdentityReadback` true, `Modified` false afterwards, `Document.Path` the full file path. File sizes 196 608, 187 392 and 196 608 bytes | A local path works where the UNC path returned E_FAIL. In-place `Save()` was run live later (see assumption 8) |
| `Document` has no `Activate` method (members: Close, Export, Import, Refresh, Save, SaveAs, …) and the manual documents `Application.ActiveDocument` only as a getter (p. 2668), so no documented COM call makes a picture active | Use the executor's picture-switch modes: `-ActivatePicture <name>` for an open picture (`WM_MDIACTIVATE`; the only route for an unsaved one), `-OpenPicture <absolute path>` for a saved file (`Documents.Open`, manual p. 2371; it also brings an already open picture forward). Both read `ActiveDocument` back. See [SKILL.md](../SKILL.md#switching-the-active-picture). Saving itself does not need the picture to be active: it is found by name. |
| **Save of a picture that was not in front (2026-10-15 14:14):** with `NewPdl40` focused, the unsaved `NewPdl41` (two objects created the same way) was preflighted and saved with `-ConfirmedPictureName NewPdl41 -SavePath C:\Project\Test001\GraCS\NewPdl41.pdl`: `Saved`, `FileVerified`, `IdentityReadback`, `Modified` false afterwards, `Document.Name` `NewPdl41.pdl`, file 163 840 bytes; the focus stayed on `NewPdl40` | `Document.SaveAs` on a document taken from the `Documents` listing works; `TargetConfirmation = DocumentsListing`. In-place `Save()` was run live later (see assumption 8) |
| **New picture into a new folder (2026-10-15 16:00):** the new picture `NewPdl2` (one rectangle) was preflighted with `-SavePath NewGR\NewPdl2.Pdl -CreateFolder` (`FolderMissing = True`, target `C:\Project\ElectronicsDemoHDNew\GraCS\NewGR\NewPdl2.Pdl`) and saved: the `NewGR` folder was created, the file is 163 840 bytes, `Modified` false, `Document.Name` became `NewGR\NewPdl2.Pdl` (relative to GraCS). Findings: the editor **window title stayed `NewPdl2.Pdl`** after `SaveAs` (stale; the `Documents` listing is correct), and WinCC wrote a companion **`NewPdl2.json`** (UTF-16) next to the file | Pictures are identified through the `Documents` listing, never by window title. The `.json` is not part of the picture file and is not created or deleted by the executor |
| `-Confirm:$false` cannot be passed through `powershell.exe -File` (a switch parameter conversion error) | Call through `-EncodedCommand` or in-process |

## Where the file goes

- A picture that already has a file and is saved without `-SavePath` stays where it is.
- A new picture goes where `-SavePath` says: a name relative to `GraCS` (`folder\Name.Pdl`), completed with the project's GraCS folder from the editor. If the user names no folder or name, ask; the default folder is `<project directory>\GraCS` (a picture directly in GraCS).
- An absolute path is still accepted. If you need the project's local folder outside the editor, `wincc-operations`' [Get-WinCCProjectPaths.ps1](../../wincc-operations/scripts/Get-WinCCProjectPaths.ps1) resolves the UNC project path that `CCStartStop` reports to the local one (`PictureFolder`); `SaveAs` through a UNC path returned E_FAIL on the target. See the [session workflow](../../wincc-operations/references/project-session-workflow.md#saving-rules).

## Rules

| Rule | Reason |
| --- | --- |
| `-ConfirmedPictureName` names the **open picture to save** and must match exactly one open picture's `Document.Name`: the whole name relative to GraCS, so `Electronics\Framework\Start.Pdl` and `Electronics\Start.Pdl` are different pictures and a bare `Start.Pdl` means a picture directly in GraCS (case, `/` versus `\` and `.pdl` ignored). `-SavePath` is a name relative to GraCS (preferred) or an absolute drive or UNC path, always a `.pdl` file, without wildcards, `..` or empty segments; its file name is free | The picture is found through the `Documents` listing, not through the focus, and never by file name alone, so the wrong picture cannot be saved; the path never depends on the process working folder |
| In place (no `-SavePath`): `Document.Path` must be a rooted path that is the picture file or its folder (an unsaved picture reports only its name and is refused); the file must already exist | A new picture has no file to save in place |
| The target folder must exist, unless `-CreateFolder` is given | `-CreateFolder` is valid only with a relative `-SavePath`. It creates only the missing folders **below** GraCS (one level per path segment); the GraCS folder itself is never created and the preflight creates nothing. The preflight reports `FolderMissing`; the save reports `FolderCreated`. If `SaveAs` fails afterwards the new, empty folder stays and is reported |
| An existing target is refused unless `-AllowOverwrite` | The operator must confirm replacing a file. The manual (p. 2387) says to check `LockedByCreatorID` of a picture before overwriting it; this script cannot open the other picture to do that, so overwriting a picture created in SIMATIC Manager is the operator's decision |
| `-ConfirmSave` (legacy alias `-AcceptUnverifiedSave`) is accepted only for execution, never with `-PreflightOnly` | Same discipline as `-AcceptUnverifiedDynamics` |

## What is verified after the write

1. The target file exists and is not empty.
2. `Document.Modified` is not `True`.
3. When the picture was or may have been modified and the file already existed, its length or timestamp changed.
4. Reported, not enforced: `IdentityReadback` is true when `Document.Name` read back as the target's name (for a relative target the **whole relative name**, e.g. `NewGR\NewPdl2.Pdl`; otherwise the file name) and `Document.Path` as the target's folder or as the target file itself (the form observed on the target).

A failed check stops the run with `Status = Failed`, `Saved = false`, `MutationAttempted = true` and `NeedsReview = true`. Nothing is retried, deleted or rolled back. `Saved` is true only after the file on disk is verified, and it still does not prove that Runtime can use the picture.

**When `Save` or `SaveAs` itself raises a COM error**, the script looks at the disk before reporting. The status stays `Failed` and `Saved` stays false, because the write cannot be verified, but `FileFoundAfterError` says whether the target file exists afterwards and the error text says WinCC "may have written it before reporting the error". The operator then verifies the picture in the editor. This was added after the UNC `SaveAs` above.

## Report fields

`Status` (`NotExecuted`, `Preflighted`, `Saved`, `Failed`), `SaveMode` (`Save` or `SaveAs`), `TargetPath`, `TargetExistedBefore`, `BackupPath` (path to the timestamped `.bak` copy made before in-place save or overwrite), `OverwriteAllowed`, `DocumentName`, `DocumentFolder`, `ModifiedBefore`, `ModifiedAfter`, `DocumentNameAfter`, `DocumentFolderAfter`, `FileVerified`, `FileFoundAfterError`, `IdentityReadback`, `Saved`, `MutationAttempted`, `NeedsReview`, `Error`; for a relative target also `TargetName`, `PictureFolder`, `FolderMissing` and `FolderCreated`.

## Assumptions and what is still open

Record the result of each in a live report; the offline suite cannot settle them.

1. **Wrong for UNC:** `Document.SaveAs` through a UNC path returned E_FAIL (file written). Absolute **local** paths work (observed 2026-10-15, three pictures). The manual's example passes a bare name (`"Test2.PDL"`, p. 2388).
2. **Corrected:** `Document.Path` is not the folder. It is the full file path of a saved picture and only the name of an unsaved one (observed).
3. `Document.Modified` is true after COM edits and false after a save: `True` before and `False` after was observed for a new picture. Whether COM edits set it on an opened picture is open. If they do not, the script still saves; it only skips the "file must change" check when the flag reads false.
4. **Observed:** `Document.Name` and `Path` change after `SaveAs` (to `NewPdl32.PDL` and the file path).
5. Neither call opens a dialog (overwrite or format prompts). None appeared on the first `SaveAs`; whether overwriting does is open. Graphics Designer can block COM on a dialog; if a save call does not return, ask the operator to look at the editor and do not kill it.
6. Writing to a UNC project path works from the account running the script. Observed: it wrote the file but returned an error, so avoid it.
7. A version other than V8.0 Upd9 behaves the same.
8. **Observed 2026-10-15 16:16:** in-place `Save` of the open, saved `NewGR\NewPdl2.Pdl` (no `-SavePath`): preflight `Mode = Save`, `TargetExistedBefore = True`; save `Saved`, `FileVerified`, `IdentityReadback` true, `Modified` false, `Document.Name` unchanged. The file grew from 163 840 to 294 912 bytes and WinCC left a **`NewPdl2.sav`** (163 840 bytes, the previous version, timestamp of the first save) and rewrote `NewPdl2.json` next to it. Whether `.sav` is a one-generation backup is an inference from this one run.

Related: [picture-manifest.md](./picture-manifest.md) for the batch manifest and its `Saved` field.
