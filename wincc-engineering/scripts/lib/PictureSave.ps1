# ---- Picture save (separate, bounded invocation) ----
# Evidence: manual-confirmed contracts Document.Save (p. 2386), Document.SaveAs (p. 2387) and the read-only
# Document.Name, Path and Modified properties (pp. 2948, 2972, 2947). Offline-tested only: nothing here has run against
# a live WinCC instance, so execution requires -AcceptUnverifiedSave.

function Get-WinCCPictureSavePlan {
    param([string]$PictureName, [string]$SavePath, [switch]$NameOptional)

    $pictureStem = $null
    if (-not ($NameOptional -and [string]::IsNullOrWhiteSpace($PictureName))) {
        $trimmed = $PictureName.Trim()
        # The open picture's name as the editor shows it: folder\Name.Pdl relative to GraCS (or a full path), never with
        # wildcards or '..'. The folder is part of the name; a bare name means a picture directly in GraCS.
        $badName = [string]::IsNullOrWhiteSpace($trimmed) -or $trimmed.IndexOfAny([IO.Path]::GetInvalidPathChars()) -ge 0 -or $trimmed.IndexOfAny([char[]]'*?') -ge 0 -or
            @($trimmed -split '[\\/]' | Where-Object { $_ -eq '..' }).Count -gt 0 -or $trimmed.EndsWith('\') -or $trimmed.EndsWith('/')
        if (-not $badName) {
            $pictureStem = [IO.Path]::GetFileNameWithoutExtension($trimmed)
        }
        if ($badName -or [string]::IsNullOrWhiteSpace($pictureStem)) {
            throw '-ConfirmedPictureName must be the open picture''s name as the editor shows it, for example Process.pdl or Electronics\Framework\Navigation.Pdl (no wildcards, no "..").'
        }
    }
    $target = $null
    $relativeTarget = $null
    if (-not [string]::IsNullOrWhiteSpace($SavePath)) {
        $savePathText = $SavePath.Trim()
        if ($savePathText -cmatch '^(?:[A-Za-z]:\\|\\\\[^\\/]+\\[^\\/]+\\)') {
            # An absolute path: drive or UNC only, so the result never depends on the process working folder.
            if ($savePathText.IndexOfAny([IO.Path]::GetInvalidPathChars()) -ge 0 -or $savePathText.IndexOfAny([char[]]'*?') -ge 0) {
                throw '-SavePath must not contain wildcards or invalid characters.'
            }
            $target = [IO.Path]::GetFullPath($savePathText)
            if ([IO.Path]::GetExtension($target) -ine '.pdl') {
                throw '-SavePath must name a .pdl file.'
            }
        }
        else {
            # A picture name relative to GraCS, as the editor and all references write it: folder\Name.Pdl. The GraCS folder
            # is read from Application.ApplicationDataPath when the picture is saved, so no absolute path is passed.
            $relative = $savePathText.Replace('/', '\')
            $segments = @($relative -split '\\')
            if ($relative.IndexOfAny([IO.Path]::GetInvalidPathChars()) -ge 0 -or $relative.IndexOfAny([char[]]'*?:') -ge 0 -or $relative.StartsWith('\') -or
                @($segments | Where-Object { $_ -eq '' -or $_ -eq '.' -or $_ -eq '..' }).Count -gt 0) {
                throw '-SavePath must be a picture name relative to GraCS (for example Electronics\Framework\NewPicture.Pdl; no drive, no leading backslash, no "..", no wildcards) or an absolute file path (drive or UNC).'
            }
            if ([IO.Path]::GetExtension($relative) -ine '.pdl') {
                throw '-SavePath must name a .pdl file.'
            }
            $relativeTarget = $relative
        }
    }
    return [pscustomobject]@{
        Mode = $(if ($target -or $relativeTarget) { 'SaveAs' } else { 'Save' })
        PictureStem = $pictureStem
        TargetPath = $target
        RelativeTarget = $relativeTarget
    }
}

# The project's GraCS folder from the running editor: Application.ApplicationDataPath. The manual (p. 2687) describes it as
# the path of the active picture; on V8.0 Upd9 it returned the project's local GraCS folder
# ("C:\Project\ElectronicsDemoHDNew\GraCS\"). A value that is not a rooted folder is refused, nothing is guessed.
function Get-WinCCPictureFolder {
    param([object]$Application)

    $value = [string]$Application.ApplicationDataPath
    if ([string]::IsNullOrWhiteSpace($value) -or -not [IO.Path]::IsPathRooted($value) -or $value -match '(?i)\.pdl$') {
        throw "Application.ApplicationDataPath did not return the project's GraCS folder (it returned '$value'), so a picture name relative to GraCS cannot be completed; supply an absolute -SavePath."
    }
    return [IO.Path]::GetFullPath($value).TrimEnd('\') + '\'
}

function Get-WinCCDocumentSaveState {
    param([object]$Document)

    $name = $Document.Name
    $folder = $Document.Path
    $modified = $Document.Modified
    if ($name -isnot [string] -or [string]::IsNullOrWhiteSpace($name)) {
        throw 'The active picture did not return a nonempty Name string.'
    }
    return [pscustomobject]@{
        Name = $name
        Folder = $(if ($folder -is [string] -and -not [string]::IsNullOrWhiteSpace($folder)) { $folder } else { $null })
        Modified = $(if ($modified -is [bool]) { $modified } else { $null })
    }
}

function Get-WinCCFileSnapshot {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return [pscustomobject]@{ Exists = $false; Length = $null; LastWriteTicks = $null }
    }
    $item = Get-Item -LiteralPath $Path -ErrorAction Stop
    return [pscustomobject]@{ Exists = $true; Length = [long]$item.Length; LastWriteTicks = $item.LastWriteTimeUtc.Ticks }
}

function Invoke-WinCCPictureSave {
    param([object]$Plan, [string]$PictureName, [switch]$ReadOnly, [switch]$AllowOverwrite, [switch]$CreateFolder, [switch]$WhatIfOnly)

    $report = [pscustomobject]@{
        Status = 'NotExecuted'
        PictureName = $PictureName
        TargetConfirmation = 'DocumentsListing'
        SaveMode = $Plan.Mode
        TargetName = $Plan.RelativeTarget
        PictureFolder = $null
        TargetPath = $Plan.TargetPath
        BackupPath = $null
        OverwriteAllowed = [bool]$AllowOverwrite
        CreateFolderAllowed = [bool]$CreateFolder
        FolderMissing = $null
        FolderCreated = $false
        Connected = $false
        DocumentName = $null
        DocumentFolder = $null
        ModifiedBefore = $null
        TargetExistedBefore = $null
        MutationAttempted = $false
        ModifiedAfter = $null
        DocumentNameAfter = $null
        DocumentFolderAfter = $null
        FileVerified = $false
        FileFoundAfterError = $null
        IdentityReadback = $null
        Saved = $false
        NeedsReview = $false
        Error = $null
    }
    if ($WhatIfOnly) {
        $report.TargetConfirmation = 'NotConfirmed'
        $report | ConvertTo-Json -Depth 10
        return
    }
    $session = $null
    try {
        $session = Open-WinCCPictureSession $report
        Open-WinCCTargetDocument $session -PictureName $PictureName
        $document = $session.Doc
        $state = Get-WinCCDocumentSaveState $document
        $report.DocumentName = $state.Name
        $report.DocumentFolder = $state.Folder
        $report.ModifiedBefore = $state.Modified

        if ($Plan.Mode -eq 'Save') {
            # Observed on V8.0 Upd9: Document.Path is the full file path of a saved picture and only the name of an
            # unsaved one, although the manual says it returns the folder. Accept both stored forms; refuse anything else.
            if ($null -eq $state.Folder -or -not [IO.Path]::IsPathRooted($state.Folder)) {
                throw "The picture '$($state.Name)' reports no stored location (Path '$($state.Folder)'), so it is new or unsaved and has no file to save in place; supply -SavePath to save it as a file."
            }
            if ([IO.Path]::GetFileNameWithoutExtension($state.Name) -ine $Plan.PictureStem) {
                throw "The picture found is '$($state.Name)', not the confirmed '$PictureName'; nothing was saved."
            }
            if (Test-Path -LiteralPath $state.Folder -PathType Leaf) {
                $target = $state.Folder
            }
            else {
                $leaf = $(if ([IO.Path]::HasExtension($state.Name)) { $state.Name } else { $state.Name + '.pdl' })
                $target = Join-Path -Path $state.Folder -ChildPath $leaf
            }
            $before = Get-WinCCFileSnapshot $target
            if (-not $before.Exists) {
                throw "The picture file '$target' does not exist, so the picture has no file to save in place; supply -SavePath to create one."
            }
        }
        else {
            $target = $Plan.TargetPath
            $folderMissing = $false
            if ($null -ne $Plan.RelativeTarget) {
                # Complete the name relative to GraCS with the editor's own GraCS folder; the SaveAs call gets the full local path.
                $pictureFolder = Get-WinCCPictureFolder -Application $session.App
                $report.PictureFolder = $pictureFolder
                $target = [IO.Path]::GetFullPath((Join-Path -Path $pictureFolder -ChildPath $Plan.RelativeTarget))
                if (-not $target.StartsWith($pictureFolder, [StringComparison]::OrdinalIgnoreCase)) {
                    throw "The target '$target' is outside the GraCS folder '$pictureFolder'."
                }
                if (-not (Test-Path -LiteralPath $pictureFolder -PathType Container)) {
                    throw "The GraCS folder '$pictureFolder' reported by the editor does not exist; it is never created."
                }
            }
            $folder = Split-Path -Path $target -Parent
            if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
                if (-not ($CreateFolder -and $null -ne $Plan.RelativeTarget)) {
                    throw "The folder '$folder' does not exist; it is not created automatically (-CreateFolder creates the missing folders of a -SavePath relative to GraCS)."
                }
                $folderMissing = $true
            }
            $report.FolderMissing = $folderMissing
            $before = Get-WinCCFileSnapshot $target
            if ($before.Exists -and -not $AllowOverwrite) {
                throw "The file '$target' already exists. Choose another name, or supply -AllowOverwrite after the operator confirms replacing it. The manual says to check LockedByCreatorID of a picture before overwriting it; this script cannot open the other picture to check."
            }
        }
        $report.TargetPath = $target
        $report.TargetExistedBefore = $before.Exists
        if ($ReadOnly) {
            $report.Status = 'Preflighted'
        }
        else {
            if ($Plan.Mode -ne 'Save' -and $folderMissing) {
                # Only the missing folders of a name relative to GraCS, below the GraCS folder checked above.
                $report.MutationAttempted = $true
                $report.NeedsReview = $true
                [void][IO.Directory]::CreateDirectory($folder)
                $report.FolderCreated = $true
            }
            $report.MutationAttempted = $true
            $report.NeedsReview = $true
            if ($before.Exists) {
                $timestamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
                $backupFile = "$target.$timestamp.bak"
                Copy-Item -LiteralPath $target -Destination $backupFile -Force -ErrorAction Stop
                $report.BackupPath = $backupFile
            }
            try {
                if ($Plan.Mode -eq 'Save') {
                    [void]$document.Save()
                }
                else {
                    [void]$document.SaveAs($target)
                }
            }
            catch {
                # Observed: SaveAs returned E_FAIL although WinCC wrote the file. Look at the disk before reporting.
                $callError = $_.Exception.Message
                $afterError = Get-WinCCFileSnapshot $target
                $report.FileFoundAfterError = $afterError.Exists
                $detail = $(if ($afterError.Exists) { " The target file exists afterwards (length $($afterError.Length)), so WinCC may have written it before reporting the error: verify the picture in the editor." } else { ' The target file does not exist afterwards.' })
                if ($null -ne $report.BackupPath) {
                    $detail += " A pre-save backup was preserved at '$($report.BackupPath)'."
                }
                throw "$callError$detail"
            }
            $after = Get-WinCCFileSnapshot $target
            $stateAfter = Get-WinCCDocumentSaveState $document
            $report.ModifiedAfter = $stateAfter.Modified
            $report.DocumentNameAfter = $stateAfter.Name
            $report.DocumentFolderAfter = $stateAfter.Folder
            $targetFolder = (Split-Path -Path $target -Parent).TrimEnd('\')
            # Observed: after SaveAs Document.Name carries the folder relative to GraCS (NewGR\NewPdl2.Pdl). A name relative
            # to GraCS must read back whole; for an absolute path the picture's own name is compared.
            $nameReadBack = $(if ($null -ne $Plan.RelativeTarget) {
                (ConvertTo-WinCCPictureKey $stateAfter.Name) -eq (ConvertTo-WinCCPictureKey $Plan.RelativeTarget)
            }
            else {
                (Get-WinCCPictureLeafKey $stateAfter.Name) -eq (Get-WinCCPictureLeafKey $target)
            })
            $report.IdentityReadback = $nameReadBack -and
                ($null -ne $stateAfter.Folder) -and
                (($stateAfter.Folder.TrimEnd('\') -ieq $targetFolder) -or ($stateAfter.Folder -ieq $target))
            if (-not $after.Exists -or $after.Length -le 0) {
                throw "After the save call the file '$target' does not exist or is empty."
            }
            if ($stateAfter.Modified -eq $true) {
                throw 'The picture still reports Modified = True after saving.'
            }
            if ($before.Exists -and $state.Modified -ne $false -and $after.LastWriteTicks -eq $before.LastWriteTicks -and $after.Length -eq $before.Length) {
                throw 'The file on disk did not change although the picture may have been modified; the save may not have been written.'
            }
            $report.FileVerified = $true
            $report.Saved = $true
            $report.Status = 'Saved'
        }
    }
    catch {
        $report.Status = 'Failed'
        $report.Error = $_.Exception.Message
        $report.NeedsReview = $report.MutationAttempted
    }
    finally {
        Close-WinCCPictureSession $session
    }
    $report | ConvertTo-Json -Depth 10
    if ($report.Status -eq 'Failed') {
        throw "WinCC picture save failed: $($report.Error) Inspect the picture and the target file before retrying."
    }
}

