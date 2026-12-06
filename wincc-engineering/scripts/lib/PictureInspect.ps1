# ---- Picture inspection (read-only) ----

function Invoke-WinCCPictureInspection {
    param([string]$PictureName, [switch]$WhatIfOnly)

    if ([string]::IsNullOrWhiteSpace($PictureName) -and -not $WhatIfOnly) {
        throw 'Name the picture to inspect with -ConfirmedPictureName (it is looked up among the open pictures).'
    }
    $report = [pscustomobject]@{
        Status = 'NotExecuted'
        PictureName = $PictureName
        TargetConfirmation = 'DocumentsListing'
        Scope = 'TopLevelObjectsOnly'
        Connected = $false
        Saved = $false
        Objects = @()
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
        Open-WinCCTargetPictureObjects $session -PictureName $PictureName
        $objectCollection = $session.Objects
        $objects = New-Object 'System.Collections.Generic.List[object]'
        $objectCount = Get-WinCCCollectionCount $objectCollection 'HMIObjects'
        for ($index = 1; $index -le $objectCount; $index++) {
            $hmiObject = $null
            try {
                $hmiObject = $objectCollection.Item($index)
                if ($null -eq $hmiObject) {
                    throw "Object index $index returned no object."
                }
                $objects.Add((Get-WinCCObjectIdentity $hmiObject -Context "Object index $index"))
            }
            finally {
                Remove-WinCCComReference $hmiObject
            }
        }
        $report.Objects = $objects.ToArray()
        $report.Status = 'Inspected'
    }
    catch {
        $report.Status = 'Failed'
        $report.Error = $_.Exception.Message
    }
    finally {
        Close-WinCCPictureSession $session
    }
    $report | ConvertTo-Json -Depth 10
    if ($report.Status -eq 'Failed') {
        throw "WinCC picture inspection failed: $($report.Error)"
    }
}

