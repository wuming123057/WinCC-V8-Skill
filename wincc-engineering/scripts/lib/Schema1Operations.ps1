# ---- Schema 1 and legacy single-object operations ----

# "Specified cast is not valid" was seen intermittently on property assignments on V8.0 Upd9 (GlobalColorScheme in one
# window, Left in another, none a few minutes later) without a known cause. Property assignments are retried a bounded
# number of times with a growing pause; every retry is reported. Object creation is never retried.
$script:WinCCRetryDelaysMs = @(100, 250, 500, 1000, 2000)

# Members set directly on the object, as the manual's VBA examples do. The generic Properties.Item(name).Value route
# failed with a cast error on the target for numeric/Boolean properties (and always for BackColor, which already uses its direct setter).
$script:WinCCDirectMembers = @('Left', 'Top', 'Width', 'Height', 'GlobalColorScheme', 'Caption', 'AdaptPicture', 'AdaptSize', 'ScrollBars', 'Visible')

function Get-WinCCExceptionDetail {
    param([System.Exception]$Exception)

    $inner = $Exception
    while ($null -ne $inner.InnerException) {
        $inner = $inner.InnerException
    }
    return [pscustomobject]@{ Type = $inner.GetType().FullName; HResult = ('0x{0:X8}' -f [int]$inner.HResult) }
}

function Test-WinCCTransientComError {
    param([System.Exception]$Exception)

    $candidate = $Exception
    while ($null -ne $candidate) {
        if ($candidate -is [System.InvalidCastException] -or $candidate.Message -like '*Specified cast is not valid*') {
            return $true
        }
        # RPC_E_SERVERCALL_RETRYLATER (0x8001010A) and RPC_E_CALL_REJECTED (0x80010001): the server was busy.
        if ($candidate -is [System.Runtime.InteropServices.COMException] -and [int]$candidate.HResult -in @(-2147417846, -2147418111)) {
            return $true
        }
        $candidate = $candidate.InnerException
    }
    return $false
}

function Invoke-WinCCComRetry {
    param([scriptblock]$Action, [string]$What, [object]$RetryLog)

    $attempt = 0
    while ($true) {
        $attempt++
        try {
            & $Action
            return
        }
        catch {
            $delays = @($script:WinCCRetryDelaysMs)
            if (-not (Test-WinCCTransientComError $_.Exception)) {
                throw
            }
            if ($attempt -gt $delays.Count) {
                throw (New-Object System.InvalidOperationException("$($_.Exception.Message) [still failing after $attempt attempts]", $_.Exception))
            }
            $detail = Get-WinCCExceptionDetail $_.Exception
            $RetryLog.Add([pscustomobject]@{ Property = $What; Attempt = $attempt; ExceptionType = $detail.Type; HResult = $detail.HResult; Message = $_.Exception.Message; PauseMs = $delays[$attempt - 1] })
            Start-Sleep -Milliseconds $delays[$attempt - 1]
        }
    }
}

function Invoke-WinCCGrafexeOperation {
    param([object]$ObjectCollection, [object]$Operation)

    $hmiObject = $null
    $propertyCollection = $null
    $applied = New-Object 'System.Collections.Generic.List[string]'
    $listed = New-Object 'System.Collections.Generic.List[object]'
    $retryLog = New-Object 'System.Collections.Generic.List[object]'
    $result = [pscustomobject]@{
        Action = $Operation.Action
        Name = $Operation.Name
        Kind = $(if ($Operation.ActiveXProgId) { $Operation.ActiveXProgId } else { $Operation.ObjectType })
        Status = 'Failed'
        Created = $false
        AppliedProperties = @()
        ListedProperties = @()
        Retries = @()
        ErrorType = $null
        ErrorHResult = $null
        Error = $null
    }
    try {
        if ($Operation.Action -in @('update', 'list')) {
            $hmiObject = $ObjectCollection.Item($Operation.Name)
        }
        elseif ($Operation.ActiveXProgId) {
            $hmiObject = $ObjectCollection.AddActiveXControl($Operation.Name, $Operation.ActiveXProgId)
        }
        else {
            $hmiObject = $ObjectCollection.AddHMIObject($Operation.Name, $Operation.ObjectType)
        }
        if ($null -eq $hmiObject) {
            throw "WinCC did not return object '$($Operation.Name)'."
        }
        $result.Created = $Operation.Action -eq 'create'
        $propertyCollection = $hmiObject.Properties

        if ($Operation.Action -eq 'list') {
            for ($index = 1; $index -le $propertyCollection.Count; $index++) {
                $property = $null
                try {
                    $property = $propertyCollection.Item($index)
                    $listed.Add([pscustomobject]@{ Name = $property.Name; DisplayName = $property.DisplayName })
                }
                finally {
                    Remove-WinCCComReference $property
                }
            }
        }
        else {
            foreach ($propertyName in $Operation.Properties.Keys) {
                $value = $Operation.Properties[$propertyName]
                $color = $null
                if ($propertyName -eq 'BackColor') {
                    if (-not (Test-WinCCIntegerLike $value) -or $value -lt 0 -or $value -gt 16777215) {
                        throw "Property 'BackColor' could not be set: BackColor must be an integer RGB value in 0..16777215."
                    }
                    # The integer is R + 256*G + 65536*B; BackColor takes a Color, like BorderColor.
                    $colorValue = [int]$value
                    $color = [System.Drawing.Color]::FromArgb(($colorValue -band 255), (($colorValue -shr 8) -band 255), (($colorValue -shr 16) -band 255))
                }
                try {
                    # A fresh property object per attempt: a retry must not reuse a reference that just failed.
                    Invoke-WinCCComRetry -What $propertyName -RetryLog $retryLog -Action {
                        $property = $null
                        try {
                            if ($propertyName -eq 'BackColor') {
                                $hmiObject.BackColor = $color
                            }
                            elseif ($propertyName -in $script:WinCCDirectMembers) {
                                # The way the manual's VBA examples set these: obj.Left = 10, obj.GlobalColorScheme = False.
                                $hmiObject.$propertyName = $value
                            }
                            else {
                                $property = $propertyCollection.Item($propertyName)
                                if ($null -eq $property) {
                                    throw "the object has no property '$propertyName'"
                                }
                                $property.Value = $value
                            }
                            # Recorded before the readback: the value was written even if the readback disagrees.
                            if ($applied -notcontains $propertyName) {
                                $applied.Add($propertyName)
                            }
                            # Typed properties are read back: a write that was accepted but did not land must not pass.
                            if ($propertyName -in $script:WinCCDirectMembers) {
                                # The direct getter returns the property object, as in VBA; its Value is the number or Boolean.
                                $readBack = $null
                                $actual = $null
                                try {
                                    $readBack = $hmiObject.$propertyName
                                    $actual = $readBack.Value
                                }
                                finally {
                                    Remove-WinCCComReference $readBack
                                }
                                if ($actual -ne $value) {
                                    throw "readback does not match the requested value '$value' (read '$actual')"
                                }
                            }
                            elseif ($propertyName -eq 'BackColor') {
                                $property = $propertyCollection.Item($propertyName)
                                if ($property.Value -ne $value) {
                                    throw "readback does not match the requested value '$value'"
                                }
                            }
                        }
                        finally {
                            Remove-WinCCComReference $property
                        }
                    }
                }
                catch {
                    $detail = Get-WinCCExceptionDetail $_.Exception
                    $result.ErrorType = $detail.Type
                    $result.ErrorHResult = $detail.HResult
                    throw "Property '$propertyName' could not be set: $($_.Exception.Message)"
                }
            }
            if ($Operation.HasText) {
                Invoke-WinCCComRetry -What 'Text' -RetryLog $retryLog -Action { $hmiObject.Text = $Operation.Text }
                $applied.Add('Text')
            }
            if ($null -ne $Operation.BorderColorRgb) {
                $rgb = $Operation.BorderColorRgb
                Invoke-WinCCComRetry -What 'BorderColor' -RetryLog $retryLog -Action { $hmiObject.BorderColor = [System.Drawing.Color]::FromArgb($rgb[0], $rgb[1], $rgb[2]) }
                $applied.Add('BorderColor')
            }
        }
        $result.Status = 'Succeeded'
    }
    catch {
        $result.Error = $_.Exception.Message
        if ($null -eq $result.ErrorType) {
            $detail = Get-WinCCExceptionDetail $_.Exception
            $result.ErrorType = $detail.Type
            $result.ErrorHResult = $detail.HResult
        }
    }
    finally {
        Remove-WinCCComReference $propertyCollection
        Remove-WinCCComReference $hmiObject
    }
    $result.AppliedProperties = $applied.ToArray()
    $result.ListedProperties = $listed.ToArray()
    $result.Retries = $retryLog.ToArray()
    return $result
}
