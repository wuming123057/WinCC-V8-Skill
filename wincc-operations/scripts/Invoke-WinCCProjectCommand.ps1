[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet(
        'Open',
        'Activate',
        'Deactivate',
        'DeactivateRedundancyChecked',
        'MaintenanceStop',
        'MaintenanceStopRedundancyChecked',
        'Close',
        'Info',
        'ConfigureServiceModeUser',
        'BackupProject',
        'RestoreProject',
        'BackupAudit',
        'RestoreAudit'
    )]
    [string]$Action,

    [string]$ProjectPath,
    [string]$Destination,
    [string]$Source,
    [string]$LogPath,
    [string]$Domain,
    [string]$UserName,
    [System.Security.SecureString]$Password,
    [string]$CommandPath
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path -Path $PSScriptRoot -ChildPath 'Resolve-WinCCStartStopPath.ps1')

function Assert-ParameterValue {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Value,

        [Parameter(Mandatory = $true)]
        [string]$ParameterName
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "Action '$Action' requires -$ParameterName."
    }
}

$arguments = New-Object System.Collections.Generic.List[string]
$displayArguments = New-Object System.Collections.Generic.List[string]
$target = 'the currently open WinCC project'
$operation = $Action
$plainTextPassword = $null
$passwordPointer = [IntPtr]::Zero

switch ($Action) {
    'Open' {
        Assert-ParameterValue -Value $ProjectPath -ParameterName 'ProjectPath'
        $arguments.Add('/o')
        $arguments.Add($ProjectPath)
        $displayArguments.Add('/o')
        $displayArguments.Add($ProjectPath)
        $target = $ProjectPath
    }
    'Activate' {
        $arguments.Add('/a')
        $displayArguments.Add('/a')
    }
    'Deactivate' {
        $arguments.Add('/d')
        $displayArguments.Add('/d')
    }
    'DeactivateRedundancyChecked' {
        $arguments.Add('/td')
        $displayArguments.Add('/td')
    }
    'MaintenanceStop' {
        $arguments.Add('/md')
        $displayArguments.Add('/md')
    }
    'MaintenanceStopRedundancyChecked' {
        $arguments.Add('/tmd')
        $displayArguments.Add('/tmd')
    }
    'Close' {
        $arguments.Add('/c')
        $displayArguments.Add('/c')
    }
    'Info' {
        if ([string]::IsNullOrWhiteSpace($LogPath)) {
            $arguments.Add('/i')
            $displayArguments.Add('/i')
        }
        else {
            $arguments.Add("/out:$LogPath")
            $displayArguments.Add("/out:$LogPath")
            $target = $LogPath
        }
    }
    'ConfigureServiceModeUser' {
        if ($null -eq $Password) {
            throw "Action '$Action' requires -Password as a SecureString."
        }
        if (-not [string]::IsNullOrWhiteSpace($Domain) -and [string]::IsNullOrWhiteSpace($UserName)) {
            throw '-Domain can only be used when -UserName is supplied.'
        }

        $arguments.Add('/su')
        $displayArguments.Add('/su')
        if (-not [string]::IsNullOrWhiteSpace($Domain)) {
            $arguments.Add("/domain:$Domain")
            $displayArguments.Add("/domain:$Domain")
        }
        if (-not [string]::IsNullOrWhiteSpace($UserName)) {
            $arguments.Add("/user:$UserName")
            $displayArguments.Add("/user:$UserName")
        }

        $passwordPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Password)
        $plainTextPassword = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($passwordPointer)
        $arguments.Add("/password:$plainTextPassword")
        $displayArguments.Add('/password:********')
    }
    'BackupProject' {
        Assert-ParameterValue -Value $Destination -ParameterName 'Destination'
        $arguments.Add('/b')
        $arguments.Add("/to:$Destination")
        $displayArguments.Add('/b')
        $displayArguments.Add("/to:$Destination")
        $target = $Destination
    }
    'RestoreProject' {
        Assert-ParameterValue -Value $Source -ParameterName 'Source'
        $arguments.Add('/r')
        $arguments.Add("/from:$Source")
        $displayArguments.Add('/r')
        $displayArguments.Add("/from:$Source")
        if (-not [string]::IsNullOrWhiteSpace($Destination)) {
            $arguments.Add("/to:$Destination")
            $displayArguments.Add("/to:$Destination")
            $target = $Destination
        }
        else {
            $target = 'the default local WinCC project folder'
        }
    }
    'BackupAudit' {
        Assert-ParameterValue -Value $Destination -ParameterName 'Destination'
        $arguments.Add('/bAudit')
        $arguments.Add("/to:$Destination")
        $displayArguments.Add('/bAudit')
        $displayArguments.Add("/to:$Destination")
        $target = $Destination
    }
    'RestoreAudit' {
        Assert-ParameterValue -Value $Source -ParameterName 'Source'
        Assert-ParameterValue -Value $Destination -ParameterName 'Destination'
        $arguments.Add('/rAudit')
        $arguments.Add("/from:$Source")
        $arguments.Add("/to:$Destination")
        $displayArguments.Add('/rAudit')
        $displayArguments.Add("/from:$Source")
        $displayArguments.Add("/to:$Destination")
        $target = $Destination
    }
}

try {
    $resolvedCommand = Resolve-WinCCStartStopPath -CommandPath $CommandPath
    Write-Verbose ("Command: {0} {1}" -f $resolvedCommand, ($displayArguments -join ' '))

    # Read-only Info queries do not mutate WinCC state and should not block non-interactive hosts with High confirmation.
    $shouldExecute = if ($Action -eq 'Info') {
        if ($WhatIfPreference) {
            [void]$PSCmdlet.ShouldProcess($target, $operation)
            $false
        }
        else {
            $true
        }
    }
    else {
        $PSCmdlet.ShouldProcess($target, $operation)
    }

    if ($shouldExecute) {
        & $resolvedCommand @arguments
        if ($LASTEXITCODE -ne 0) {
            throw "CCStartStop exited with code $LASTEXITCODE."
        }
    }
}
finally {
    $plainTextPassword = $null
    if ($passwordPointer -ne [IntPtr]::Zero) {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($passwordPointer)
    }
}