[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)]
    [string]$Destination,

    [Parameter(Mandatory = $true)]
    [datetime]$DailyAt,

    [string]$CommandPath,

    [string]$TaskName = 'WinCC Project Backup',
    [string]$TaskUser,
    [System.Security.SecureString]$TaskPassword,
    [switch]$Force
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path -Path $PSScriptRoot -ChildPath 'Resolve-WinCCStartStopPath.ps1')

if (-not (Test-Path -LiteralPath $Destination -PathType Container)) {
    throw "Backup destination '$Destination' does not exist or is not accessible to the current user."
}
if ([string]::IsNullOrWhiteSpace($TaskUser) -and $null -ne $TaskPassword) {
    throw '-TaskPassword can only be used with -TaskUser.'
}
if (-not [string]::IsNullOrWhiteSpace($TaskUser) -and $null -eq $TaskPassword) {
    throw 'Unattended registration with -TaskUser also requires -TaskPassword as a SecureString.'
}

$resolvedCommand = Resolve-WinCCStartStopPath -CommandPath $CommandPath
$actionArguments = '/b /to:"{0}"' -f $Destination.Replace('"', '\"')
$taskAction = New-ScheduledTaskAction `
    -Execute $resolvedCommand `
    -Argument $actionArguments `
    -WorkingDirectory (Split-Path -Parent $resolvedCommand)
$trigger = New-ScheduledTaskTrigger -Daily -At $DailyAt
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable

$registerParameters = @{
    TaskName = $TaskName
    Action = $taskAction
    Trigger = $trigger
    Settings = $settings
    Description = "Back up the active WinCC Runtime project to $Destination"
}
if ($Force) {
    $registerParameters.Force = $true
}

$plainTextPassword = $null
$passwordPointer = [IntPtr]::Zero
try {
    if ([string]::IsNullOrWhiteSpace($TaskUser)) {
        $currentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        $registerParameters.Principal = New-ScheduledTaskPrincipal `
            -UserId $currentUser `
            -LogonType Interactive `
            -RunLevel Highest
    }
    else {
        $passwordPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($TaskPassword)
        $plainTextPassword = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($passwordPointer)
        $registerParameters.User = $TaskUser
        $registerParameters.Password = $plainTextPassword
        $registerParameters.RunLevel = 'Highest'
    }

    if ($PSCmdlet.ShouldProcess($TaskName, "Register daily WinCC backup task at $($DailyAt.ToString('HH:mm'))")) {
        Register-ScheduledTask @registerParameters
    }
}
finally {
    $plainTextPassword = $null
    if ($passwordPointer -ne [IntPtr]::Zero) {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($passwordPointer)
    }
}