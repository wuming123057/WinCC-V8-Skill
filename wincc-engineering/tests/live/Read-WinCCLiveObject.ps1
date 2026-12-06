[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ConfirmedPictureName,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string[]]$ObjectNames
)

& (Join-Path $PSScriptRoot '..\..\scripts\Read-WinCCLiveObject.ps1') @PSBoundParameters
