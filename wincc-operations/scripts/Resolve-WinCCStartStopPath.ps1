function Resolve-WinCCStartStopPath {
    [CmdletBinding()]
    param(
        [string]$CommandPath
    )

    if (-not [string]::IsNullOrWhiteSpace($CommandPath)) {
        if (-not (Test-Path -LiteralPath $CommandPath -PathType Leaf)) {
            throw "CCStartStop executable was not found at '$CommandPath'."
        }

        return (Resolve-Path -LiteralPath $CommandPath).Path
    }

    $registryPath = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Siemens\WinCC\Setup'
    try {
        $installationPath = (Get-ItemProperty -LiteralPath $registryPath -Name 'Inst_Path' -ErrorAction Stop).Inst_Path
    }
    catch {
        throw "Could not read WinCC installation path from '$registryPath\Inst_Path'. $($_.Exception.Message)"
    }

    if ([string]::IsNullOrWhiteSpace($installationPath)) {
        throw "Registry value '$registryPath\Inst_Path' is empty."
    }

    $resolvedPath = Join-Path -Path $installationPath -ChildPath 'bin\CCStartStop.exe'
    if (-not (Test-Path -LiteralPath $resolvedPath -PathType Leaf)) {
        throw "CCStartStop executable was not found at '$resolvedPath', derived from WinCC Inst_Path '$installationPath'."
    }

    return (Resolve-Path -LiteralPath $resolvedPath).Path
}