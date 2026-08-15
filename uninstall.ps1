[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$programmaticId = 'OutlookCloseToTray.AddIn'
$classId = '{D36AFA27-325B-47AC-A24D-EF927B82F0C7}'

$registryKeys = @(
    "HKCU:\Software\Microsoft\Office\Outlook\Addins\$programmaticId",
    "HKCU:\Software\Classes\$programmaticId",
    "HKCU:\Software\Classes\CLSID\$classId"
)

foreach ($registryKey in $registryKeys) {
    if (Test-Path -LiteralPath $registryKey) {
        Remove-Item -LiteralPath $registryKey -Recurse -Force
    }
}

$installDirectory = Join-Path $env:LOCALAPPDATA 'OutlookCloseToTray'
if (Test-Path -LiteralPath $installDirectory) {
    Remove-Item -LiteralPath $installDirectory -Recurse -Force
}

Write-Output "Uninstalled $programmaticId for the current user."
