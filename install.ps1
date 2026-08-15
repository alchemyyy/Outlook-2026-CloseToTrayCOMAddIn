[CmdletBinding()]
param(
    [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$programmaticId = 'OutlookCloseToTray.AddIn'
$classId = '{D36AFA27-325B-47AC-A24D-EF927B82F0C7}'
$className = 'OutlookCloseToTray.OutlookCloseToTrayAddIn'

if (!$SkipBuild) {
    & (Join-Path $PSScriptRoot 'build.ps1')
}

$sourceAssemblyCandidates = @(
    Join-Path $PSScriptRoot 'build\Release\OutlookCloseToTray.dll'
    Join-Path $PSScriptRoot 'OutlookCloseToTray.dll'
    Join-Path (Get-Location).Path 'OutlookCloseToTray.dll'
)
$sourceAssemblyPath = $sourceAssemblyCandidates |
    Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } |
    Select-Object -First 1
if ($null -eq $sourceAssemblyPath) {
    throw "The add-in DLL was not found. Searched: $($sourceAssemblyCandidates -join ', ')."
}
$sourceDirectory = Split-Path -Parent $sourceAssemblyPath

$installDirectory = Join-Path $env:LOCALAPPDATA 'OutlookCloseToTray'
New-Item -ItemType Directory -Path $installDirectory -Force | Out-Null

$installedAssemblyPath = Join-Path $installDirectory 'OutlookCloseToTray.dll'
Copy-Item -LiteralPath $sourceAssemblyPath -Destination $installedAssemblyPath -Force

$sourcePdbPath = Join-Path $sourceDirectory 'OutlookCloseToTray.pdb'
if (Test-Path -LiteralPath $sourcePdbPath) {
    Copy-Item -LiteralPath $sourcePdbPath -Destination (Join-Path $installDirectory 'OutlookCloseToTray.pdb') -Force
}

$classesRoot = 'HKCU:\Software\Classes'
$programmaticIdKey = Join-Path $classesRoot $programmaticId
$classKey = Join-Path $classesRoot "CLSID\$classId"
$inProcessServerKey = Join-Path $classKey 'InprocServer32'

if (Test-Path -LiteralPath $programmaticIdKey) {
    Remove-Item -LiteralPath $programmaticIdKey -Recurse -Force
}
if (Test-Path -LiteralPath $classKey) {
    Remove-Item -LiteralPath $classKey -Recurse -Force
}

New-Item -Path $programmaticIdKey -Force | Out-Null
Set-Item -Path $programmaticIdKey -Value $className
New-Item -Path (Join-Path $programmaticIdKey 'CLSID') -Force | Out-Null
Set-Item -Path (Join-Path $programmaticIdKey 'CLSID') -Value $classId

New-Item -Path $classKey -Force | Out-Null
Set-Item -Path $classKey -Value $className
New-Item -Path (Join-Path $classKey 'ProgId') -Force | Out-Null
Set-Item -Path (Join-Path $classKey 'ProgId') -Value $programmaticId

New-Item -Path $inProcessServerKey -Force | Out-Null
Set-Item -Path $inProcessServerKey -Value $installedAssemblyPath
New-ItemProperty -Path $inProcessServerKey -Name 'ThreadingModel' -Value 'Apartment' -PropertyType String -Force | Out-Null

$outlookAddInKey = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$programmaticId"
New-Item -Path $outlookAddInKey -Force | Out-Null
New-ItemProperty -Path $outlookAddInKey -Name 'FriendlyName' -Value 'Close Outlook to Tray' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $outlookAddInKey -Name 'Description' -Value 'Closes Outlook Explorer windows while keeping the last one available in the notification area.' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $outlookAddInKey -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $outlookAddInKey -Name 'CommandLineSafe' -Value 0 -PropertyType DWord -Force | Out-Null

$comType = [Type]::GetTypeFromProgID($programmaticId, $true)
$comInstance = [Activator]::CreateInstance($comType)
try {
    $interfaceId = [Guid]'B65AD801-ABAF-11D0-BB8B-00A0C90F2744'
    $unknownPointer = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($comInstance)
    try {
        $interfacePointer = [IntPtr]::Zero
        $queryResult = [Runtime.InteropServices.Marshal]::QueryInterface(
            $unknownPointer,
            [ref]$interfaceId,
            [ref]$interfacePointer)
        if ($interfacePointer -ne [IntPtr]::Zero) {
            [Runtime.InteropServices.Marshal]::Release($interfacePointer) | Out-Null
        }
        if ($queryResult -ne 0) {
            throw ('The installed COM class does not expose IDTExtensibility2: 0x{0:X8}' -f ([uint32]$queryResult))
        }
    }
    finally {
        [Runtime.InteropServices.Marshal]::Release($unknownPointer) | Out-Null
    }
}
finally {
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($comInstance) | Out-Null
}

Write-Output "Installed $programmaticId for the current user."
Write-Output 'Restart Outlook once to load it.'
