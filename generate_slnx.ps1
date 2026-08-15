[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$buildDirectoryName = 'build'
$generatorName = 'Visual Studio 18 2026'
$buildDirectory = Join-Path $PSScriptRoot $buildDirectoryName

& cmake --fresh -S $PSScriptRoot -B $buildDirectory -G $generatorName -A x64
if ($LASTEXITCODE -ne 0) {
    throw "CMake generation failed with exit code $LASTEXITCODE."
}

[System.IO.FileInfo[]]$generatedSolutions = @(
    Get-ChildItem -LiteralPath $buildDirectory -Filter '*.slnx' -File
)
if ($generatedSolutions.Count -ne 1) {
    throw "Expected one generated .slnx file in '$buildDirectory'; found $($generatedSolutions.Count)."
}

[xml]$solutionDocument = Get-Content -LiteralPath $generatedSolutions[0].FullName -Raw
[System.Xml.XmlNodeList]$projectNodes = $solutionDocument.SelectNodes('/Solution/Project')
foreach ($projectNode in $projectNodes) {
    [string]$projectPath = $projectNode.GetAttribute('Path')
    $projectNode.SetAttribute('Path', [System.IO.Path]::Combine($buildDirectoryName, $projectPath))

    [System.Xml.XmlNodeList]$dependencyNodes = $projectNode.SelectNodes('BuildDependency')
    foreach ($dependencyNode in $dependencyNodes) {
        [string]$dependencyPath = $dependencyNode.GetAttribute('Project')
        $dependencyNode.SetAttribute(
            'Project',
            [System.IO.Path]::Combine($buildDirectoryName, $dependencyPath))
    }
}

$rootSolutionPath = Join-Path $PSScriptRoot $generatedSolutions[0].Name
$writerSettings = [System.Xml.XmlWriterSettings]::new()
$writerSettings.Encoding = [System.Text.UTF8Encoding]::new($false)
$writerSettings.Indent = $true
$writerSettings.IndentChars = "`t"
$writerSettings.NewLineChars = "`r`n"

$xmlWriter = [System.Xml.XmlWriter]::Create($rootSolutionPath, $writerSettings)
try {
    $solutionDocument.Save($xmlWriter)
}
finally {
    $xmlWriter.Dispose()
}

Write-Output "Generated '$rootSolutionPath'."
