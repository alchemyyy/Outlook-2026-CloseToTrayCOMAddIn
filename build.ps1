[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$buildDirectory = Join-Path $PSScriptRoot 'build'

cmake -S $PSScriptRoot -B $buildDirectory -A x64
if ($LASTEXITCODE -ne 0) {
    throw "CMake configuration failed with exit code $LASTEXITCODE."
}

cmake --build $buildDirectory --config Release --parallel
if ($LASTEXITCODE -ne 0) {
    throw "The add-in build failed with exit code $LASTEXITCODE."
}

ctest --test-dir $buildDirectory --build-config Release --output-on-failure
if ($LASTEXITCODE -ne 0) {
    throw "The tests failed with exit code $LASTEXITCODE."
}
