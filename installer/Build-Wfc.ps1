<#
.SYNOPSIS
Builds the published WFC with the Visual C++ runtime linked in: out/wfc-<version>-<arch>/wfc.exe.

.DESCRIPTION
Programs of the WFC that you install need the Visual C++ runtime, which a new
Windows does not have. Those of this one do not. The source is the version's
tag, unchanged. It needs Visual Studio 2022 (2026 for ARM64)
and takes some minutes.
#>
[CmdletBinding()]
param([string]$Version = '0.9.22', [ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64', [int]$Processes = 4)

$ErrorActionPreference = 'Stop'
$out = "$(Split-Path $PSScriptRoot)/out/wfc-$Version-$Arch"
$null = New-Item -ItemType Directory -Force $out
if (-not (Test-Path "$out/source")) {
    git -c advice.detachedHead=false clone -q --depth 1 --recurse-submodules --shallow-submodules -b $Version https://github.com/Thewafflication/wfc "$out/source"
    if ($LASTEXITCODE) { throw 'WFC was not fetched.' }
}
# (The presets of WFC name the Visual Studio of each architecture.)
Push-Location "$out/source"
try { cmake --preset "windows-$Arch-release" -B "$out/build" -DCMAKE_MSVC_RUNTIME_LIBRARY=MultiThreaded -DWFC_BUILD_TESTS=OFF | Out-Host }
finally { Pop-Location }
if ($LASTEXITCODE) { throw 'WFC was not configured.' }
cmake --build "$out/build" --config Release --target wfc -- "-m:$Processes" "-nodeReuse:false" -nologo "-v:m" | Out-Host
if ($LASTEXITCODE) { throw 'WFC was not built.' }
Copy-Item "$out/build/Release/wfc.exe" "$out/wfc.exe"
Get-Item "$out/wfc.exe"
