<#
.SYNOPSIS
Builds the package without a setup program: out/package/wfc-contacts-<arch>-<version>.zip.

.DESCRIPTION
It builds both programs and gives them their icon and the present look of
Windows. The files also stay in out/package/<arch>, where Build-Installer.ps1
takes them. The version is that of app/contacts.vbp.

.PARAMETER Wfc
The wfc.exe to build with, of the same architecture. To give the package away,
take one with the Visual C++ runtime linked in (Build-Wfc.ps1).
#>
[CmdletBinding()]
param([string]$Wfc = 'wfc', [ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64')

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$tools = "$root/lib/wfc-setup/tools"
if (-not (Test-Path $tools)) { throw 'lib/wfc-setup is empty. Run: git submodule update --init' }
$project = [IO.File]::ReadAllText("$root/app/contacts.vbp")
$version = ('Major', 'Minor', 'Revision' | ForEach-Object { [regex]::Match($project, "(?m)^${_}Ver=(\d+)").Groups[1].Value }) -join '.'
$folder = "$root/out/package/$Arch"

& "$root/Build.ps1" -Wfc $Wfc -Output $folder | Out-Host
$machine = @{ 0x14c = 'x86'; 0x8664 = 'x64'; 0xaa64 = 'arm64' }
foreach ($name in 'contacts.exe', 'contactctl.exe') {
    & "$tools/Add-WindowsStyles.ps1" -Path "$folder/$name" -Icon "$PSScriptRoot/art/contacts.ico"
    $bytes = [IO.File]::ReadAllBytes("$folder/$name")
    $is = $machine[[int][BitConverter]::ToUInt16($bytes, [BitConverter]::ToInt32($bytes, 0x3c) + 4)]
    if ($is -ne $Arch) { throw "$name is $is, not $Arch. Take a wfc.exe of that architecture." }
}
if ([Text.Encoding]::Latin1.GetString($bytes).Contains('VCRUNTIME140.dll')) {
    Write-Warning 'These programs need the Visual C++ runtime, which a new Windows does not have. See docs/design.md.'
}
Copy-Item "$root/LICENSE" "$folder/LICENSE.txt"
$zip = "$root/out/package/wfc-contacts-$Arch-$version.zip"
Compress-Archive ('contacts.exe', 'contactctl.exe', 'LICENSE.txt' | ForEach-Object { "$folder/$_" }) $zip -Force
Get-Item $zip
