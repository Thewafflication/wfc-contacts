<#
.SYNOPSIS
Builds the setup program of WFC Contacts: out/installer/wfc-contacts-setup-<arch>-<version>.exe.

.DESCRIPTION
It builds the programs (Build-Package.ps1) and puts its programs into one setup
program. The version is that of app/contacts.vbp.

.PARAMETER Wfc
The wfc.exe to build with, of the same architecture. Programs of the released
WFC need the Visual C++ runtime, which a new Windows does not have; for a setup
that works everywhere take one that has it linked in (Build-Wfc.ps1).

.PARAMETER Output
The setup program to write.

.PARAMETER Version
Another version than that of the project, for the tests.
#>
[CmdletBinding()]
param([string]$Wfc = 'wfc', [ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64', [string]$Output, [string]$Version)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$tools = "$root/lib/wfc-setup/tools"
if (-not (Test-Path $tools)) { throw 'lib/wfc-setup is empty. Run: git submodule update --init' }
if (-not $Version) {
    $project = [IO.File]::ReadAllText("$root/app/contacts.vbp")
    $Version = ('Major', 'Minor', 'Revision' | ForEach-Object { [regex]::Match($project, "(?m)^${_}Ver=(\d+)").Groups[1].Value }) -join '.'
}
if (-not $Output) { $Output = "$root/out/installer/wfc-contacts-setup-$Arch-$Version.exe" }
$Output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
$work = "$Output.files"
$null = New-Item -ItemType Directory -Force "$work/files"

& "$PSScriptRoot/Build-Package.ps1" -Wfc $Wfc -Arch $Arch | Out-Host
$files = 'contacts.exe', 'contactctl.exe', 'LICENSE.txt'
foreach ($name in $files) { Copy-Item "$root/out/package/$Arch/$name" "$work/files/$name" }
Compress-Archive ($files | ForEach-Object { "$work/files/$_" }) "$work/files.zip" -Force

$items = @("files=$work/files.zip", "license=$root/LICENSE", "icon=$PSScriptRoot/art/contacts.ico")
foreach ($name in 'side', 'side@150', 'side@200', 'corner', 'corner@150', 'corner@200') { $items += "$name=$PSScriptRoot/art/$name.bmp" }
& "$tools/New-ResourceFile.ps1" -Output "$PSScriptRoot/program/Payload.res" -Items $items
$size = ($files | ForEach-Object { (Get-Item "$work/files/$_").Length } | Measure-Object -Sum).Sum
# (With the setup program itself, which stays for the removal.)
$size += (Get-Item (Get-Command $Wfc).Source).Length + (Get-Item "$PSScriptRoot/program/Payload.res").Length
$module = @"
Attribute VB_Name = "Payload"
Option Explicit

' Written by Build-Installer.ps1: what this setup program carries.

Public Const PayloadVersion As String = "$Version"
Public Const PayloadPublisher As String = "Waughtal"
Public Const PayloadFiles As String = "$($files -join '|')"
Public Const PayloadKilobytes As Long = $([int]($size / 1KB))
"@
[IO.File]::WriteAllText("$PSScriptRoot/program/Payload.bas", ($module -replace "`r?`n", "`r`n") + "`r`n")
& $Wfc build "$PSScriptRoot/program/ContactsInstaller.vbp" -o $Output --gui --native --target host
if ($LASTEXITCODE) { throw 'The setup program was not built.' }
& "$tools/Add-WindowsStyles.ps1" -Path $Output -Icon "$PSScriptRoot/art/contacts.ico"
Get-Item -LiteralPath $Output
