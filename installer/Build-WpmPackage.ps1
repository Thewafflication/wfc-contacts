<#
.SYNOPSIS
Puts a setup program into a WPM package: wfc-contacts-<architecture>-<version>.zip.

.DESCRIPTION
WPM runs the setup program silently, so there is one WFC Contacts on a PC and
one entry in the list of apps, whichever way it came. Architecture and version
are those in the name of the setup program.

.PARAMETER SigningKey
File with the private key of the releases. Without it the package is unsigned.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Setup, [Parameter(Mandatory)][string]$Wpm, [string]$SigningKey, [string]$Output = "$PSScriptRoot/../out/packages")

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$name = 'wfc-contacts'
$product = 'WFC Contacts'
$entry = 'HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\WfcContacts'
$about = 'Address book with vCard import and export and CardDAV synchronization'

if ((Split-Path -Leaf $Setup) -notmatch "^$name-setup-(x86|x64|arm64)-(\d+\.\d+\.\d+)\.exe$") { throw "Not a setup program of ${product}: $Setup" }
$architecture, $version = $Matches[1, 2]
$work = "$root/out/package-files-$architecture"
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
$null = New-Item -ItemType Directory -Force "$work/.wpm", $Output
Copy-Item $Setup "$work/$name-setup.exe"
Copy-Item "$root/LICENSE" "$work/LICENSE.txt"

# (start /wait: a .cmd would not wait for a program with windows everywhere.)
$run = @"
set "LOG=%TEMP%\$name-wpm.log"
start "" /wait "%~dp0..\$name-setup.exe" /silent {0}"/log:%LOG%"
set "CODE=%ERRORLEVEL%"
if exist "%LOG%" type "%LOG%"
exit /b %CODE%
"@
$install = "@echo off`nsetlocal`n" + ($run -f '')
# An update does not run the remove.cmd of the version before. That one can be
# removed from WPM later, and must leave the newer programs alone.
$remove = @"
@echo off
setlocal
set "FOUND="
for /f "tokens=2,*" %%A in ('reg query "$entry" /v DisplayVersion 2^>nul') do set "FOUND=%%B"
if not defined FOUND (
  echo $product is not installed for this user; nothing to remove.
  exit /b 0
)
if not "%FOUND%"=="$version" (
  echo $product %FOUND% is installed, not $version; it stays.
  exit /b 0
)
$($run -f '/remove ')
"@
$package = @"
name=$name
version=$version
arch=$architecture
debug=false
description=$about
tags=contacts,carddav,vcard,windows
license=GPL-3.0-only
maintainer=Jordan Waughtal
homepage=https://github.com/Thewafflication/$name
repo=https://github.com/Thewafflication/$name
source-revision=$(git -C $root rev-parse HEAD)
"@
foreach ($file in @{ 'install.cmd' = $install; 'remove.cmd' = $remove; 'package.txt' = $package; 'wpmignore.txt' = '.wpm/' }.GetEnumerator()) {
    [IO.File]::WriteAllText("$work/.wpm/$($file.Key)", ($file.Value -replace "`r?`n", "`r`n") + "`r`n", [Text.Encoding]::ASCII)
}
$arguments = 'build', (Resolve-Path $work).ProviderPath, (Resolve-Path $Output).ProviderPath
if ($SigningKey) { $arguments += '--sign', (Resolve-Path $SigningKey).ProviderPath }
& $Wpm @arguments | Out-Host
if ($LASTEXITCODE) { throw 'WPM did not build the package.' }
Get-Item "$Output/$name-$architecture-$version.zip"
