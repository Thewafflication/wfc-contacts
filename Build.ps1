<#
.SYNOPSIS
Builds contacts.exe and contactctl.exe into bin.
#>
[CmdletBinding()]
param([string]$Wfc = 'wfc', [string]$Output = "$PSScriptRoot/bin")

$ErrorActionPreference = 'Stop'
if (-not (Test-Path "$PSScriptRoot/lib/wfc-dav/WfcDavClient.cls")) { throw 'lib/wfc-dav is empty. Run: git submodule update --init' }
$null = New-Item -ItemType Directory -Force $Output
& $Wfc build "$PSScriptRoot/cli/contactctl.vbp" -o "$Output/contactctl.exe" --native
if ($LASTEXITCODE) { throw 'contactctl was not built.' }
& $Wfc build "$PSScriptRoot/app/contacts.vbp" -o "$Output/contacts.exe" --gui --native
if ($LASTEXITCODE) { throw 'contacts was not built.' }
