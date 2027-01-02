<#
.SYNOPSIS
Installs WFC Contacts with WPM for real, starts it and removes it.

.DESCRIPTION
For a Windows that is thrown away afterwards: the machine of a build service or
Windows Sandbox. It refuses to run elsewhere. WPM gets a data folder of its own.

.PARAMETER Package
The package to install ...

.PARAMETER Repository
... or the address of a repository, from which WPM takes the newest one.

.PARAMETER Key
The public key to trust. Without it the package is taken unsigned.
#>
param([string]$Package, [string]$Repository, [string]$Key, [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][ValidateSet('x86', 'x64', 'arm64')][string]$Arch,
    [Parameter(Mandatory)][string]$Wpm, [string]$Work = "$PSScriptRoot/../out/tests/package")

$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS -and -not (Test-Path 'C:\Users\WDAGUtilityAccount')) { throw 'Only for GitHub Actions or Windows Sandbox.' }
$name = 'wfc-contacts'
$folder = "$env:LOCALAPPDATA\Programs\WFC Contacts"
$program = "$folder\contacts.exe"
$entry = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\WfcContacts'
if (Test-Path $Work) { Remove-Item -Recurse -Force $Work }
$Work = (New-Item -ItemType Directory -Force $Work).FullName
$env:WPM_DATA_DIR = "$Work\wpm"
$env:WFC_CONTACTS_HOME = "$Work\home"
# (The start menu of an account that never signed in is not there yet.)
$null = [Environment]::GetFolderPath('Programs', 'Create')
$link = Join-Path ([Environment]::GetFolderPath('Programs')) 'WFC Contacts.lnk'
$script:passed = $script:wrong = 0

function Check([string]$Name, $Got, $Wanted) {
    if ("$Got" -ceq "$Wanted") { $script:passed++; "pass  $Name"; return }
    $script:wrong++
    "FAIL  $Name`n  got    [$Got]`n  wanted [$Wanted]"
}
function Invoke-Wpm {
    $script:text = & $Wpm @args 2>&1 | Out-String
    $script:code = $LASTEXITCODE
    Write-Host "> wpm $args`n$text"
}
function Get-Version { (Get-ItemProperty $entry -ErrorAction SilentlyContinue).DisplayVersion }
function Wait-Gone { for ($i = 0; $i -lt 100 -and (Test-Path $folder); $i++) { Start-Sleep -Milliseconds 200 }; -not (Test-Path $folder) }

Check 'nothing there before' "$(Test-Path $folder) $(Get-Version)" 'False '
if ($Repository) { $install = 'install', $name, '--arch', $Arch } else { $install = 'install', (Resolve-Path $Package).ProviderPath }
if ($Key) {
    if (-not $Repository) {
        Invoke-Wpm verify (Resolve-Path $Package).ProviderPath
        Check 'not accepted before the key is trusted' ($code -ne 0) 'True'
    }
    Invoke-Wpm trust add (Resolve-Path $Key).ProviderPath
    Check 'trust' $code 0
} else { $install += '--allow-unsigned' }
if ($Repository) {
    Invoke-Wpm repo add $Repository
    Check 'repo add' $code 0
    Invoke-Wpm update
    Check 'update' $code 0
}
Invoke-Wpm @install
Check 'install' $code 0
Check 'version' (Get-Version) $Version
Check 'start menu' $(if (Test-Path $link) { (New-Object -ComObject WScript.Shell).CreateShortcut($link).TargetPath }) $program
$bytes = [IO.File]::ReadAllBytes($program)
Check 'processor' ('{0:x}' -f [BitConverter]::ToUInt16($bytes, [BitConverter]::ToInt32($bytes, 60) + 4)) @{ x86 = '14c'; x64 = '8664'; arm64 = 'aa64' }[$Arch]
[IO.File]::WriteAllText("$Work\one.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Eva Example`r`nEND:VCARD`r`n")
$null = & "$folder\contactctl.exe" import "$Work\one.vcf"
Check 'contactctl imports' $LASTEXITCODE 0
Check 'contactctl lists' (& "$folder\contactctl.exe" list | Out-String).Contains('Eva Example') 'True'

$process = Start-Process $program -PassThru
for ($i = 0; $i -lt 150 -and -not $process.HasExited -and -not $process.MainWindowTitle; $i++) { Start-Sleep -Milliseconds 200; $process.Refresh() }
Start-Sleep 2
Check 'Contacts runs' $process.HasExited 'False'
Check 'its window' $process.MainWindowTitle.Contains('Contacts') 'True'
if (-not $process.HasExited) { $null = $process.CloseMainWindow() }
Check 'Contacts ends' $process.WaitForExit(20000) 'True'
if (-not $process.HasExited) { Stop-Process $process; $process.WaitForExit() }

# As after an update: the version before goes from WPM, the programs stay.
Set-ItemProperty $entry DisplayVersion '999.0.0'
Invoke-Wpm remove "$name-$Arch-$Version"
Check 'remove an older version' $code 0
Check 'the newer programs stay' "$(Test-Path $program) $(Get-Version)" 'True 999.0.0'
Set-ItemProperty $entry DisplayVersion '0.0.9'
Invoke-Wpm @install
Check 'install over an older one' "$code $(Get-Version)" "0 $Version"

Invoke-Wpm remove "$name-$Arch-$Version"
Check 'remove' $code 0
Check 'folder is gone' (Wait-Gone) 'True'
Check 'entry and shortcut are gone' "$(Test-Path $entry) $(Test-Path $link)" 'False False'
Check 'the contacts stay' (@(Get-ChildItem $env:WFC_CONTACTS_HOME -Recurse -File).Count -gt 0) 'True'
"$script:passed passed, $script:wrong failed ($Arch, $([Runtime.InteropServices.RuntimeInformation]::OSArchitecture) Windows, $(if ($Key) { 'signed' } else { 'unsigned' }))"
exit $script:wrong
