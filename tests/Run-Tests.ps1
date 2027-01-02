<#
.SYNOPSIS
Builds the programs and tests them: cards and books, the command line, the
Contacts folder, and the windows, with a CardDAV server of its own on 127.0.0.1.

.DESCRIPTION
Python 3.9 or later and openssl (it comes with Git) must be there. The windows
open on a desktop of their own, so nothing shows while the tests run. Pictures
of them are in out/tests/<name>/shots afterwards. All data are made up.

-Programs takes built programs from a folder instead, for example the installed
ones. The setup program is tested only if it was built: installer/Build-Installer.ps1.

-Real runs the programs against another server instead, for example Radicale on
this PC. The user should have no address book there yet.

-Only names the tests to run, such as Core, Folder. -Together is how many run at
once: 2 on a slow PC, where the windows would take longer than the tests wait.

.EXAMPLE
./tests/Run-Tests.ps1

.EXAMPLE
./tests/Run-Tests.ps1 -Real http://127.0.0.1:5232/ -User eva -Password example

#>
[CmdletBinding()]
param(
    [string]$Wfc = 'wfc',
    [string]$Python = 'python',
    [string]$Programs = '',
    [string]$Real = '',
    [string]$User = 'eva',
    [string]$Password = 'example',
    [string[]]$Only = @(),
    [int]$Together = 8
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$work = Join-Path $root 'out/tests'
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
$null = New-Item -ItemType Directory -Force $work
$work = (Resolve-Path $work).Path

if ($Programs) { $null = New-Item -ItemType Directory "$work/bin"; Copy-Item "$Programs/*.exe" "$work/bin" }
else { & "$root/Build.ps1" -Wfc $Wfc -Output "$work/bin" }
$names = 'Core', 'CommandLine', 'Folder', 'Windows', 'WindowsAccount', 'Automatic'
if (Get-ChildItem "$root/out/installer/*.exe" -ErrorAction SilentlyContinue) { $names += 'InstallerWizard', 'InstallerSilent' }
else { 'skip  Installer  (not built)' }
if ($Only) { $names = $names | Where-Object { $_ -in $Only } }

if ($Real) {
    $more = @{ Root = $root; Server = $Real; Wfc = $Wfc; Programs = "$work\bin"; User = $User; Password = $Password }
    $failed = 0
    # (One after the other: they use the same address book.)
    foreach ($name in 'WindowsAccount', 'Real') {
        $lines = @(& "$root/tests/Test-$name.ps1" @more -Work "$work\$name" | ForEach-Object { "$_" })
        $good = $lines[-1] -match '^[1-9]\d* passed, 0 failed'
        if (-not $good) { $failed++ }
        "$(if ($good) { 'pass' } else { 'FAIL' })  $name  $(if ($good) { $lines[-1] } else { "`n" + ($lines -join "`n") })"
    }
    exit $failed
}

$openssl = Split-Path (Get-Command git).Source | Split-Path | Join-Path -ChildPath 'usr/bin'
if (-not (Get-Command openssl -ErrorAction SilentlyContinue)) { $env:PATH += ";$openssl" }
$server = Start-Process $Python -ArgumentList "`"$root/lib/wfc-dav/tests/server.py`"", "`"$work\ports`"" -PassThru -WindowStyle Hidden
try {
    for ($i = 0; $i -lt 100 -and -not (Test-Path "$work\ports"); $i++) { Start-Sleep -Milliseconds 100 }
    if (-not (Test-Path "$work\ports")) { throw 'The test server did not start.' }
    $address = "http://127.0.0.1:$(((Get-Content "$work\ports") -split ' ')[0])/"

    # Each has a folder and a part of the server of its own, so they run at once.
    $jobs = foreach ($name in $names) {
        Start-ThreadJob -ThrottleLimit $Together -Name $name -ArgumentList $name, $root, $work, $address, $Wfc -ScriptBlock {
            param($name, $root, $work, $address, $wfc)
            & "$root/tests/Test-$name.ps1" -Root $root -Work "$work\$name" -Server $address -Wfc $wfc -Programs "$work\bin"
        }
    }
    $failed = 0
    foreach ($job in $jobs) {
        $lines = @(Receive-Job $job -Wait -ErrorAction Continue 2>&1 | ForEach-Object { "$_" })
        $good = $job.State -eq 'Completed' -and $lines[-1] -match '^[1-9]\d* passed, 0 failed'
        if (-not $good) { $failed++ }
        "$(if ($good) { 'pass' } else { 'FAIL' })  $($job.Name)  $([int]($job.PSEndTime - $job.PSBeginTime).TotalSeconds) s  $(if ($good) { $lines[-1] } else { "`n" + ($lines -join "`n") })"
    }
}
finally { Stop-Process $server -ErrorAction SilentlyContinue }
exit $failed
