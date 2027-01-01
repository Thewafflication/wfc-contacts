# The setup program without a window, and what it refuses.
param($Root, $Work, $Server, $Wfc, $Programs)
. "$Root/tests/Checks.ps1"
. "$Root/tests/TestTools.ps1"
. "$Root/tests/InstallerTools.ps1"
$folder = "$Work\J$([char]252)rgen & co\Contacts"

Invoke-Setup '/nonsense'
Check 'unknown option' $code 3
Invoke-Setup '/folder:Contacts'
Check 'half a path' $code 3
Invoke-Setup '/remove'
Check 'nothing to remove' "$code $($log.Contains('not installed'))" '0 True'
Check 'nothing written' (Test-Path "$Work\pc") 'False'

Invoke-Setup "/folder:$folder", '/novcf'
Check 'installed' "$code $(@(Get-ChildItem -LiteralPath $folder).Count)" '0 4'
Check 'start menu' (Get-Target 'Programs') "$folder\contacts.exe"
Check 'no desktop' (Test-Path "$Work\pc\Desktop") 'False'
Check 'no file type' (Get-Entry '' 'Classes\WfcContacts.vcf') ''

# Contacts is open: nothing changes, neither by an update nor by a removal.
[IO.File]::WriteAllLines("$Work\open.ui", @('wait 60000', 'click frmMain.mnuExit'))
$hold = Start-ThreadJob -ArgumentList "$Root/tests/TestTools.ps1", "$folder\contacts.exe", "$Work\open.ui", "$Work\home" -ScriptBlock {
    param($tools, $program, $script, $place)
    . $tools
    Invoke-Hidden -Program $program -Arguments '--ui-script', $script -Environment @{ WFC_CONTACTS_HOME = $place } -Seconds 90
}
for ($i = 0; $i -lt 100 -and -not (Test-Path "$Work\home"); $i++) { Start-Sleep -Milliseconds 100 }
Invoke-Setup @()
Check 'open, no update' "$code $($log.Contains('Contacts is open'))" '1 True'
Invoke-Setup '/remove'
Check 'open, no removal' "$code $(@(Get-ChildItem -LiteralPath $folder).Count) $(Get-Entry 'DisplayVersion')" "1 4 $version"
Get-Process contacts -ErrorAction SilentlyContinue | Where-Object Path -EQ "$folder\contacts.exe" | Stop-Process
$null = Receive-Job $hold -Wait

# The line that Windows keeps for the removal, as it is.
[IO.File]::WriteAllText("$folder\mine.txt", 'mine')
$line = Get-Entry 'QuietUninstallString'
# (The pause keeps the desktop of the test for the cmd.exe that deletes setup.exe.)
[IO.File]::WriteAllText("$Work\remove.cmd", "@chcp 65001 >nul`r`n@$line`r`n@set code=%errorlevel%`r`n@ping -n 6 127.0.0.1 >nul`r`n@exit /b %code%`r`n")
$code = Invoke-Hidden -Program $env:ComSpec -Arguments '/d', '/c', "$Work\remove.cmd" -Environment $environment
Check 'removed' "$code $(Wait-Gone "$folder\setup.exe")" '0 True'
Check 'another file stays' ((Get-ChildItem -LiteralPath $folder).Name -join ' ') 'mine.txt'
Check 'no entry' (Get-Entry 'DisplayName') ''
Remove-TestKey
Report
