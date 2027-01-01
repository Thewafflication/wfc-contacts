# The setup program as a user sees it: install, update, remove.
param($Root, $Work, $Server, $Wfc, $Programs)
. "$Root/tests/Checks.ps1"
. "$Root/tests/TestTools.ps1"
. "$Root/tests/InstallerTools.ps1"
$place = "$Work\My programs"
$null = New-Item -ItemType Directory $place
[IO.File]::WriteAllText("$place\mine.txt", 'mine')
$folder = "$place\WFC Contacts"

$text = Invoke-Wizard 'install' @('next', 'next', 'let frmWfcSetup.txtFolder text Contacts', 'next', 'get frmWfcSetup.lblHeading caption',
    "let frmWfcSetup.txtFolder text $place\", 'click frmWfcSetup.chkChoice(0)', 'screenshot frmWfcSetup options', 'next', 'screenshot frmWfcSetup ready', 'next')
CheckHas 'installed' $text 'lblTitle.caption = WFC Contacts is ready'
Check 'a folder of its own' ((Get-ChildItem $folder).Name -join ' ') 'contactctl.exe contacts.exe LICENSE.txt setup.exe'
Check 'start menu' (Get-Target 'Programs') "$folder\contacts.exe"
Check 'desktop' (Get-Target 'Desktop') "$folder\contacts.exe"
Check 'version' (Get-Entry 'DisplayVersion') $version
Check 'opens vCards' (Get-Entry '' 'Classes\WfcContacts.vcf\shell\open\command') "`"$folder\contacts.exe`" `"%1`""
$Programs = $folder
$null = Invoke-Contacts "$Work\home" 'list'
Check 'the program runs' $code 0
Check 'nothing left unpacked' @(Get-ChildItem "$Work\temp\wfc-contacts-setup-*").Count 0

# As if an older one were there.
[IO.File]::WriteAllText("$folder\contacts.exe", 'old')
$null = [Microsoft.Win32.Registry]::SetValue("$key\Uninstall\WfcContacts".Replace('HKCU', 'HKEY_CURRENT_USER'), 'DisplayVersion', '0.0.9')
$text = Invoke-Wizard 'update' @('next', 'get frmWfcSetup.optChoice(0) caption', 'screenshot frmWfcSetup action', 'next', 'next')
CheckHas 'offers the update' $text "&Update to $version"
CheckHas 'updated' $text 'WFC Contacts is ready'
Check 'the new program' ((Get-Item "$folder\contacts.exe").Length -gt 1MB) 'True'
Check 'the new version' (Get-Entry 'DisplayVersion') $version
Check 'desktop stays' (Get-Target 'Desktop') "$folder\contacts.exe"

$text = Invoke-Wizard 'remove' @('next', 'next') '/remove' "$folder\setup.exe"
CheckHas 'removed' $text 'WFC Contacts was removed'
Check 'the folder goes' (Wait-Gone $folder) 'True'
Check 'other files stay' ([IO.File]::ReadAllText("$place\mine.txt")) 'mine'
Check 'no shortcuts' @(Get-ChildItem "$Work\pc" -Recurse -File).Count 0
Check 'no entry' (Get-Entry 'DisplayName') ''
Check 'no file type' (Get-Entry '' 'Classes\WfcContacts.vcf') ''
Check 'contacts stay' (Test-Path "$Work\home") 'True'
Remove-TestKey
Report
