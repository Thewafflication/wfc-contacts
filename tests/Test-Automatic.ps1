# The synchronization that starts by itself, with seconds instead of minutes.
param($Root, $Work, $Server, $Wfc, $Programs)
. "$Root/tests/Checks.ps1"
. "$Root/tests/TestTools.ps1"
$null = New-Item -ItemType Directory -Force $Work
$password = "Gr$([char]252)n:7"; $address = "${Server}paged/"; $book = 'My friends & co'

function Invoke-Windows([string]$Name, [string]$Place) {
    $run = Invoke-Ui -Program "$Programs\contacts.exe" -Script (Get-Content "$Root/tests/ui/$Name.ui") -Folder "$Work\$Place-window" `
        -Seconds 120 -Environment @{ WFC_CONTACTS_HOME = "$Work\$Place"; WFC_CONTACTS_TEST_SECONDS = '2' }
    Check "$Place, exit code" $run.Code 0
    $script:text = $run.Text
}

foreach ($place in 'home', 'other') { $null = Invoke-Contacts "$Work\$place" ('add-account', $address, '--user', 'eva') $password }
[IO.File]::WriteAllText("$Work\zoe.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Zoe Elsewhere`r`nUID:zoe`r`nEND:VCARD`r`n")
$null = Invoke-Contacts "$Work\other" 'import', "$Work\zoe.vcf", '--book', $book
CheckHas 'sent from elsewhere' (Invoke-Contacts "$Work\other" 'sync') '1 sent'
foreach ($place in 'away', 'locked') { Copy-Item -Recurse "$Work\home" "$Work\$place" }

Invoke-Windows 'automatic' 'home'
CheckHas 'came by itself' $text 'lblName.caption = Zoe Elsewhere'
CheckHas 'editing goes on' $text 'txtFirst.text = Ida'
CheckHas 'waits for the end of editing' $text '1 change to synchronize'
Check 'went by itself' (($text.TrimEnd() -split "`n")[-1] -match '^frmMain.lblStatus.caption = 2 contacts  -  synchronized at \d\d:\d\d\s*$') 'True'
CheckHas 'arrived elsewhere' (Invoke-Contacts "$Work\other" 'sync') '1 new'
CheckHas 'the contact' (Invoke-Contacts "$Work\other" 'list', 'ida') 'Ida Here'

# A server that does not answer, and a password that Windows cannot open.
foreach ($one in @('away', '(?m)^start=.*$', 'start=http://127.0.0.1:9/'), @('locked', '(?m)^password=.*$', 'password=AAAA')) {
    $file = Get-ChildItem "$Work\$($one[0])\accounts\*.txt"
    [IO.File]::WriteAllText($file.FullName, ([IO.File]::ReadAllText($file.FullName) -replace $one[1], $one[2]))
    Invoke-Windows 'automatic-off' $one[0]
    CheckHas "$($one[0]), is told" $text 'lblStatus.caption = Not synchronized: '
    CheckHas "$($one[0]), switched off" $text 'checked = False'
    Check "$($one[0]), stays off" ([IO.File]::ReadAllText("$Work\$($one[0])\settings.txt")) "automatic=0`n"
}
Report
