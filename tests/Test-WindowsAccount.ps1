# The windows with an account, and contactctl as the other PC.
param($Root, $Work, $Server, $Wfc, $Programs, $User = 'eva', $Password = '')
. "$Root/tests/Checks.ps1"
. "$Root/tests/TestTools.ps1"
$null = New-Item -ItemType Directory -Force $Work
# (Without a password it is the test server, and its part that wants Digest.)
$address = $Server
if (-not $Password) { $Password = 'digest7'; $address = "${Server}digest/" }

# (Test-Automatic does the other.)
$null = New-Item -ItemType Directory -Force "$Work\home"
[IO.File]::WriteAllText("$Work\home\settings.txt", "automatic=0`n")

function Invoke-Windows([string]$Name) {
    $script = (Get-Content "$Root/tests/ui/$Name.ui").Replace('@SERVER@', $address).Replace('@PASSWORD@', $password).Replace('@USER@', $User)
    $run = Invoke-Ui -Program "$Programs\contacts.exe" -Script $script -Folder "$Work\$Name" -Seconds 120 -Environment @{ WFC_CONTACTS_HOME = "$Work\home" }
    Check "$Name, exit code" $run.Code 0
    $script:text = $run.Text
}

$null = Invoke-Contacts "$Work\other" ('add-account', $address, '--user', $User) $password
Invoke-Windows 'account'
CheckHas 'wrong password' $text 'lblProblem.caption = The server does not accept the user or the password'
CheckHas 'waits' $text '1 change to synchronize'
CheckHas 'sent' $text '1 sent'
CheckHas 'the other PC has it' (Invoke-Contacts "$Work\other" 'sync') '1 new'
$null = Invoke-Contacts "$Work\other" 'export', "$Work\kim.vcf", 'kim'
[IO.File]::WriteAllText("$Work\kim.vcf", [IO.File]::ReadAllText("$Work\kim.vcf").Replace('END:VCARD', "NOTE:From elsewhere`r`nEND:VCARD"))
$books = Invoke-Contacts "$Work\other" 'books'
$book = ($books -split "`n" | Where-Object { $_ -match '  1 contacts' }).Substring(0, 8)
$null = Invoke-Contacts "$Work\other" 'import', "$Work\kim.vcf", '--book', $book
CheckHas 'changed elsewhere' (Invoke-Contacts "$Work\other" 'sync') '1 sent'
Invoke-Windows 'conflict'
CheckHas 'conflict shows' $text 'lblConflict.visible = True'
CheckHas 'the note of the server' $text 'From elsewhere'
CheckHas 'my note' $text 'From the window'
CheckHas 'conflict ends' $text 'lblConflict.visible = False'
CheckHas 'mine was sent' $text '1 sent'
$null = Invoke-Contacts "$Work\other" 'sync'
CheckHas 'the other PC has mine' (Invoke-Contacts "$Work\other" 'show', 'kim') 'NOTE:From the window'
Report
