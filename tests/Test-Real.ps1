# contactctl against a CardDAV server that somebody else wrote.
param($Root, $Work, $Server, $Wfc, $Programs, $User, $Password)
. "$Root/tests/Checks.ps1"
$null = New-Item -ItemType Directory -Force $Work
$one = "$Work\one"; $two = "$Work\two"; $tag = [guid]::NewGuid().ToString('N').Substring(0, 8)
$uid = [guid]::NewGuid().ToString(); $ada = "Ada$tag"
# All that a server may stumble over: a photo, folds, groups of lines, unknown properties, other letters.
$photo = [Convert]::ToBase64String([byte[]](0x89, 0x50, 0x4E, 0x47) + [byte[]](1..3000 | ForEach-Object { $_ % 251 }))
$card = @("BEGIN:VCARD", "VERSION:4.0", "FN:$ada M$([char]252)ller", "N:M$([char]252)ller;$ada;;;", "UID:urn:uuid:$uid",
    "TEL;TYPE=cell;PREF=1:+1 555 0100", "item1.TEL:+1 555 0101", "item1.X-ABLabel:boat", "EMAIL;TYPE=home:ada@example.com",
    "ADR;TYPE=home:;;1 Main St\, left;Springfield;;12345;Nowhere", "BDAY:--0412", "NOTE:One\nTwo\, three\; four $([char]0x416)",
    "X-ODD;A=b:c;d", "PHOTO:data:image/png;base64,$photo", "END:VCARD", "") -join "`r`n"
$group = @("BEGIN:VCARD", "VERSION:4.0", "FN:Group$tag", "KIND:group", "UID:urn:uuid:$([guid]::NewGuid())", "MEMBER:urn:uuid:$uid", "END:VCARD", "") -join "`r`n"
[IO.File]::WriteAllText("$Work\in.vcf", $card + $group)

CheckHas 'wrong password' (Invoke-Contacts $one ('add-account', $Server, '--user', $User) 'wrong') 'password'
$found = Invoke-Contacts $one ('add-account', $Server, '--user', $User) $Password
CheckHas 'account' $found 'Found '
$null = Invoke-Contacts $two ('add-account', $Server, '--user', $User) $Password
$book = ($found -split "`n" | Where-Object { $_ -match 'Found (.+)' } | ForEach-Object { $_.Trim() -replace '.*Found ' } | Select-Object -First 1)
$id = ((Invoke-Contacts $one 'books') -split "`n" | Where-Object { $_ -notmatch 'on this PC' } | Select-Object -First 1).Substring(0, 8)
$other = ((Invoke-Contacts $two 'books') -split "`n" | Where-Object { $_ -notmatch 'on this PC' } | Select-Object -First 1).Substring(0, 8)
CheckHas 'import' (Invoke-Contacts $one 'import', "$Work\in.vcf", '--book', $id) '2 new'
CheckHas 'sent' (Invoke-Contacts $one 'sync') '2 sent'
Check 'sent, exit code' $code 0
CheckHas 'received' (Invoke-Contacts $two 'sync') ' new'
$null = Invoke-Contacts $two 'export', "$Work\out.vcf", $ada, '--version', '4.0'
$back = [IO.File]::ReadAllText("$Work\out.vcf").Replace("`r`n ", '').Replace("`r`n`t", '')
# (Radicale writes names in capitals and a \ before the ; of a property it does not know.)
$back = $back.Replace('X-ABLABEL', 'X-ABLabel').Replace('c\;d', 'c;d')
foreach ($line in $card.TrimEnd() -split "`r`n") { CheckHas 'came back' $back $line }
CheckHas 'group came back' (Invoke-Contacts $two 'show', "group$tag") $uid
CheckHas 'nothing new' (Invoke-Contacts $one 'sync') 'nothing new'
Check 'nothing goes forth and back' ((Invoke-Contacts $two 'sync') -match 'sent|changed') 'False'

# Different fields go together, the same field does not.
function Edit($Place, $Book, $From, $To) {
    $null = Invoke-Contacts $Place 'export', "$Work\edit.vcf", $ada
    $text = [IO.File]::ReadAllText("$Work\edit.vcf")
    if (-not $text.Contains($From)) { Check "edit $From" $text '' }
    [IO.File]::WriteAllText("$Work\edit.vcf", $text.Replace($From, $To))
    $null = Invoke-Contacts $Place 'import', "$Work\edit.vcf", '--book', $Book
}
Edit $one $id '555 0101' '555 0199'
Edit $two $other 'ada@example.com' 'ada@example.org'
$null = Invoke-Contacts $one 'sync'; $null = Invoke-Contacts $two 'sync'; $null = Invoke-Contacts $one 'sync'
foreach ($place in $one, $two) {
    $text = Invoke-Contacts $place 'show', $ada
    CheckHas 'merged phone' $text '555 0199'; CheckHas 'merged mail' $text 'ada@example.org'
}
Edit $one $id 'Springfield' 'Oneville'
Edit $two $other 'Springfield' 'Twoville'
$null = Invoke-Contacts $one 'sync'
CheckHas 'conflict' (Invoke-Contacts $two 'sync') '1 conflicts'
$null = Invoke-Contacts $two 'resolve', (Invoke-Contacts $two 'conflicts').Substring(0, 8), 'mine'
$null = Invoke-Contacts $two 'sync'; $null = Invoke-Contacts $one 'sync'
CheckHas 'resolved everywhere' (Invoke-Contacts $one 'show', $ada) 'Twoville'
Check 'books in sync' ((Invoke-Contacts $one 'books') -match 'to send|failed') 'False'
Report
