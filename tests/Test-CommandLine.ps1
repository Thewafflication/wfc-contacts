# contactctl as a user calls it.
param($Root, $Work, $Server, $Wfc, $Programs)
. "$Root/tests/Checks.ps1"
$null = New-Item -ItemType Directory -Force $Work
$one = "$Work\one"; $two = "$Work\two"; $password = "Gr$([char]252)n:7"
$odd = "$Work\$([char]0x416)x.vcf"
[IO.File]::WriteAllText($odd, "BEGIN:VCARD`r`nVERSION:3.0`r`nN:M$([char]252)ller;J$([char]246)rg;;;`r`nFN:J$([char]246)rg M$([char]252)ller`r`nX-ODD;A=b:c;d`r`nUID:j`r`nEND:VCARD`r`n")

Check 'help' ((Invoke-Contacts $one 'help') -match 'contactctl list') 'True'
$null = Invoke-Contacts $one 'nonsense'; Check 'unknown command' $code 2
$null = Invoke-Contacts $one 'import', "$Work\none.vcf"; Check 'no such file' $code 1
Check 'import' (Invoke-Contacts $one 'import', $odd) '1 new, 0 changed, 0 already there, in Contacts'
Check 'found without marks' ((Invoke-Contacts $one 'list', 'muller') -match "J$([char]246)rg M$([char]252)ller") 'True'
CheckHas 'unknown property' (Invoke-Contacts $one 'show', 'jorg') 'X-ODD;A=b:c;d'
$null = Invoke-Contacts $one 'export', "$Work\out.vcf", '--version', '4.0'
CheckHas 'export as 4.0' ([IO.File]::ReadAllText("$Work\out.vcf")) "VERSION:4.0`r`n"
CheckHas 'export keeps the unknown' ([IO.File]::ReadAllText("$Work\out.vcf")) "X-ODD;A=b:c;d`r`n"

CheckHas 'wrong password' (Invoke-Contacts $one ('add-account', "${Server}weak/", '--user', 'eva') 'wrong') 'password'
Check 'wrong password fails' $code 1
CheckHas 'no plain http elsewhere' (Invoke-Contacts $one ('add-account', 'http://dav.example.invalid/', '--user', 'eva') 'x') 'without encryption'
foreach ($place in $one, $two) {
    CheckHas 'account' (Invoke-Contacts $place ('add-account', "${Server}weak/", '--user', 'eva') $password) 'Found My friends & co'
}
Check 'import into the server book' (Invoke-Contacts $one 'import', $odd, '--book', 'My friends & co') '1 new, 0 changed, 0 already there, in My friends & co'
CheckHas 'sent' (Invoke-Contacts $one 'sync') '1 sent'
CheckHas 'received' (Invoke-Contacts $two 'sync') '1 new'
CheckHas 'the same card' (Invoke-Contacts $two 'show', 'muller') 'X-ODD;A=b:c;d'
Check 'the password is in no file' (@(Get-ChildItem $one -Recurse -File | Where-Object { [IO.File]::ReadAllText($_.FullName).Contains('n:7') }).Count) 0

# The same note changed in both places.
$text = [IO.File]::ReadAllText($odd)
foreach ($place in $one, $two) {
    [IO.File]::WriteAllText($odd, $text.Replace('END:VCARD', "NOTE:in $(Split-Path $place -Leaf)`r`nEND:VCARD"))
    $null = Invoke-Contacts $place 'import', $odd, '--book', 'My friends & co'
}
$null = Invoke-Contacts $one 'sync'
CheckHas 'conflict' (Invoke-Contacts $two 'sync') '1 conflicts'
$both = Invoke-Contacts $two 'conflicts'
CheckHas 'their note' $both 'NOTE:in one'
CheckHas 'my note' $both 'NOTE:in two'
$null = Invoke-Contacts $two 'resolve', $both.Substring(0, 8), 'mine'; Check 'resolved' $code 0
$null = Invoke-Contacts $two 'sync'; $null = Invoke-Contacts $one 'sync'
CheckHas 'mine is everywhere' (Invoke-Contacts $one 'show', 'muller', '--book', 'My friends & co') 'NOTE:in two'
$null = Invoke-Contacts $one 'remove-account', "${Server}weak/"; Check 'account removed' $code 0
Check 'local book stays' ((Invoke-Contacts $one 'books') -split "`n").Count 1
Report
