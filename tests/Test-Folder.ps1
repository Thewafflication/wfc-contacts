# The Contacts folder: what the program writes there, and what it takes over when
# somebody changes the files. Folders of the test only, never the real one.
param($Root, $Work, $Server, $Wfc, $Programs)
. "$Root/tests/Checks.ps1"
. "$Root/tests/TestTools.ps1"
$null = New-Item -ItemType Directory -Force $Work
$password = "Gr$([char]252)n:7"
$book = 'My friends & co'

function Write-Card([string]$Path, [string]$Body, [string]$Version = '4.0') {
    [IO.File]::WriteAllText($Path, "BEGIN:VCARD`r`nVERSION:$Version`r`n$($Body.Replace('/n', "`r`n"))`r`nEND:VCARD`r`n")
}
function Names([string]$Folder) { (Get-ChildItem -LiteralPath $Folder -Filter *.vcf | Sort-Object Name | ForEach-Object BaseName) -join '|' }
function Listed([string]$Place, [string[]]$Words) {
    # (Without the Id, and what comes after the name.)
    (Invoke-Contacts $Place (@('list') + $Words)) -split "`n" | ForEach-Object { ($_.Trim() -split '  ')[1] } | Sort-Object | Join-String -Separator '|'
}
function Edit([string]$Path, [string]$From, [string]$To) { [IO.File]::WriteAllText($Path, [IO.File]::ReadAllText($Path).Replace($From, $To)) }
function New-Place([string]$Name, [string[]]$Cards) {
    $place = "$Work\$Name"
    $null = Invoke-Contacts $place 'books'
    foreach ($one in $Cards) { Write-Card "$place\Contacts\Contacts\$one.vcf" "FN:$one/nUID:$($one.ToLower())/nTEL:1" }
    $null = Invoke-Contacts $place 'books'
    $place
}

# ----- The move from 0.2: a data folder that the real 0.2.0 made.
$old = "$Work\old"
Copy-Item -Recurse "$Root/tests/data/home-0.2" $old
$before = @{}; Get-ChildItem "$old\books\*\cards\*.vcf" | ForEach-Object { $before[$_.Name] = (Get-FileHash $_).Hash }
# Somebody has a folder of that name already, with something in it.
$null = New-Item -ItemType Directory "$old\Contacts\Contacts"
[IO.File]::WriteAllText("$old\Contacts\Contacts\mine.txt", 'mine')
[IO.File]::WriteAllText("$old\Contacts\desktop.ini", 'of Windows')
[IO.File]::WriteAllText("$old\Contacts\Jane.contact", '<c:contact/>')
$null = Invoke-Contacts $old 'books'
Check 'folders' ((Get-ChildItem "$old\Contacts" -Directory | Sort-Object Name).Name -join '|') 'Contacts|Contacts (2)|My friends & co|My work & co'
$long = ('Long ' * 20).Trim()
$names = @('_con', 'AC_DC_ _Live__', 'Ends with dot', "J$([char]246)rg M$([char]252)ller", $long, 'Mary Smith', 'Mary Smith (2)', "$([char]0x416)enya") | Sort-Object
Check 'readable names' ((Names "$old\Contacts\Contacts (2)") -split '\|' | Sort-Object | Join-String -Separator '|') ($names -join '|')
$after = Get-ChildItem "$old\Contacts\*\*.vcf" | ForEach-Object { (Get-FileHash $_).Hash } | Sort-Object
Check 'each card was copied' ($after -join ' ') (($before.Values | Sort-Object) -join ' ')
Check 'the old ones are there' (@(Get-ChildItem "$old\books\*\cards\*.vcf" | Where-Object { $before[$_.Name] -eq (Get-FileHash $_).Hash }).Count) 17
Check 'other files were left alone' "$([IO.File]::ReadAllText("$old\Contacts\Contacts\mine.txt"))$([IO.File]::ReadAllText("$old\Contacts\desktop.ini"))$([IO.File]::ReadAllText("$old\Contacts\Jane.contact"))" 'mineof Windows<c:contact/>'
CheckHas 'nothing new to send' (Invoke-Contacts $old 'books') '9 contacts  http://127.0.0.1:56195/plain/  (1 to send)'

# Interrupted anywhere: some files and a part of the notes are there.
$half = "$Work\half"
Copy-Item -Recurse "$Root/tests/data/home-0.2" $half
$null = New-Item -ItemType Directory "$half\Contacts"
foreach ($name in 'Contacts (2)', 'My friends & co') { Copy-Item -Recurse -Force "$old\Contacts\$name" "$half\Contacts\$($name.Replace(' (2)', ''))" }
Get-ChildItem "$half\Contacts\*\*.vcf" | Sort-Object Name | Select-Object -Skip 5 | Remove-Item
[IO.File]::WriteAllText("$half\Contacts\Contacts\new.vcf.new", 'BEGIN:VCA')
$one = (Get-ChildItem "$half\Contacts\Contacts\*.vcf")[0]
$bytes = [IO.File]::ReadAllBytes($one); [IO.File]::WriteAllBytes($one, $bytes[0..($bytes.Count - 30)])
$null = Invoke-Contacts $half 'books'
Check 'after an interruption' ((Get-ChildItem "$half\Contacts" -Directory | Sort-Object Name).Name -join '|') 'Contacts|My friends & co|My work & co'
$hashes = Get-ChildItem "$half\Contacts\*\*.vcf" | ForEach-Object { (Get-FileHash $_).Hash }
Check 'nothing is lost' (@($before.Values | Where-Object { $_ -notin $hashes }).Count) 0
CheckHas 'and nothing is there twice' (Invoke-Contacts $half 'books') '8 contacts  on this PC'
CheckHas 'nor on the server' (Invoke-Contacts $half 'books') '(1 to send)'

# An older version works on the cards again, then this one.
$card = Get-ChildItem "$old\books\*\cards\*.vcf" | Where-Object { (Get-Content -Raw $_).Contains('FN:S Mary Smith') } | Select-Object -First 1
Edit $card.FullName 'TEL:' 'TEL;X-OLD=1:'
$null = Invoke-Contacts $old 'books'
Check 'changed by 0.2 meanwhile' (@(Get-ChildItem "$old\Contacts\$book\*.vcf" | Where-Object { (Get-Content -Raw $_).Contains('X-OLD') }).Count) 1

# ----- How Explorer shows it
$folder = "$old\Contacts\$book"
$ini = Get-Item -Force "$folder\desktop.ini"
CheckHas 'desktop.ini' ([IO.File]::ReadAllText($ini, [Text.Encoding]::Unicode)) "IconResource=folder.ico,0`r`nInfoTip=Address book My friends & co"
Check 'is hidden, of the system' $ini.Attributes 'Hidden, System'
Check 'the folder is marked' ((Get-Item $folder).Attributes.HasFlag([IO.FileAttributes]::ReadOnly)) 'True'
Check 'the icon lies there' (Get-FileHash "$folder\folder.ico" -ErrorAction SilentlyContinue).Hash (Get-FileHash "$Root/installer/art/folder.ico").Hash

# ----- What somebody does to the files
$place = New-Place 'hand' 'Ann', 'Bob', 'Cid', 'Dora', 'Emil'
$dir = "$place\Contacts\Contacts"
Check 'files put there' (Listed $place) 'Ann|Bob|Cid|Dora|Emil'
Edit "$dir\Ann.vcf" 'TEL:1' "TEL:1`r`nNOTE:by hand"
CheckHas 'edited' (Invoke-Contacts $place 'show', 'ann') 'NOTE:by hand'
Rename-Item "$dir\Bob.vcf" 'My brother.vcf'
Check 'renamed: the same contact' (Listed $place) 'Ann|Bob|Cid|Dora|Emil'
Check 'and the name stays' (Names $dir) 'Ann|Cid|Dora|Emil|My brother'
Edit "$dir\My brother.vcf" 'FN:Bob' 'FN:Robert'
Check 'edited after it' (Listed $place) 'Ann|Cid|Dora|Emil|Robert'
Check 'a name of the user stays' (Names $dir) 'Ann|Cid|Dora|Emil|My brother'
Remove-Item "$dir\Cid.vcf"
Check 'deleted' (Listed $place) 'Ann|Dora|Emil|Robert'
Check 'but kept aside' (@(Get-ChildItem "$place\books\*\removed\*.vcf" | Where-Object { (Get-Content -Raw $_).Contains('FN:Cid') }).Count) 1
# Two files change their names. (Written at the same time, and as long.)
$now = Get-Date; 'Dora', 'Emil' | ForEach-Object { (Get-Item "$dir\$_.vcf").LastWriteTime = $now }; $null = Invoke-Contacts $place 'books'
Rename-Item "$dir\Dora.vcf" 'x.vcf'; Rename-Item "$dir\Emil.vcf" 'Dora.vcf'; Rename-Item "$dir\x.vcf" 'Emil.vcf'
Check 'names exchanged' (Listed $place) 'Ann|Dora|Emil|Robert'
CheckHas 'each is what it says' ([IO.File]::ReadAllText("$dir\Emil.vcf")) 'FN:Dora'
# A copy, and a copy that says something else: the same UID twice.
Copy-Item "$dir\Ann.vcf" "$dir\Ann - Copy.vcf"
Check 'a copy is no contact' (Listed $place) 'Ann|Dora|Emil|Robert'
Edit "$dir\Ann - Copy.vcf" 'FN:Ann' 'FN:Anna'
Check 'until it says something else' (Listed $place) 'Ann|Anna|Dora|Emil|Robert'
CheckHas 'the first keeps its UID' ([IO.File]::ReadAllText("$dir\Ann.vcf")) "UID:ann`r`n"
Check 'the copy gets a new one' ([IO.File]::ReadAllText("$dir\Ann - Copy.vcf").Contains("UID:ann`r`n")) 'False'
Copy-Item "$dir\Ann.vcf" "$dir\Second.vcf"; $null = Invoke-Contacts $place 'books'; Remove-Item "$dir\Ann.vcf"
Check 'the copy takes the place' (Listed $place) 'Ann|Anna|Dora|Emil|Robert'
Remove-Item "$dir\Second.vcf"
Check 'and then it is gone' (Listed $place) 'Anna|Dora|Emil|Robert'
# Not whole yet.
$whole = [IO.File]::ReadAllText("$dir\Emil.vcf")
[IO.File]::WriteAllText("$dir\Emil.vcf", $whole.Substring(0, 40))
[IO.File]::WriteAllText("$dir\Half.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Ha")
[IO.File]::WriteAllText("$dir\Empty.vcf", '')
$said = Invoke-Contacts $place 'list', 'dora'
CheckHas 'half-written: waits' $said '3 files without a whole card'
CheckHas 'and keeps the contact' $said 'Dora'
[IO.File]::WriteAllText("$dir\Emil.vcf", $whole)
Write-Card "$dir\Half.vcf" 'FN:Half'
Remove-Item "$dir\Empty.vcf"
Check 'whole now' (Listed $place) 'Anna|Dora|Emil|Half|Robert'
CheckHas 'got a UID' ([IO.File]::ReadAllText("$dir\Half.vcf")) 'UID:'
# Several cards in a file, one without a UID, then once more.
Write-Card "$dir\Team.vcf" "FN:Tim/nUID:tim/nEND:VCARD/nBEGIN:VCARD/nVERSION:3.0/nN:Tom;;;;/nFN:Tom/nEND:VCARD/nBEGIN:VCARD/nVERSION:4.0/nFN:Dora/nUID:dora/nTEL:1"
Check 'several cards' (Listed $place) 'Anna|Dora|Emil|Half|Robert|Tim|Tom'
[IO.File]::AppendAllText("$dir\Team.vcf", "`r`n")
Check 'not again' (Listed $place) 'Anna|Dora|Emil|Half|Robert|Tim|Tom'
Check 'each has a file' (Names $dir) 'Ann - Copy|Dora|Emil|Half|My brother|Team|Tim|Tom'
Edit "$dir\Tim.vcf" 'END:VCARD' "END:VCARD`r`nBEGIN:VCARD`r`nVERSION:4.0`r`nFN:Uwe`r`nUID:uwe`r`nEND:VCARD"
Check 'a card added to a file' (Listed $place) 'Anna|Dora|Emil|Half|Robert|Tim|Tom|Uwe'
Check 'got its own' ([IO.File]::ReadAllText("$dir\Tim.vcf").Contains('Uwe')) 'False'
# vCard 2.1, and a file with LF only.
[IO.File]::WriteAllText("$dir\Old.vcf", "BEGIN:VCARD`r`nVERSION:2.1`r`nN;ENCODING=QUOTED-PRINTABLE;CHARSET=UTF-8:;J=C3=B6rn`r`nEND:VCARD`r`n")
[IO.File]::WriteAllText("$dir\Lf.vcf", "BEGIN:VCARD`nVERSION:4.0`nFN:Lf`nUID:lf`nEND:VCARD`n")
CheckHas 'vCard 2.1' (Listed $place) "J$([char]246)rn"
CheckHas 'is 4.0 now' ([IO.File]::ReadAllText("$dir\Old.vcf")) 'VERSION:4.0'
CheckHas 'LF only' ([IO.File]::ReadAllText("$dir\Lf.vcf")) "FN:Lf`r`n"
# Files that are none of ours.
[IO.File]::WriteAllText("$dir\Notes.txt", 'x'); [IO.File]::WriteAllText("$dir\Jane.contact", 'y')
$null = New-Item -ItemType Directory "$dir\Sub.vcf"
$null = Invoke-Contacts $place 'books'
Check 'other files' "$([IO.File]::ReadAllText("$dir\Notes.txt"))$([IO.File]::ReadAllText("$dir\Jane.contact"))$(Test-Path "$dir\Sub.vcf")" 'xyTrue'
Check 'a second look changes nothing' ((Listed $place) -eq (Listed $place)) 'True'

# ----- Changed here and in the file at once, locked, or not to be changed
$place = New-Place 'both' 'Ann', 'Bob', 'Cid'
$dir = "$place\Contacts\Contacts"
$copy = Get-ChildItem "$place\books\*\cards\*.vcf" | Where-Object { (Get-Content -Raw $_).Contains('FN:Ann') }
Edit $copy.FullName 'TEL:1' 'TEL:2'
Edit "$dir\Ann.vcf" 'TEL:1' 'TEL:3'
$null = Invoke-Contacts $place 'books'
$said = Invoke-Contacts $place 'conflicts'
Check 'both versions are kept' "$($said.Contains('TEL:2')) $($said.Contains('TEL:3'))" 'True True'
$lock = [IO.File]::Open("$dir\Bob.vcf", 'Open', 'Read', 'None')
Write-Card "$Work\bob.vcf" 'FN:Bob/nUID:bob/nTEL:9'
$null = Invoke-Contacts $place 'import', "$Work\bob.vcf"
CheckHas 'a locked file is told' (Invoke-Contacts $place 'list') '1 files cannot be written'
$lock.Close()
$null = Invoke-Contacts $place 'list'
CheckHas 'and written later' ([IO.File]::ReadAllText("$dir\Bob.vcf")) 'TEL:9'
$facts = (Get-ChildItem "$place\books\*\book.txt").FullName
Edit $facts 'readonly=0' 'readonly=1'
Edit "$dir\Cid.vcf" 'TEL:1' 'TEL:mine'
Remove-Item "$dir\Bob.vcf"
Write-Card "$dir\Dan.vcf" 'FN:Dan/nUID:dan'
Check 'read only: no new contact' (Listed $place) 'Ann|Bob|Cid'
Check 'its files come back' "$(Names $dir) $([IO.File]::ReadAllText("$dir\Cid.vcf").Contains('mine'))" 'Ann|Bob|Cid|Dan False'
Check 'the other text is kept aside' (@(Get-ChildItem "$place\books\*\removed\*.vcf" | Where-Object { (Get-Content -Raw $_).Contains('mine') }).Count) 1

# ----- Many files gone
$place = New-Place 'many' (1..12 | ForEach-Object { "P$_" })
$dir = "$place\Contacts\Contacts"
$null = New-Item -ItemType Directory "$Work\elsewhere"
Move-Item "$dir\*.vcf" "$Work\elsewhere"
$said = Invoke-Contacts $place 'list'
CheckHas 'many gone: is told' $said '12 files are gone from'
Check 'and no contact is deleted' (@($said -split "`n" | Where-Object { $_ -match '  P\d' }).Count) 12
$null = Invoke-Contacts $place 'list'
CheckHas 'asked again' (Invoke-Contacts $place 'files') '12 files are gone from'
Move-Item "$Work\elsewhere\P?.vcf" $dir
CheckHas 'some came back: no more than that' (Invoke-Contacts $place 'list', 'p1') 'P12'
$place = New-Place 'many2' (1..12 | ForEach-Object { "P$_" })
$dir = "$place\Contacts\Contacts"
Remove-Item "$dir\*.vcf"
Check 'restore' (Invoke-Contacts $place 'files', 'restore') ''
Check 'all files again' (@(Get-ChildItem "$dir\*.vcf").Count) 12
Remove-Item "$dir\P1*.vcf"; Remove-Item "$dir\P2.vcf", "$dir\P3.vcf"
CheckHas 'half of them gone' (Invoke-Contacts $place 'list') '6 files are gone from'
CheckHas 'delete' (Invoke-Contacts $place 'files', 'delete') 'Contacts: 6 deleted'
Check 'deleted now' (Listed $place) 'P4|P5|P6|P7|P8|P9'

# ----- The folder gone
Move-Item $dir "$Work\away"
$said = Invoke-Contacts $place 'list'
CheckHas 'no folder: is told' $said 'is not there; see contactctl files'
Check 'not an empty address book' (@($said -split "`n" | Where-Object { $_ -match '  P\d' }).Count) 6
Check 'and none is made' (Test-Path $dir) 'False'
CheckHas 'delete does not delete then' (Invoke-Contacts $place 'files', 'delete') ': 0 deleted'
[IO.File]::WriteAllText("$Work\new.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Meanwhile`r`nUID:mw`r`nEND:VCARD`r`n")
$null = Invoke-Contacts $place 'import', "$Work\new.vcf"
Move-Item "$Work\away" $dir
Check 'it is back' (Listed $place) 'Meanwhile|P4|P5|P6|P7|P8|P9'
Check 'with what came meanwhile' (Names $dir) 'Meanwhile|P4|P5|P6|P7|P8|P9'
Rename-Item "$place\Contacts" 'Unplugged'
CheckHas 'the whole place gone' (Invoke-Contacts $place 'list') 'P9'
Check 'and none is made there' (Test-Path "$place\Contacts") 'False'
Rename-Item "$place\Unplugged" 'Contacts'
Rename-Item $dir 'My people'
Check 'the folder renamed' (Listed $place) 'Meanwhile|P4|P5|P6|P7|P8|P9'
CheckHas 'is found' (Invoke-Contacts $place 'files') "$place\Contacts\My people"
Remove-Item "$place\Contacts\My people\*" -Force -Exclude desktop.ini
Remove-Item "$place\Contacts\My people" -Recurse -Force
Check 'made again' (Invoke-Contacts $place 'files', 'restore') ''
Check 'with all contacts' (Names $dir) 'Meanwhile|P4|P5|P6|P7|P8|P9'
# The data of the program lost: the folder is enough.
Remove-Item -Recurse "$place\books"
Check 'only the folder left' (Listed $place) 'Meanwhile|P4|P5|P6|P7|P8|P9'
Check 'no second one' ((Get-ChildItem "$place\Contacts").Name -join '|') 'Contacts'

# ----- With a server
$book = 'My work & co'
$one = "$Work\one"; $two = "$Work\two"; $address = "${Server}weak/"
foreach ($place in $one, $two) { $null = Invoke-Contacts $place ('add-account', $address, '--user', 'eva') $password }
$dir = "$one\Contacts\$book"; $other = "$two\Contacts\$book"
foreach ($name in 'Fay', 'Gus', 'Hal', 'Ivo', 'Joy', 'Kim') { Write-Card "$dir\$name.vcf" "FN:$name/nUID:$($name.ToLower())/nTEL:1/nNOTE:n" }
CheckHas 'files are sent' (Invoke-Contacts $one 'sync') "${book}: 6 sent"
CheckHas 'and arrive' (Invoke-Contacts $two 'sync') '6 new'
CheckHas 'as files' (Names $other) 'Fay|Gus|Hal|Ivo|Joy|Kim'
Edit "$dir\Fay.vcf" 'TEL:1' 'TEL:2'; Edit "$other\Fay.vcf" 'NOTE:n' 'NOTE:m'
$null = Invoke-Contacts $one 'sync'; $null = Invoke-Contacts $two 'sync'; $null = Invoke-Contacts $one 'sync'
CheckHas 'merged, 1' ([IO.File]::ReadAllText("$dir\Fay.vcf")) "TEL:2`r`nNOTE:m"
Check 'merged, 2' ([IO.File]::ReadAllText("$other\Fay.vcf")) ([IO.File]::ReadAllText("$dir\Fay.vcf"))
Edit "$dir\Gus.vcf" 'NOTE:n' 'NOTE:here'; Edit "$other\Gus.vcf" 'NOTE:n' 'NOTE:there'
$null = Invoke-Contacts $one 'sync'
CheckHas 'conflict' (Invoke-Contacts $two 'sync') '1 conflicts'
CheckHas 'keeps what the file said' (Invoke-Contacts $two 'conflicts') 'NOTE:there'
Remove-Item "$dir\Hal.vcf"
CheckHas 'deleted on the server' (Invoke-Contacts $one 'sync') '1 deleted there'
CheckHas 'and elsewhere' (Invoke-Contacts $two 'sync') '1 deleted on the server'
Check 'the file too' (Test-Path "$other\Hal.vcf") 'False'
Remove-Item "$dir\*.vcf"
CheckHas 'all files gone: nothing is deleted there' (Invoke-Contacts $one 'sync') "${book}: nothing new"
Check 'restored' "$(Invoke-Contacts $one 'files', 'restore')$(Names $dir)" 'Fay|Gus|Ivo|Joy|Kim'
Remove-Item -Recurse -Force "$one\Contacts"
CheckHas 'the folder gone: neither' (Invoke-Contacts $one 'sync') "${book}: nothing new"
CheckHas 'all are there elsewhere' (Invoke-Contacts $two 'sync') "${book}: nothing new"
$null = Invoke-Contacts $two 'remove-account', $address
Check 'the account removed: its folders go' ((Get-ChildItem "$two\Contacts").Name -join '|') 'Contacts'

# ----- A larger one
$place = "$Work\large"
$text = [Text.StringBuilder]::new()
foreach ($i in 1..600) { $null = $text.Append("BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Person $i`r`nUID:p$i`r`nEND:VCARD`r`n") }
[IO.File]::WriteAllText("$Work\large.vcf", $text)
$null = Invoke-Contacts $place 'import', "$Work\large.vcf"
Get-ChildItem "$place\Contacts\Contacts\*.vcf" | Copy-Item -Destination (New-Item -ItemType Directory "$Work\saved")
Remove-Item "$place\books\*\files.txt"; Remove-Item -Recurse -Force "$place\Contacts"
$time = [Diagnostics.Stopwatch]::StartNew()
$null = Invoke-Contacts $place 'books'
"note  600 contacts moved in $([int]$time.Elapsed.TotalMilliseconds) ms"
Check '600 moved' (@(Get-ChildItem "$place\Contacts\Contacts\*.vcf").Count) 600
$time.Restart(); $null = Invoke-Contacts $place 'books'
"note  looked at again in $([int]$time.Elapsed.TotalMilliseconds) ms"

# ----- While the window is open
$place = New-Place 'window' (1..6 | ForEach-Object { "W$_" })
$dir = "$place\Contacts\Contacts"
$hand = Start-ThreadJob -ArgumentList $dir, $Work -ScriptBlock {
    param($dir, $work)
    for ($i = 0; $i -lt 300 -and -not (Test-Path "$work\window-ui\output.txt"); $i++) { Start-Sleep -Milliseconds 100 }
    Start-Sleep 5
    [IO.File]::WriteAllText("$dir\Walter.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Aa Walter`r`nEND:VCARD`r`n")
    Start-Sleep 8
    Remove-Item "$dir\W1.vcf", "$dir\W2.vcf", "$dir\W3.vcf", "$dir\W4.vcf"
}
$run = Invoke-Ui -Program "$Programs\contacts.exe" -Script (Get-Content "$Root/tests/ui/files.ui") -Folder "$Work\window-ui" -Seconds 90 -Environment @{ WFC_CONTACTS_HOME = $place }
$null = Receive-Job $hand -Wait
Check 'window, exit code' $run.Code 0
CheckHas 'a new file shows' $run.Text '7 contacts'
CheckHas 'and asks about many' $run.Text '4 contact files of Contacts are gone. What shall happen?'
Check 'writes them again' (Names $dir) 'W1|W2|W3|W4|W5|W6|Walter'
# A double click on a file of the folder selects the contact and imports nothing.
$run = Invoke-Ui -Program "$Programs\contacts.exe" -Arguments "$dir\W5.vcf" -Script 'wait 500', 'get frmMain.lblName caption', 'get frmMain.lblStatus caption', 'click frmMain.mnuExit' `
    -Folder "$Work\open-ui" -Environment @{ WFC_CONTACTS_HOME = $place }
CheckHas 'a file of the folder opened' $run.Text 'lblName.caption = W5'
CheckHas 'nothing imported' $run.Text '7 contacts'
# The first start after 0.2 says where the contacts are.
Copy-Item -Recurse "$Root/tests/data/home-0.2" "$Work\first"
$run = Invoke-Ui -Program "$Programs\contacts.exe" -Script 'answer msgbox 1', 'wait 1000', 'click frmMain.mnuExit' -Folder "$Work\first-ui" -Environment @{ WFC_CONTACTS_HOME = "$Work\first" }
Check 'the first start after 0.2' "$($run.Code) $(@(Get-ChildItem "$Work\first\Contacts\*\*.vcf").Count)" '0 17'
Report
