# The windows without an account.
param($Root, $Work, $Server, $Wfc, $Programs)
. "$Root/tests/Checks.ps1"
. "$Root/tests/TestTools.ps1"
$null = New-Item -ItemType Directory -Force $Work
# (A picture of 2 by 1 dots.)
[IO.File]::WriteAllBytes("$Work\photo.png", [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAD0lEQVR4nGP4z8DA8J8BAAkBAf/v9K0yAAAAAElFTkSuQmCC'))
$run = Invoke-Ui -Program "$Programs\contacts.exe" -Script (Get-Content "$Root/tests/ui/local.ui") -Folder $Work -Seconds 120 `
    -Environment @{ WFC_CONTACTS_HOME = "$Work\home"; WFC_CONTACTS_TEST_FILE = "$Work\photo.png" }
Check 'exit code' $run.Code 0
Check 'what the windows said' ($run.Text.Replace("`r", '').Trim() -replace ' *\n+', "`n") (@'
frmContact.txtShown.text = Nora Example
frmMain.lblName.caption = Nora Example
frmMain.lblOrganization.caption = Example Ltd.
frmMain.txtDetails.text = Phone, boat:  +1 555 0100
Address:  1 Main St
      Springfield
Birthday:  1985-04-12
frmMain.imgPhoto.visible = True
frmMain.lblStatus.caption = 0 contacts
frmMain.lblName.caption =
frmMain.lblStatus.caption = 0 contacts
frmMain.lblName.caption = Otto
frmMain.txtDetails.text = Likes tea
frmMain.lblStatus.caption = 0 contacts
'@).Replace("`r", '')
$card = Invoke-Contacts "$Work\home" 'show', 'nora'
CheckHas 'photo in the card' $card 'PHOTO:data:image/png;base64,iVBORw0KGgo'
CheckHas 'label in the card' $card 'X-ABLabel:boat'
Check 'the deleted one is gone' (Invoke-Contacts "$Work\home" 'list', 'otto') ''
Report
