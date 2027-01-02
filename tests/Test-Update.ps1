<#
.SYNOPSIS
Installs the released 0.2.1 with WPM, makes contacts with it, updates to this
package and removes the old one from WPM, as an update does.

.DESCRIPTION
For a Windows that is thrown away afterwards: it uses the real folders of the
user. It refuses to run elsewhere, and takes 0.2.1 from its public release.
#>
param([Parameter(Mandatory)][string]$Package, [string]$Key, [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][ValidateSet('x86', 'x64', 'arm64')][string]$Arch,
    [Parameter(Mandatory)][string]$Wpm, [string]$Old = '0.2.1', [string]$Work = "$PSScriptRoot/../out/tests/update")

$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS) { throw 'Only for GitHub Actions.' }
$name = 'wfc-contacts'
$folder = "$env:LOCALAPPDATA\Programs\WFC Contacts"
$entry = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\WfcContacts'
$data = "$env:APPDATA\wfc-contacts"
$contacts = "$env:USERPROFILE\Contacts\Contacts"
$Work = (New-Item -ItemType Directory -Force $Work).FullName
$env:WPM_DATA_DIR = "$Work\wpm"
Remove-Item Env:WFC_CONTACTS_HOME -ErrorAction SilentlyContinue
$null = [Environment]::GetFolderPath('Programs', 'Create')
$script:passed = $script:wrong = 0
function Check([string]$Name, $Got, $Wanted) {
    if ("$Got" -ceq "$Wanted") { $script:passed++; "pass  $Name"; return }
    $script:wrong++
    "FAIL  $Name`n  got    [$Got]`n  wanted [$Wanted]"
}
function Invoke-Wpm { $text = & $Wpm @args 2>&1 | Out-String; $script:code = $LASTEXITCODE; Write-Host "> wpm $args`n$text" }
function Get-Version { (Get-ItemProperty $entry -ErrorAction SilentlyContinue).DisplayVersion }
function Get-Names { (& "$folder\contactctl.exe" list | ForEach-Object { ($_ -split '  ')[1] } | Sort-Object) -join '|' }

Check 'nothing there before' "$(Test-Path $folder) $(Test-Path $data) $(Test-Path $contacts)" 'False False False'
$file = "$name-$Arch-$Old.zip"
Invoke-WebRequest "https://github.com/Thewafflication/wfc-contacts/releases/download/$Old/$file" -OutFile "$Work\$file"
$unsigned = @()
if ($Key) { Invoke-Wpm trust add (Resolve-Path $Key).ProviderPath } else { $unsigned = @('--allow-unsigned') }
Invoke-Wpm install "$Work\$file" @unsigned
Check "install $Old" "$code $(Get-Version)" "0 $Old"
$n = 0
$cards = foreach ($one in 'Ann Adams', 'Mary Smith', 'Mary Smith', 'What? Ltd.') { $n++; "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:$one`r`nX-KEEP;A=b:c $n`r`nEND:VCARD`r`n" }
[IO.File]::WriteAllText("$Work\four.vcf", -join $cards)
$null = & "$folder\contactctl.exe" import "$Work\four.vcf"
Check 'contacts made by it' (Get-Names) 'Ann Adams|Mary Smith|Mary Smith|What? Ltd.'
$before = (Get-ChildItem "$data\books\*\cards\*.vcf" | Get-FileHash).Hash | Sort-Object
Check 'none of them in the Contacts folder' (Test-Path $contacts) 'False'

Invoke-Wpm install (Resolve-Path $Package).ProviderPath @unsigned
Check 'update' "$code $(Get-Version)" "0 $Version"
Check 'the same contacts' (Get-Names) 'Ann Adams|Mary Smith|Mary Smith|What? Ltd.'
Check 'now files' ((Get-ChildItem "$contacts\*.vcf" | Sort-Object Name).Name -join '|') 'Ann Adams.vcf|Mary Smith (2).vcf|Mary Smith.vcf|What_ Ltd.vcf'
Check 'the same text' (((Get-ChildItem "$contacts\*.vcf" | Get-FileHash).Hash | Sort-Object) -join ' ') ($before -join ' ')
Check 'the old cards are there' (((Get-ChildItem "$data\books\*\cards\*.vcf" | Get-FileHash).Hash | Sort-Object) -join ' ') ($before -join ' ')

Invoke-Wpm remove "$name-$Arch-$Old"
Check "remove $Old from WPM" "$code $(Get-Version)" "0 $Version"
Check 'the contacts are still there' (Get-Names) 'Ann Adams|Mary Smith|Mary Smith|What? Ltd.'
Invoke-Wpm remove "$name-$Arch-$Version"
for ($i = 0; $i -lt 100 -and (Test-Path $folder); $i++) { Start-Sleep -Milliseconds 200 }
Check 'remove' "$code $(Test-Path $folder)" '0 False'
Check 'all files stay' "$(@(Get-ChildItem "$contacts\*.vcf").Count) $(@(Get-ChildItem "$data\books\*\cards\*.vcf").Count) $(Test-Path "$contacts\folder.ico")" '4 4 True'
"$script:passed passed, $script:wrong failed (update from $Old, $Arch)"
exit $script:wrong
