# Dot-source this after Checks.ps1 and TestTools.ps1. The setup program writes its
# shortcuts below $Work and its entries below a key of the tests, so the
# Contacts that is installed on this PC stays as it is.
$setup = (Get-ChildItem "$Root/out/installer/*.exe" | Sort-Object LastWriteTime | Select-Object -Last 1).FullName
$version = [regex]::Match((Split-Path -Leaf $setup), '-(\d+\.\d+\.\d+)\.exe').Groups[1].Value
$key = "HKCU\Software\WfcContactsSetupTest\$(Split-Path -Leaf $Work)-$PID"
$null = New-Item -ItemType Directory -Force "$Work\temp"
$common = "/isolated:$Work\pc", "/registry:$key"
$environment = @{ TEMP = "$Work\temp"; TMP = "$Work\temp" }

function Get-Entry([string]$Name, [string]$Of = 'Uninstall\WfcContacts') {
    [Microsoft.Win32.Registry]::GetValue("$key\$Of".Replace('HKCU', 'HKEY_CURRENT_USER'), $Name, $null)
}
function Get-Target([string]$Place) {
    (New-Object -ComObject WScript.Shell).CreateShortcut("$Work\pc\$Place\WFC Contacts.lnk").TargetPath
}
function Invoke-Setup([string[]]$Arguments, [string]$Program = $setup) {
    $script:code = Invoke-Hidden -Program $Program -Arguments ($common + '/silent' + "/log:$Work\log.txt" + $Arguments) -Environment $environment -Seconds 100
    $script:log = if (Test-Path "$Work\log.txt") { [IO.File]::ReadAllText("$Work\log.txt") } else { '' }
}
function Invoke-Wizard([string]$Name, [string[]]$Script, [string[]]$Arguments = @(), [string]$Program = $setup) {
    $lines = @('wait 300') + ($Script | ForEach-Object {
        if ($_ -eq 'next') { 'click frmWfcSetup.cmdNext'; 'wait 150' } else { $_ }
    }) + 'waitfor frmWfcSetup.cmdNext caption &Finish', 'get frmWfcSetup.lblTitle caption', 'get frmWfcSetup.lblText caption', "screenshot frmWfcSetup $Name", 'click frmWfcSetup.cmdNext'
    (Invoke-Ui -Program $Program -Arguments ($common + $Arguments) -Script $lines -Folder "$Work\$Name" -Seconds 100 -Environment $environment -Linger $(if ($Name -eq 'remove') { 6 } else { 0 })).Text
}
# The setup program in the folder goes a moment after it has ended.
function Wait-Gone([string]$Path) {
    for ($i = 0; $i -lt 100 -and (Test-Path -LiteralPath $Path); $i++) { Start-Sleep -Milliseconds 200 }
    -not (Test-Path -LiteralPath $Path)
}
function Remove-TestKey { Remove-Item -Recurse -ErrorAction SilentlyContinue "Registry::$($key.Replace('HKCU', 'HKEY_CURRENT_USER'))" }
