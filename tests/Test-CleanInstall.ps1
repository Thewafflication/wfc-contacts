<#
.SYNOPSIS
Installs Contacts for real, looks at its icon, starts it and removes it.

.DESCRIPTION
For a Windows that is thrown away afterwards: Windows Sandbox or the machine of a
build service. It refuses to run elsewhere. It works with Windows PowerShell 5.1.
Pictures go to -Out. The user's own contacts are not used.
#>
param([Parameter(Mandatory)][string]$Setup, [Parameter(Mandatory)][string]$Icon, [Parameter(Mandatory)][string]$Out)

$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS -and -not (Test-Path 'C:\Users\WDAGUtilityAccount')) { throw 'Only for Windows Sandbox or GitHub Actions.' }
$null = New-Item -ItemType Directory -Force $Out
$Out = (Resolve-Path $Out).ProviderPath
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type -Namespace Clean -Name Native -MemberDefinition @'
[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
public struct Info { public IntPtr icon; public int index; public uint attributes;
    [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string name; [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)] public string type; }
[DllImport("shell32", CharSet = CharSet.Unicode)] public static extern IntPtr SHGetFileInfoW(string path, uint attributes, ref Info info, int size, uint flags);
[DllImport("user32")] public static extern IntPtr SendMessageW(IntPtr window, uint message, IntPtr w, IntPtr l);
[DllImport("user32")] public static extern bool SetForegroundWindow(IntPtr window);
[DllImport("user32")] public static extern bool SetProcessDPIAware();
'@
$null = [Clean.Native]::SetProcessDPIAware()
$script:good = 0; $script:bad = 0
trap { "FAIL  stopped: $_ (line $($_.InvocationInfo.ScriptLineNumber))"; exit 99 }
function Check([string]$Name, $Is, $Should = $true) {
    if ("$Is" -eq "$Should") { $script:good++; "pass  $Name" } else { $script:bad++; "FAIL  $Name`: '$Is', not '$Should'" }
}
function CheckText([string]$Name, [string]$Text, [string]$Part) { Check $Name $(if ($Text.Contains($Part)) { $true } else { $Text }) }
# How far a picture is from ours of the same size, over all dots on white: 0 to 255.
function Compare-Icon([IntPtr]$Handle, [string]$Name, [bool]$Arrow) {
    if ($Handle -eq [IntPtr]::Zero) { return 'none' }
    $picture = [Drawing.Icon]::FromHandle($Handle)
    $ours = New-Object Drawing.Icon $Icon, $picture.Width, $picture.Height
    $both = foreach ($one in $picture, $ours) {
        $b = New-Object Drawing.Bitmap $picture.Width, $picture.Height
        $g = [Drawing.Graphics]::FromImage($b); $g.Clear('White')
        $g.DrawIcon($one, (New-Object Drawing.Rectangle 0, 0, $b.Width, $b.Height)); $g.Dispose(); $b
    }
    $both[0].Save("$Out\icon-$Name.png")
    $sum = 0
    for ($y = 0; $y -lt $both[0].Height; $y++) { for ($x = 0; $x -lt $both[0].Width; $x++) {
        # (Windows draws its arrow there on a shortcut.)
        if ($Arrow -and $y * 2 -ge $both[0].Height -and $x * 2 -lt $both[0].Width) { continue }
        $p = $both[0].GetPixel($x, $y); $q = $both[1].GetPixel($x, $y)
        $sum += [Math]::Abs($p.R - $q.R) + [Math]::Abs($p.G - $q.G) + [Math]::Abs($p.B - $q.B)
    } }
    $far = $sum / 3 / $both[0].Width / $both[0].Height
    if ($far -lt 8) { 'ours' } else { "another ($([int]$far))" }
}
function Get-ShellIcon([string]$Path, [string]$Name, [uint32]$Small = 0) {
    $info = New-Object Clean.Native+Info
    $null = [Clean.Native]::SHGetFileInfoW($Path, 0, [ref]$info, [Runtime.InteropServices.Marshal]::SizeOf($info), 0x100 -bor $Small)
    Compare-Icon $info.icon $Name $Path.EndsWith('.lnk')
}
function Save-Screen([string]$Name) {
    try {
        $area = [Windows.Forms.SystemInformation]::VirtualScreen
        $b = New-Object Drawing.Bitmap $area.Width, $area.Height
        $g = [Drawing.Graphics]::FromImage($b); $g.CopyFromScreen($area.Location, [Drawing.Point]::Empty, $area.Size); $g.Dispose()
        $b.Save("$Out\$Name.png")
    } catch { "note  no picture of the screen: $($_.Exception.Message)" }
}
function Wait-Window($Process) {
    for ($i = 0; $i -lt 150 -and -not $Process.HasExited; $i++) { $Process.Refresh(); if ($Process.MainWindowHandle -ne [IntPtr]::Zero) { break }; Start-Sleep -Milliseconds 200 }
    Start-Sleep 2; $Process.Refresh()
}

"Windows $([Environment]::OSVersion.Version), $env:PROCESSOR_ARCHITECTURE, user $env:USERNAME, session $((Get-Process -Id $PID).SessionId)"
"Visual C++ runtime on this Windows: $(Test-Path "$env:SystemRoot\System32\vcruntime140.dll")"
$env:WFC_CONTACTS_HOME = "$Out\home"
# (Without them Windows names no such place; the account System has neither.)
foreach ($place in 'Programs', 'DesktopDirectory') { $null = [Environment]::GetFolderPath($place, 'Create') }
$shell = New-Object -ComObject WScript.Shell
$folder = "$env:LOCALAPPDATA\Programs\WFC Contacts"
$entry = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\WfcContacts'
$version = [regex]::Match((Split-Path -Leaf $Setup), '-(\d+\.\d+\.\d+)\.exe').Groups[1].Value
$session = (Get-Process -Id $PID).SessionId -ne 0

Check 'icon of the setup program' (Get-ShellIcon $Setup 'setup') 'ours'
if ($session) {
    $p = Start-Process $Setup -PassThru
    Wait-Window $p
    Check 'setup opens its window' ($p.MainWindowHandle -ne [IntPtr]::Zero)
    Save-Screen 'setup'
    Stop-Process $p -ErrorAction SilentlyContinue; $p.WaitForExit()
}
$p = Start-Process $Setup -ArgumentList '/silent', '/desktop', "`"/log:$Out\install.log`"" -PassThru -Wait
Check 'install' $p.ExitCode 0
Check 'files' ((Get-ChildItem $folder | Sort-Object Name).Name -join ' ') 'contactctl.exe contacts.exe LICENSE.txt setup.exe'
$values = Get-ItemProperty $entry
Check 'entry in the list of apps' "$($values.DisplayName) $($values.DisplayVersion)" "WFC Contacts $version"
Check 'icon of the program' (Get-ShellIcon $values.DisplayIcon 'program') 'ours'
Check 'small icon of the program' (Get-ShellIcon $values.DisplayIcon 'program-small' 1) 'ours'
$links = foreach ($place in 'Programs', 'Desktop') { Join-Path $shell.SpecialFolders.Item($place) 'WFC Contacts.lnk' }
foreach ($i in 0, 1) {
    $name = ('start menu', 'desktop')[$i]
    Check "shortcut, $name" $(if (Test-Path $links[$i]) { $shell.CreateShortcut($links[$i]).TargetPath }) "$folder\contacts.exe"
    Check "icon, $name" (Get-ShellIcon $links[$i] $name.Replace(' ', '-')) 'ours'
}

[IO.File]::WriteAllText("$Out\one.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:Eva Example`r`nEND:VCARD`r`n")
$null = & "$folder\contactctl.exe" import "$Out\one.vcf"
Check 'contactctl imports' $LASTEXITCODE 0
Check 'contactctl lists' ((& "$folder\contactctl.exe" list | Out-String).Contains('Eva Example'))

if ($session) {
    $p = Start-Process "$folder\contacts.exe" -PassThru
    Wait-Window $p
    Check 'Contacts runs' $p.HasExited 'False'
    Check 'Contacts opens its window' $p.MainWindowTitle.Contains('Contacts')
    foreach ($size in 1, 0) {
        $icon1 = [Clean.Native]::SendMessageW($p.MainWindowHandle, 0x7f, [IntPtr]$size, [IntPtr]::Zero)
        Check "icon of the window, $(('small', 'large')[$size])" (Compare-Icon $icon1 "window-$size") 'ours'
    }
    $null = [Clean.Native]::SetForegroundWindow($p.MainWindowHandle)
    Start-Sleep 1
    Save-Screen 'contacts'
    $null = $p.CloseMainWindow()
    Check 'Contacts ends' $p.WaitForExit(20000)
} else {
    # Without a desktop WFC keeps the windows to itself, and a script works them.
    'note  no desktop here: the window was only read, not looked at'
    [IO.File]::WriteAllLines("$Out\look.ui", @('wait 1500', 'get frmMain.lblStatus caption', 'click frmMain.mnuExit'))
    $p = Start-Process "$folder\contacts.exe" -ArgumentList '--ui-script', "$Out\look.ui" -RedirectStandardOutput "$Out\look.txt" -PassThru
    $null = $p.Handle
    Check 'Contacts starts and ends' "$($p.WaitForExit(60000)) $($p.ExitCode)" 'True 0'
    Check 'its window counts the contacts' ([IO.File]::ReadAllText("$Out\look.txt").Contains('1 contact'))
}
if (-not $p.HasExited) { Stop-Process $p; $p.WaitForExit() }

# The real Contacts folder of this Windows, which nobody uses.
Remove-Item Env:WFC_CONTACTS_HOME
$place = "$env:USERPROFILE\Contacts"
$ini = if (Test-Path "$place\desktop.ini") { (Get-FileHash (Get-Item -Force "$place\desktop.ini").FullName).Hash }
$null = & "$folder\contactctl.exe" import "$Out\one.vcf"
$book = "$place\Contacts"
Check 'a file in the Contacts folder' (Test-Path "$book\Eva Example.vcf")
Check 'its own desktop.ini is as it was' $(if ($ini) { (Get-FileHash (Get-Item -Force "$place\desktop.ini").FullName).Hash }) $ini
Check 'accounts and the rest are in AppData' (Test-Path "$env:APPDATA\wfc-contacts\books")
$contacts = $Icon
$Icon = Join-Path (Split-Path $contacts) 'folder.ico'
if (Test-Path $Icon) { Check 'icon of the address book' (Get-ShellIcon $book 'folder') 'ours' }
if ($session) {
    # Two pictures of how Explorer shows it, with large icons.
    foreach ($name in 'Family', 'Work') { $null = & "$folder\contactctl.exe" add-book $name }
    foreach ($name in 'Ann Adams', 'Jane Doe', 'Mary Smith', 'Otto Example') {
        [IO.File]::WriteAllText("$book\$name.vcf", "BEGIN:VCARD`r`nVERSION:4.0`r`nFN:$name`r`nEND:VCARD`r`n")
    }
    $null = & "$folder\contactctl.exe" list
    foreach ($one in @('explorer', $place), @('explorer-book', $book)) {
        Start-Process explorer.exe "`"$($one[1])`""
        Start-Sleep 5
        $shown = @((New-Object -ComObject Shell.Application).Windows() | Where-Object { $_.Document.Folder.Self.Path -eq $one[1] })
        if ($shown) { $shown[0].Document.CurrentViewMode = 1; $shown[0].Document.IconSize = 96; $shown[0].Left = 150; $shown[0].Top = 60; $shown[0].Width = 800; $shown[0].Height = 480
            Start-Sleep 2; $shown[0].Refresh() }
        Start-Sleep 8
        Save-Screen $one[0]
        if ($shown) { $shown[0].Quit() }
    }
}
# The same folder, moved by the user.
Add-Type -Namespace Clean -Name Known -MemberDefinition '[DllImport("shell32", CharSet = CharSet.Unicode)] public static extern int SHSetKnownFolderPath(ref Guid id, uint flags, IntPtr token, string path);'
$id = [Guid]'56784854-C6CB-462B-8169-88E350ACB882'
$null = New-Item -ItemType Directory -Force "$Out\moved"
$moved = [Clean.Known]::SHSetKnownFolderPath([ref]$id, 0, [IntPtr]::Zero, "$Out\moved")
if ($moved -eq -2147024894 -and -not $session) {
    # (The account System has no such folder that could be moved.)
    'note  the Contacts folder of this account cannot be moved: not tried'
} else {
    Check 'Contacts folder moved' $moved 0
    CheckText 'not taken for empty' (& "$folder\contactctl.exe" list | Out-String) 'Eva Example'
    CheckText 'and asks for it there' (& "$folder\contactctl.exe" files | Out-String) "$Out\moved\Contacts"
    $null = & "$folder\contactctl.exe" files restore
    Check 'the files are in the moved one' (Test-Path "$Out\moved\Contacts\Eva Example.vcf")
    $null = [Clean.Known]::SHSetKnownFolderPath([ref]$id, 0, [IntPtr]::Zero, $place)
}
$Icon = $contacts
$env:WFC_CONTACTS_HOME = "$Out\home"

$line = $values.QuietUninstallString
$p = Start-Process "$folder\setup.exe" -ArgumentList $line.Substring($line.IndexOf('/remove')) -PassThru -Wait
Check 'remove' $p.ExitCode 0
for ($i = 0; $i -lt 100 -and (Test-Path $folder); $i++) { Start-Sleep -Milliseconds 200 }
Check 'folder is gone' (Test-Path $folder) 'False'
Check 'entry is gone' (Test-Path $entry) 'False'
Check 'shortcuts are gone' "$(Test-Path $links[0]) $(Test-Path $links[1])" 'False False'
Check 'the files in the Contacts folder stay' (Test-Path "$book\Eva Example.vcf")
Check 'and their icon' (Test-Path "$book\folder.ico")
Check 'the contacts stay' (@(Get-ChildItem "$Out\home\Contacts" -Recurse -Filter *.vcf).Count) 1
"$good passed, $bad failed"
exit $bad
