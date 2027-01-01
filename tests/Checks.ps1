# Dot-source this. Counts checks; the last line of a test is the sum.

$script:passed = 0
$script:wrong = 0

function Check([string]$Name, $Got, $Wanted) {
    if ("$Got" -ceq "$Wanted") { $script:passed++; return }
    $script:wrong++
    "FAIL  $Name`n  got    [$Got]`n  wanted [$Wanted]"
}

function CheckHas([string]$Name, [string]$Text, [string]$Part) {
    if ($Text.Contains($Part)) { $script:passed++; return }
    $script:wrong++
    "FAIL  $Name`n  no     [$Part]`n  in     [$Text]"
}

function Report { "$script:passed passed, $script:wrong failed" }

# Runs contactctl and gives its text. The exit code is in $script:code.
function Invoke-Contacts([string]$HomeFolder, [string[]]$Arguments, [string]$Password) {
    $start = [Diagnostics.ProcessStartInfo]::new("$Programs\contactctl.exe")
    foreach ($one in $Arguments) { $start.ArgumentList.Add($one) }
    $start.Environment['WFC_CONTACTS_HOME'] = $HomeFolder
    $start.RedirectStandardInput = $start.RedirectStandardOutput = $start.RedirectStandardError = $true
    $start.StandardOutputEncoding = [Text.Encoding]::UTF8
    $start.StandardInputEncoding = [Text.UTF8Encoding]::new($false)
    $start.CreateNoWindow = $true
    $process = [Diagnostics.Process]::Start($start)
    if ($Password) { $process.StandardInput.WriteLine($Password) }
    $process.StandardInput.Close()
    $errors = $process.StandardError.ReadToEndAsync()
    $text = $process.StandardOutput.ReadToEnd()
    if (-not $process.WaitForExit(30000)) { $process.Kill() }
    $script:code = $process.ExitCode
    ($text + $errors.Result).TrimEnd()
}
