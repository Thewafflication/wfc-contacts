# Cards, formats, books on the disk, and accounts, without a window.
param($Root, $Work, $Server, $Wfc, $Programs)
$null = New-Item -ItemType Directory -Force $Work
# (--native: without it WFC would fall back to its interpreter and hide faults.)
& $Wfc --native "$Root/tests/units/Core.vbp" -- "$Work|$Server" 2>&1 | ForEach-Object { "$_" }
if ($LASTEXITCODE) { "exit code $LASTEXITCODE" }
