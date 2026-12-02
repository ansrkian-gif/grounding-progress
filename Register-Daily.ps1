# Daily 19:00 local time (7:00 PM Kuwait on this PC). Runs when this Windows account is logged on.
$ErrorActionPreference = "Stop"
$script = Join-Path $PSScriptRoot "Run-Daily.ps1"
$action = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$script`""
$tn = "Grounding installation progress"
schtasks /Create /F /TN $tn /SC DAILY /ST 19:00 /TR $action /RL LIMITED
if ($LASTEXITCODE -ne 0) { throw "Could not create scheduled task $tn" }
Write-Host "Scheduled task created: $tn at 19:00 daily"
