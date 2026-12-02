# Register the grounding report for 7:00 PM every day. Runs when this Windows account is logged on.
$ErrorActionPreference = "Stop"
$script = Join-Path $PSScriptRoot "Run-Daily.ps1"
$action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$script`""
$trigger = New-ScheduledTaskTrigger -Daily -At "19:00"
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
Register-ScheduledTask -TaskName "Grounding Installation Progress" -Action $action -Trigger $trigger -Settings $settings -Force | Out-Null
$info = Get-ScheduledTask -TaskName "Grounding Installation Progress"
$when = (Get-ScheduledTaskInfo -TaskName "Grounding Installation Progress").NextRunTime
Write-Host "Scheduled task: $($info.TaskName)"
Write-Host "Next run: $when"
Write-Host "Command: $($info.Actions.Execute) $($info.Actions.Arguments)"
