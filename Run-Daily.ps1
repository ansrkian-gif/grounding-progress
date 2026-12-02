# Same 7:00 PM job as scripts\Run-Daily.ps1.
& (Join-Path $PSScriptRoot "scripts\Run-Daily.ps1")
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
