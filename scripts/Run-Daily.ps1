# 7:00 PM Kuwait. Pick up a newer TeleOWS export, score 1 Nov through now, publish the phone page.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Target = Join-Path $Root "Grounding installation progress.xlsx"
$Downloads = Join-Path $env:USERPROFILE "Downloads"
$Log = Join-Path $Root "dashboard\last-run.txt"
New-Item -ItemType Directory -Force -Path (Split-Path $Log) | Out-Null

if ((Test-Path -LiteralPath $Target) -and (Test-Path -LiteralPath $Downloads)) {
    $current = (Get-Item -LiteralPath $Target).LastWriteTime
    $fresh = Get-ChildItem -LiteralPath $Downloads -Filter "*.xlsx" -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -like "task_work_export*" -and $_.LastWriteTime -gt $current } |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
    if ($fresh) {
        Copy-Item -LiteralPath $fresh.FullName -Destination $Target -Force
        Add-Content -LiteralPath $Log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') copied $($fresh.Name)"
    }
}

$Node = @(
    "$env:LOCALAPPDATA\Programs\cursor\resources\app\resources\helpers\node.exe",
    "$env:ProgramFiles\nodejs\node.exe"
) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
if (-not $Node) { throw "Node.js was not found." }
& $Node (Join-Path $PSScriptRoot "Build-GroundingReport.mjs")
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
& (Join-Path $PSScriptRoot "Send-Popup.ps1")

Push-Location $Root
try {
    git add -- "dashboard/dashboard-data.js" "dashboard/data.json" "docs" | Out-Null
    $dirty = git diff --cached --name-only
    if ($dirty) {
        git commit -m "Update the grounding phone dashboard."
        git push
        Add-Content -LiteralPath $Log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') pushed phone dashboard"
    } else {
        Add-Content -LiteralPath $Log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') phone dashboard unchanged"
    }
} catch {
    Add-Content -LiteralPath $Log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') push skipped: $($_.Exception.Message)"
    Write-Host "Phone page rebuilt. Cloud push did not complete: $($_.Exception.Message)"
} finally {
    Pop-Location
}
Write-Host "Report rebuilt from $Target"
