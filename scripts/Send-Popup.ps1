# One lock-screen alert through the same ntfy app as the PM dashboard.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Dash = Join-Path $Root "dashboard"
$topicFile = Join-Path $Root "ntfy-topic.txt"
if (-not (Test-Path -LiteralPath $topicFile)) {
    Write-Host "No ntfy-topic.txt. Popup skipped."
    exit 0
}
$topic = (Get-Content -LiteralPath $topicFile -Raw).Trim()
if (-not $topic) { exit 0 }
$title = (Get-Content -LiteralPath (Join-Path $Dash "ntfy-title.txt") -Raw).Trim()
$body = Join-Path $Dash "ntfy-body.txt"
$click = "https://ansrkian-gif.github.io/grounding-progress/alert.html"
curl.exe -fsS `
    -H "Title: $title" `
    -H "Priority: 5" `
    -H "Tags: warning" `
    -H "Click: $click" `
    -H "Actions: view, Open full screen, $click, clear=true" `
    --data-binary "@$body" `
    "https://ntfy.sh/$topic"
Write-Host "Popup sent."
