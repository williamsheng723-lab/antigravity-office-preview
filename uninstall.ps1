$ErrorActionPreference = "Stop"

# Antigravity Office Preview - uninstaller
# Pure ASCII on purpose: Windows PowerShell 5.1 reads BOM-less .ps1 as ANSI.

$TargetDir = Join-Path $env:USERPROFILE ".gemini\config\sidecars\office-preview"

if (-not (Test-Path $TargetDir)) {
    Write-Host "[info] Not installed: $TargetDir" -ForegroundColor Yellow
    exit 0
}

Write-Host "This will remove:" -ForegroundColor Cyan
Write-Host "  $TargetDir"
Get-ChildItem $TargetDir -File -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    - $($_.Name)" }
Write-Host ""
$answer = Read-Host "Type YES to remove, anything else to abort"
if ($answer -ne "YES") {
    Write-Host "[abort] Nothing changed." -ForegroundColor Yellow
    exit 0
}

$Adapter = Join-Path $TargetDir "chat_integration.py"
$PrismModule = Join-Path $env:USERPROFILE ".gemini\config\plugins\obsidian-prism\host-workbench-enhancer.js"
$AutoFlag = Join-Path $env:USERPROFILE ".gemini\antigravity\sidecar_data\office-preview\data\chat-preview.enabled"
$HasAdapter = (Test-Path -LiteralPath $PrismModule) -and
    (Select-String -LiteralPath $PrismModule -SimpleMatch "/* office-preview:chat-start */" -Quiet)
if ((Test-Path -LiteralPath $Adapter) -and ($HasAdapter -or (Test-Path -LiteralPath $AutoFlag))) {
    $PythonExe = (Get-Content -LiteralPath (Join-Path $TargetDir "sidecar.json") -Raw -Encoding UTF8 | ConvertFrom-Json).command
    $Action = if ($HasAdapter) { "remove" } else { "auto-off" }
    & $PythonExe -X utf8 $Adapter $Action
    if ($LASTEXITCODE -ne 0) { throw "Could not remove the Prism adapter. Files were retained." }
}
Remove-Item -LiteralPath $TargetDir -Recurse -Force
Write-Host "[done] Removed. Restart Antigravity to drop the panel." -ForegroundColor Green
