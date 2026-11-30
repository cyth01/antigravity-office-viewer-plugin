$ErrorActionPreference = 'Stop'
$targetDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\office-viewer"
if (Test-Path $targetDir) {
  Remove-Item -Recurse -Force $targetDir
  Write-Host "Removed $targetDir" -ForegroundColor Green
} else {
  Write-Host "Plugin directory not found: $targetDir" -ForegroundColor Yellow
}
