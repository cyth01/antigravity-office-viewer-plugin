$ErrorActionPreference = 'Stop'

$sourceDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$targetDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\office-viewer"

Write-Host "Installing Antigravity Office Viewer Plugin to: $targetDir" -ForegroundColor Cyan

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  throw "Node.js 22+ is required. Please install Node.js from https://nodejs.org/"
}

New-Item -ItemType Directory -Force -Path $targetDir | Out-Null

$items = @(
  "plugin.json",
  "mcp_config.json",
  "package.json",
  "assets",
  "rules",
  "scripts",
  "server",
  "skills",
  "src"
)

foreach ($item in $items) {
  $srcPath = Join-Path $sourceDir $item
  $dstPath = Join-Path $targetDir $item
  if (Test-Path $dstPath) {
    Remove-Item -Recurse -Force $dstPath
  }
  Copy-Item -Recurse -Force $srcPath $dstPath
}

Push-Location $targetDir
try {
  Write-Host "Installing npm dependencies..." -ForegroundColor Cyan
  npm install --no-audit --no-fund
  if ($LASTEXITCODE -ne 0) { throw "npm install failed" }

  Write-Host "Building single-file MCP App UI..." -ForegroundColor Cyan
  npm run build
  if ($LASTEXITCODE -ne 0) { throw "npm run build failed" }
} finally {
  Pop-Location
}

Write-Host ""
Write-Host "Installation complete!" -ForegroundColor Green
Write-Host "Antigravity automatically discovers plugins in $targetDir."
Write-Host "Open the '+' menu in the side pane (or Customizations) to use Office Viewer."
