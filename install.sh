#!/usr/bin/env bash
set -euo pipefail

SOURCE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET_DIR="${HOME}/.gemini/config/plugins/office-viewer"

if ! command -v node >/dev/null 2>&1; then
  echo "Error: Node.js 22+ is required. Please install Node.js first." >&2
  exit 1
fi

echo "Installing Antigravity Office Viewer Plugin to: ${TARGET_DIR}"
mkdir -p "${TARGET_DIR}"

for item in plugin.json mcp_config.json package.json assets rules scripts server skills src; do
  rm -rf "${TARGET_DIR:?}/${item}"
  cp -R "${SOURCE_DIR}/${item}" "${TARGET_DIR}/${item}"
done

cd "${TARGET_DIR}"
echo "Installing npm dependencies..."
npm install --no-audit --no-fund

echo "Building single-file MCP App UI..."
npm run build

echo ""
echo "Installation complete!"
echo "Antigravity automatically discovers plugins in ${TARGET_DIR}."
echo "Open the '+' menu in the side pane (or Customizations) to use Office Viewer."
