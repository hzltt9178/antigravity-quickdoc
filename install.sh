#!/usr/bin/env bash
set -euo pipefail

SOURCE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PLUGINS_DIR="${HOME}/.gemini/config/plugins"
TARGET_DIR="${PLUGINS_DIR}/antigravity-quickdoc"

if ! command -v node >/dev/null 2>&1; then
  echo "Error: Node.js >= 20.0.0 is required." >&2
  exit 1
fi

NODE_MAJOR="$(node -v | sed 's/^v//' | cut -d. -f1)"
if [ "${NODE_MAJOR}" -lt 20 ]; then
  echo "Error: Node.js >= 20.0.0 is required (found $(node -v))." >&2
  exit 1
fi

mkdir -p "${PLUGINS_DIR}"

if [ "${SOURCE_DIR}" != "${TARGET_DIR}" ]; then
  rm -rf "${TARGET_DIR}"
  cp -R "${SOURCE_DIR}" "${TARGET_DIR}"
fi

VIEWER_DIR="${TARGET_DIR}/sidecars/viewer"
if [ ! -d "${VIEWER_DIR}/node_modules" ]; then
  echo "Installing offline dependencies..."
  npm --prefix "${VIEWER_DIR}" install --no-audit --no-fund
fi

echo ""
echo "QuickDoc installed to: ${TARGET_DIR}"
echo "Please restart Google Antigravity and verify QuickDoc is enabled under Plugins."
