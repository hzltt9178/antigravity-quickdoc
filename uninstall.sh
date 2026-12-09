#!/usr/bin/env bash
set -euo pipefail

PLUGIN_DIR="${HOME}/.gemini/config/plugins/antigravity-quickdoc"
DATA_DIR="${HOME}/.gemini/antigravity/plugin_data/antigravity-quickdoc"

if [ -d "${PLUGIN_DIR}" ]; then
  rm -rf "${PLUGIN_DIR}"
  echo "Removed plugin directory: ${PLUGIN_DIR}"
fi

if [ -d "${DATA_DIR}" ]; then
  rm -rf "${DATA_DIR}"
  echo "Removed plugin data directory: ${DATA_DIR}"
fi

echo "Uninstall complete. Please restart Antigravity if it is currently running."
