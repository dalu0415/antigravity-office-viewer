#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd -P)"
if [[ -f "${SCRIPT_DIR}/../office-viewer/plugin.json" ]]; then
  SRC="$(cd "${SCRIPT_DIR}/../office-viewer" && pwd -P)"
elif [[ -f "${SCRIPT_DIR}/office-viewer/plugin.json" ]]; then
  SRC="$(cd "${SCRIPT_DIR}/office-viewer" && pwd -P)"
elif [[ -f "${SCRIPT_DIR}/plugin.json" ]]; then
  SRC="${SCRIPT_DIR}"
else
  echo "[Error] plugin.json not found near ${SCRIPT_DIR}"
  exit 1
fi

PLUGINS_DIR="${HOME}/.gemini/config/plugins"
mkdir -p "${PLUGINS_DIR}"
DEST_PARENT="$(cd "${PLUGINS_DIR}" && pwd -P)"
DEST="${DEST_PARENT}/office-viewer"

DEST_CANON="${DEST}"
if [[ -d "${DEST}" ]]; then
  DEST_CANON="$(cd "${DEST}" && pwd -P)"
fi

if [[ "${SRC}" == "${DEST_CANON}" ]]; then
  echo "Plugin is already located at target directory: ${DEST}"
else
  rm -rf "${DEST}"
  mkdir -p "${DEST}"
  cp "${SRC}/plugin.json" "${DEST}/plugin.json"
  cp "${SRC}/mcp_config.json" "${DEST}/mcp_config.json"
  [[ -f "${SRC}/README.md" ]] && cp "${SRC}/README.md" "${DEST}/README.md"
  [[ -f "${SRC}/LICENSE" ]] && cp "${SRC}/LICENSE" "${DEST}/LICENSE"
  cp -R "${SRC}/assets" "${DEST}/assets"
  cp -R "${SRC}/server" "${DEST}/server"
  cp -R "${SRC}/ui" "${DEST}/ui"
  echo "Installed Office Viewer v1.8.0 to: ${DEST}"
fi

if command -v agy >/dev/null 2>&1; then
  agy plugin validate "${DEST}" --strict
fi
echo "Done! Reopen or refresh Antigravity App to use Office Viewer v1.8.0."
