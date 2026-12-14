#!/usr/bin/env bash
# Antigravity Office Viewer & Markdown Live Editor — One-Line macOS / Linux Installer
# Usage:
#   curl -fsSL https://raw.githubusercontent.com/dalu0415/antigravity-office-viewer/main/scripts/install.sh | bash

set -euo pipefail

REPO="${OFFICE_VIEWER_REPO:-dalu0415/antigravity-office-viewer}"
REF="${OFFICE_VIEWER_REF:-main}"
if [[ -n "${OFFICE_VIEWER_ARCHIVE_URL:-}" ]]; then
  ARCHIVE_URL="${OFFICE_VIEWER_ARCHIVE_URL}"
elif [[ "${REF}" =~ ^v[0-9] ]]; then
  ARCHIVE_URL="https://github.com/${REPO}/archive/refs/tags/${REF}.tar.gz"
else
  ARCHIVE_URL="https://github.com/${REPO}/archive/refs/heads/${REF}.tar.gz"
fi

PLUGINS_DIR="${OFFICE_VIEWER_PLUGINS_DIR:-${HOME}/.gemini/config/plugins}"
DEST="${PLUGINS_DIR}/office-viewer"
TMP_DIR="$(mktemp -d 2>/dev/null || mktemp -d -t 'ov-install')"
STAGING_DIR="${PLUGINS_DIR}/.office-viewer.staging.$$"
BACKUP_DIR="${PLUGINS_DIR}/.office-viewer.old.$$"

cleanup() {
  rm -rf "${TMP_DIR}" "${STAGING_DIR}" 2>/dev/null || true
}
trap cleanup EXIT

echo ""
echo "============================================================"
echo "  Antigravity Office Viewer & Markdown Live Editor v1.8.1"
echo "============================================================"

SRC_BUNDLE=""
if [[ -z "${OFFICE_VIEWER_ARCHIVE_URL:-}" && -n "${BASH_SOURCE[0]:-}" && -f "${BASH_SOURCE[0]}" ]]; then
  SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd -P)"
  if [[ -f "${SCRIPT_DIR}/../office-viewer/plugin.json" ]]; then
    SRC_BUNDLE="$(cd "${SCRIPT_DIR}/../office-viewer" && pwd -P)"
  elif [[ -f "${SCRIPT_DIR}/office-viewer/plugin.json" ]]; then
    SRC_BUNDLE="$(cd "${SCRIPT_DIR}/office-viewer" && pwd -P)"
  fi
fi

if [[ -z "${SRC_BUNDLE}" ]]; then
  echo "[1/3] Downloading Office Viewer (${REF})..."
  TAR_PATH="${TMP_DIR}/repo.tar.gz"
  if command -v curl >/dev/null 2>&1; then
    curl -fsSL "${ARCHIVE_URL}" -o "${TAR_PATH}"
  elif command -v wget >/dev/null 2>&1; then
    wget -qO "${TAR_PATH}" "${ARCHIVE_URL}"
  else
    echo "[Error] Neither curl nor wget is available." >&2
    exit 1
  fi
  tar -xzf "${TAR_PATH}" -C "${TMP_DIR}"
  FOUND_MANIFEST="$(find "${TMP_DIR}" -type f -name 'plugin.json' | while read -r f; do
    d="$(dirname "$f")"
    if [[ -f "${d}/server/server.mjs" ]]; then
      echo "${d}"
      break
    fi
  done)"
  if [[ -z "${FOUND_MANIFEST}" ]]; then
    echo "[Error] Downloaded archive did not contain prebuilt office-viewer/plugin.json + server/server.mjs." >&2
    exit 1
  fi
  SRC_BUNDLE="${FOUND_MANIFEST}"
else
  echo "[1/3] Using local prebuilt bundle at: ${SRC_BUNDLE}"
fi

echo "[2/3] Staging clean runtime bundle into: ${DEST}"
mkdir -p "${PLUGINS_DIR}" "${STAGING_DIR}"

for f in plugin.json mcp_config.json LICENSE README.md; do
  if [[ -f "${SRC_BUNDLE}/${f}" ]]; then
    cp "${SRC_BUNDLE}/${f}" "${STAGING_DIR}/${f}"
  fi
done
for d in assets server ui; do
  if [[ ! -d "${SRC_BUNDLE}/${d}" ]]; then
    echo "[Error] Missing required directory in bundle: ${d}" >&2
    exit 1
  fi
  cp -R "${SRC_BUNDLE}/${d}" "${STAGING_DIR}/${d}"
done

for req in server/server.mjs ui/docx-viewer.html ui/xlsx-viewer.html ui/ppt-viewer.html ui/md-viewer.html ui/html-viewer.html; do
  if [[ ! -f "${STAGING_DIR}/${req}" ]]; then
    echo "[Error] Bundle integrity check failed: missing ${req}" >&2
    exit 1
  fi
done

if [[ -d "${DEST}" ]]; then
  mv "${DEST}" "${BACKUP_DIR}"
fi
if mv "${STAGING_DIR}" "${DEST}"; then
  rm -rf "${BACKUP_DIR}" 2>/dev/null || true
else
  [[ -d "${BACKUP_DIR}" && ! -d "${DEST}" ]] && mv "${BACKUP_DIR}" "${DEST}" || true
  echo "[Error] Failed to move staged plugin into ${DEST}" >&2
  exit 1
fi

echo "[3/3] Checking environment & validating plugin..."
if command -v agy >/dev/null 2>&1; then
  agy plugin validate "${DEST}" --strict
fi

if [[ ! -x "/Applications/LibreOffice.app/Contents/MacOS/soffice" ]] && ! command -v soffice >/dev/null 2>&1 && ! command -v libreoffice >/dev/null 2>&1; then
  echo "  [Tip] .docx, .xlsx/.xlsm/.xls, .html/.htm, and .md live editing work out of the box."
  echo "        For legacy .doc, PowerPoint (.pptx/.ppt) slides, and PDF export on macOS/Linux, install LibreOffice + poppler:"
  echo "          macOS:  brew install --cask libreoffice && brew install poppler"
  echo "          Ubuntu: sudo apt install libreoffice poppler-utils"
fi

echo ""
echo "SUCCESS! Installed Office Viewer v1.8.1 to: ${DEST}"
echo "Open or refresh Antigravity Desktop to preview Office files and live-edit Markdown in the side panel."
