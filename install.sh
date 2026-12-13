#!/usr/bin/env bash
set -euo pipefail

REPO_URL="${OFFICE_PREVIEW_REPO_URL:-https://github.com/viwo50/agy-office-preview.git}"
TARGET_DIR="${HOME}/.gemini/config/plugins/office-preview"
TMP_CLONE=""

cleanup() {
  if [ -n "${TMP_CLONE}" ] && [ -d "${TMP_CLONE}" ]; then
    rm -rf "${TMP_CLONE}"
  fi
}
trap cleanup EXIT

echo "=== Installing Antigravity plugin: office-preview ==="

# 1. Check Node.js and npm
if ! command -v node >/dev/null 2>&1 || ! command -v npm >/dev/null 2>&1; then
  echo "Error: Node.js and npm are required."
  echo "Please install Node.js 18+ (e.g., 'brew install node' or from https://nodejs.org) and re-run this script."
  exit 1
fi

echo "Found Node.js: $(node -v) ($(command -v node))"

# 2. Locate plugin source (supports both local execution and curl | bash)
SRC_DIR=""
if [ -n "${BASH_SOURCE[0]:-}" ] && [ -f "${BASH_SOURCE[0]}" ]; then
  SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
  if [ -d "${SCRIPT_DIR}/office-preview" ]; then
    SRC_DIR="${SCRIPT_DIR}/office-preview"
  fi
fi

if [ -z "${SRC_DIR}" ]; then
  if ! command -v git >/dev/null 2>&1; then
    echo "Error: git is required for remote installation. Install git or download the repository archive and run ./install.sh locally."
    exit 1
  fi
  echo "Cloning latest release from GitHub..."
  TMP_CLONE="$(mktemp -d "${TMPDIR:-/tmp}/agy-office-preview.XXXXXX")"
  git clone --depth 1 "${REPO_URL}" "${TMP_CLONE}"
  SRC_DIR="${TMP_CLONE}/office-preview"
fi

# 3. Copy plugin files
mkdir -p "${HOME}/.gemini/config/plugins"
if [ -d "${TARGET_DIR}" ]; then
  echo "Updating existing installation at ${TARGET_DIR} (preserving local cache)..."
fi

mkdir -p "${TARGET_DIR}"
rsync -a --delete --exclude='node_modules' "${SRC_DIR}/" "${TARGET_DIR}/"
chmod +x "${TARGET_DIR}/bin/run-server.sh"

# 4. Install runtime dependencies
echo "Installing dependencies (npm install)..."
(cd "${TARGET_DIR}" && npm install --no-audit --no-fund)

# 5. Check LibreOffice (optional, required for Office-to-PDF conversion)
SOFFICE_FOUND=""
for c in \
  "$(command -v soffice 2>/dev/null || true)" \
  "/opt/homebrew/bin/soffice" \
  "/Applications/LibreOffice.app/Contents/MacOS/soffice" \
  "/usr/local/bin/soffice"
do
  if [ -n "$c" ] && [ -x "$c" ]; then
    SOFFICE_FOUND="$c"
    break
  fi
done

echo ""
echo "Installation complete!"
echo "Plugin directory: ${TARGET_DIR}"
echo ""
if [ -n "${SOFFICE_FOUND}" ]; then
  echo "Found LibreOffice: ${SOFFICE_FOUND}"
  echo "Full preview support enabled for PDF, Word (.docx/.doc), PowerPoint (.pptx/.ppt), and Excel (.xlsx/.xls)."
else
  echo "Note: LibreOffice was not detected."
  echo "  - Native PDF preview works out of the box."
  echo "  - To preview Word, PowerPoint, or Excel files, install LibreOffice:"
  echo "      brew install --cask libreoffice"
  echo "    or download it from https://www.libreoffice.org/download/"
fi
echo ""
echo "Next step: Open Antigravity -> Customizations -> Installed to verify 'office-preview' is active."
echo "(Plugins load automatically; restart Antigravity if it does not appear immediately.)"
