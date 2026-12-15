#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
DEST_ROOT="${HOME}/.gemini/config/plugins"
DEST_PLUGIN="${DEST_ROOT}/office-preview"

echo "=========================================="
echo "  Office Preview Plugin Installer (Unix)"
echo "=========================================="

PYTHON_BIN=""
for cand in python3 python; do
  if command -v "$cand" >/dev/null 2>&1; then
    if "$cand" -c "import sys; assert sys.version_info >= (3, 10)" >/dev/null 2>&1; then
      PYTHON_BIN="$("$cand" -c 'import sys; print(sys.executable)')"
      break
    fi
  fi
done

if [ -z "$PYTHON_BIN" ]; then
  echo "[ERROR] Python 3.10+ is required." >&2
  exit 1
fi
echo "[1/3] Found Python: $PYTHON_BIN"

if ! command -v soffice >/dev/null 2>&1 && ! command -v libreoffice >/dev/null 2>&1; then
  echo "[WARN] LibreOffice (soffice) was not found on PATH. Install LibreOffice to convert .pptx/.docx files."
fi

echo "[2/3] Installing Python dependencies..."
"$PYTHON_BIN" -m pip install -r "${SCRIPT_DIR}/requirements.txt"

echo "[3/3] Copying plugin to ${DEST_PLUGIN}..."
rm -rf "${DEST_PLUGIN}"
mkdir -p "${DEST_PLUGIN}/ui"
cp -R "${SCRIPT_DIR}/assets" "${DEST_PLUGIN}/"
cp -R "${SCRIPT_DIR}/server" "${DEST_PLUGIN}/"
cp -R "${SCRIPT_DIR}/skills" "${DEST_PLUGIN}/"
cp -R "${SCRIPT_DIR}/ui/dist" "${DEST_PLUGIN}/ui/"
cp "${SCRIPT_DIR}/plugin.json" "${SCRIPT_DIR}/requirements.txt" "${SCRIPT_DIR}/README.md" "${SCRIPT_DIR}/README.zh-CN.md" "${SCRIPT_DIR}/LICENSE" "${DEST_PLUGIN}/"

"$PYTHON_BIN" - "${DEST_PLUGIN}/mcp_config.json" "$PYTHON_BIN" <<'PYEOF'
import json, sys
cfg_path, py_bin = sys.argv[1], sys.argv[2]
data = {
    "mcpServers": {
        "office_preview": {
            "command": py_bin,
            "args": ["${PLUGIN_ROOT}/server/main.py", "--data-dir", "${PLUGIN_DATA}"],
            "env": {"PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"},
        }
    }
}
with open(cfg_path, "w", encoding="utf-8") as f:
    json.dump(data, f, indent=2)
    f.write("
")
PYEOF

echo ""
echo "Installation complete! Installed to: ${DEST_PLUGIN}"
echo "If Antigravity is running, restart the office-preview MCP server under Customizations -> Installed."
