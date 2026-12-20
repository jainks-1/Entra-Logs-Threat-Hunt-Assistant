#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

echo "[*] Installing dependencies for Entra Logs Threat Hunt Assistant..."

PYTHON=""
if command -v python3 >/dev/null 2>&1; then
    PYTHON="python3"
elif command -v python >/dev/null 2>&1; then
    PYTHON="python"
else
    echo "[ERROR] Python 3 was not found."
    echo "Install Python 3, then run this script again."
    exit 1
fi

if ! "$PYTHON" -c 'import sys; raise SystemExit(0 if sys.version_info.major == 3 else 1)' >/dev/null 2>&1; then
    echo "[ERROR] The selected Python executable is not Python 3."
    exit 1
fi

"$PYTHON" --version
"$PYTHON" -m pip install --upgrade pip
"$PYTHON" -m pip install --upgrade pandas openpyxl
"$PYTHON" -c "import pandas, openpyxl"

echo
echo "[+] Installation complete."
echo "[+] Run the application with: $PYTHON $SCRIPT_DIR/ThreatHunt.py"
