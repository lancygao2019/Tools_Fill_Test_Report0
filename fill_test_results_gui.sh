#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

PYTHON_CMD=""
if command -v python3 &>/dev/null; then
    PYTHON_CMD="python3"
elif command -v python &>/dev/null; then
    PYTHON_CMD="python"
fi

if [[ -z "$PYTHON_CMD" ]]; then
    echo "Python 3 not found. Install from https://www.python.org/downloads/"
    exit 1
fi

if ! "$PYTHON_CMD" -c "import openpyxl, docx" &>/dev/null; then
    echo "Installing dependencies: openpyxl python-docx"
    "$PYTHON_CMD" -m pip install -r "$SCRIPT_DIR/requirements.txt"
fi

exec "$PYTHON_CMD" "$SCRIPT_DIR/fill_test_results_gui.py" "$@"
