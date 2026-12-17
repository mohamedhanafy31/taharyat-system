#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

PY_CMD="python3"
if ! command -v "$PY_CMD" >/dev/null 2>&1; then
    PY_CMD="python"
fi

if ! "$PY_CMD" -c "import docx" >/dev/null 2>&1; then
    echo "Installing requirements..."
    "$PY_CMD" -m pip install -r requirements.txt
fi

exec "$PY_CMD" app.py "$@"
