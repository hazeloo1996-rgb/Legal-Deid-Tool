#!/bin/bash
set -e

cd "$(dirname "$0")"

echo "Legal-Deid-Tool local launcher"
echo "Project: $(pwd)"
echo

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 was not found. Please install Python 3 first."
  read -r -p "Press Enter to close..."
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "Creating local Python environment..."
  python3 -m venv .venv
fi

source .venv/bin/activate

python - <<'PY'
import importlib.util
import subprocess
import sys

packages = {
    "docx": "python-docx",
    "openpyxl": "openpyxl",
    "fitz": "PyMuPDF",
}

missing = [pip_name for import_name, pip_name in packages.items()
           if importlib.util.find_spec(import_name) is None]

if missing:
    print("Installing missing document readers:", ", ".join(missing))
    subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])
else:
    print("Document readers are ready.")
PY

echo
echo "Starting local service..."
echo "The browser should open automatically. If it does not, visit:"
echo "http://127.0.0.1:7890"
echo

python desensitizer.py
