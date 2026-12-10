#!/bin/bash
# One-time setup: a private Python environment with python-pptx, Pillow, pypdf and pypdfium2 for ccd.py.
# Works on macOS and in Git Bash on Windows (Claude Code's shell there). Safe to run again;
# prints the python to use.
set -euo pipefail
VENV="$HOME/.cache/cr-customer-call-decks/venv"
case "$(uname -s)" in
  MINGW*|MSYS*|CYGWIN*) BIN="$VENV/Scripts"; EXE=python.exe ;;
  *) BIN="$VENV/bin"; EXE=python ;;
esac
if [ ! -x "$BIN/$EXE" ]; then
  if command -v python3 >/dev/null 2>&1 && python3 -c "import sys; sys.exit(sys.version_info < (3, 9))" 2>/dev/null; then
    PY=python3
  elif command -v py >/dev/null 2>&1; then
    PY="py -3"
  elif command -v python >/dev/null 2>&1; then
    PY=python
  else
    echo "No Python 3 found. Install Python 3.9 or newer (python.org) and run this again." >&2
    exit 1
  fi
  mkdir -p "$(dirname "$VENV")"
  $PY -m venv "$VENV"
fi
"$BIN/$EXE" -m pip install --quiet --disable-pip-version-check \
  "python-pptx>=1.0,<2" "Pillow>=10" "lxml>=5" "pypdf>=4,<6" "pypdfium2>=4,<6"
"$BIN/$EXE" -c "import pptx, PIL, pypdfium2; print('ready:', r'$BIN/$EXE')"
