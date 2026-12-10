#!/bin/bash
# One-time setup: a private Python environment with python-pptx and Pillow for ccd.py.
# Safe to run again; prints the python to use.
set -euo pipefail
VENV="$HOME/.cache/cr-customer-call-decks/venv"
if [ ! -x "$VENV/bin/python" ]; then
  python3 -m venv "$VENV"
fi
"$VENV/bin/python" -m pip install --quiet --disable-pip-version-check "python-pptx>=1.0,<2" "Pillow>=10" "lxml>=5" "pypdf>=4,<6"
"$VENV/bin/python" -c "import pptx, PIL; print('ready:', '$VENV/bin/python')"
