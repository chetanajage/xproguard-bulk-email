#!/bin/bash
# XProGuard Bulk Email - one-time setup. Double-click once.
cd "$(dirname "$0")"
echo; echo " === XProGuard Bulk Email: setup ==="; echo
if ! command -v python3 >/dev/null 2>&1; then
  echo " Python 3 is not installed. Install it from https://www.python.org/downloads/ and run this again."
  open https://www.python.org/downloads/; read -p " Press Enter to close"; exit 1
fi
python3 -m venv .venv || { echo " Could not create .venv"; read -p " Press Enter"; exit 1; }
echo " Installing requirements (2-3 minutes the first time) ..."
.venv/bin/python -m pip install --upgrade pip >/dev/null
.venv/bin/python -m pip install -r requirements.txt || { echo " Install failed. Check internet and try again."; read -p " Press Enter"; exit 1; }
echo; echo " Setup done. From now on just double-click '2-Start (Mac).command'."; read -p " Press Enter to close"
