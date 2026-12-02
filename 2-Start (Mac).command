#!/bin/bash
# XProGuard Bulk Email - daily start. Double-click; the dashboard opens in your browser.
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then echo " Setup not done yet. Double-click '1-Setup (Mac).command' first."; read -p " Press Enter"; exit 1; fi
echo " Starting XProGuard Bulk Email... keep this window open while mails are sending."
.venv/bin/python -m streamlit run app.py --server.headless false --browser.gatherUsageStats false
