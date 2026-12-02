@echo off
REM XProGuard Bulk Email - daily start. Double-click; the dashboard opens in your browser.
cd /d "%~dp0"
title XProGuard Bulk Email - keep this window open while sending
if not exist ".venv\Scripts\python.exe" (
  echo  Setup not done yet. Double-click "1-Setup (Windows).bat" first.
  pause
  exit /b 1
)
echo  Starting XProGuard Bulk Email... the browser opens in a few seconds.
echo  Keep this window open while mails are sending. Close it to stop the app.
".venv\Scripts\python.exe" -m streamlit run app.py --server.headless false --browser.gatherUsageStats false
pause
