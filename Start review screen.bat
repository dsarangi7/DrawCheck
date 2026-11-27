@echo off
chcp 65001 >nul
REM Starts the review screen on this PC and opens it in the browser.
REM Keep this window open while working; close it to stop the tool.
cd /d "%~dp0"
start "" http://127.0.0.1:5050
".venv\Scripts\python.exe" tool\server.py
pause
