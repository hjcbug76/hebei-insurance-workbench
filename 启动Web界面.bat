@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Starting Web UI. Open the URL printed below in your browser.
python main.py
pause
