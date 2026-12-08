@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [1/1] Installing Python dependencies...
where python >nul 2>nul
if %errorlevel%==0 (
  python -m pip install -r requirements.txt
) else (
  py -m pip install -r requirements.txt
)
echo.
echo Done. You can close this window.
pause
