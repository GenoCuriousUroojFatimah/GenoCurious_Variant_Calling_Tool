@echo off
cd /d "%~dp0"
py -m pip install -r requirements.txt
echo.
echo Done. You can close this window.
pause
