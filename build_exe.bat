@echo off
cd /d "%~dp0"
py -m pip install pyinstaller PySide6
py -m PyInstaller --noconsole --noconfirm --name GenoCurious app.py
xcopy /E /I /Y scripts dist\GenoCurious\scripts
copy /Y tools.json dist\GenoCurious\tools.json
echo.
echo Done. Open dist\GenoCurious\GenoCurious.exe
pause
