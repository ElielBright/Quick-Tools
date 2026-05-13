@echo off
REM Build Quick Tools into a standalone .exe
REM Requires PyInstaller: pip install pyinstaller

cd /d "%~dp0"

echo Installing PyInstaller...
pip install pyinstaller

echo Building executable...
pyinstaller --onefile --windowed --name "QuickTools" main.py

echo.
echo Done! .exe is in the dist\ folder.
pause
