@echo off
REM Builds dist\SimpleSheets.exe from source. Needs Python 3.10+ installed.
python -m pip install -r requirements.txt || exit /b 1
python -m PyInstaller --noconfirm --onefile --windowed --name SimpleSheets --exclude-module numpy --exclude-module pandas simple_sheets.py || exit /b 1
copy /Y install.ps1 dist\ >nul
echo.
echo Done: dist\SimpleSheets.exe
