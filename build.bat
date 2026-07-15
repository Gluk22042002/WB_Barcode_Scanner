@echo off
cd /d "%~dp0"

echo Building WB Barcode Scanner...
echo.

echo [1/3] Checking dependencies...
pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo Installing PyInstaller...
    pip install pyinstaller
)

echo [2/3] Building EXE...
python -m PyInstaller --noconfirm --onefile --windowed --name "WB_Barcode_Scanner" --icon "logo.ico" --add-data "logo.png;." --hidden-import=wbsdk --hidden-import=requests --hidden-import=PIL --hidden-import=openpyxl scanner.py

echo [3/3] Copying files...
if not exist "dist" mkdir dist
copy /Y "logo.png" "dist\" >nul 2>&1
copy /Y "scanner_config.json" "dist\" >nul 2>&1

echo.
echo BUILD COMPLETE!
echo EXE file: dist\WB_Barcode_Scanner.exe
echo.
pause
