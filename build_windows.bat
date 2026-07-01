@echo off
REM Build a standalone double-click Windows .exe (no Python needed by the end
REM user). Run this once on a Windows machine; the result appears in dist\.

cd /d "%~dp0"

python -m venv .build-venv
".build-venv\Scripts\python" -m pip install --upgrade pip
".build-venv\Scripts\pip" install -r requirements.txt pyinstaller

".build-venv\Scripts\pyinstaller" ^
    --name "Bank Statement Analyzer" ^
    --windowed ^
    --onefile ^
    --noconfirm ^
    --collect-all deep_translator ^
    --collect-all pdfplumber ^
    --collect-all pdfminer ^
    app.py

echo.
echo Done. Find the program at: dist\Bank Statement Analyzer.exe
echo You can copy that .exe to your Desktop and double-click it.
pause
