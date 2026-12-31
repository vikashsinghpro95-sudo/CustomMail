@echo off
setlocal enabledelayedexpansion

echo === CutomMail Windows Production Build ===
python --version || exit /b 1

if not exist .venv (
    python -m venv .venv
)
call .venv\Scripts\activate.bat

python -m pip install --upgrade pip
pip install -r requirements.txt || exit /b 1

echo Verifying Windows COM, WebView2, and merge imports...
python -c "import webview, premailer, openpyxl, platformdirs, win32com.client.dynamic, pythoncom, pywintypes; print('Imports OK')" || exit /b 1

echo Running test suite before packaging...
python -m pytest -v || exit /b 1

echo Building PyInstaller bundle...
pyinstaller --clean --noconfirm cutommail.spec || exit /b 1

echo.
echo Build finished: dist\CutomMail\CutomMail.exe
echo Tip: Keep the entire dist\CutomMail folder together when distributing on Windows 10/11.
endlocal
