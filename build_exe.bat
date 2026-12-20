@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
)
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

echo Building TriScreen_Presenter.exe (onefile + icon)...
pyinstaller --noconfirm --clean ^
  --name TriScreen_Presenter ^
  --windowed ^
  --onefile ^
  --icon app_icon.ico ^
  --add-data "app_icon.ico;." ^
  --add-data "app_icon.png;." ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  --hidden-import pywintypes ^
  --hidden-import pymupdf ^
  --hidden-import pptx ^
  triscreen_presenter.py

if exist "dist\TriScreen_Presenter.exe" (
    echo.
    echo [SUCCESS] Built dist\TriScreen_Presenter.exe
) else (
    echo.
    echo [ERROR] Build failed! Check messages above.
)
pause
