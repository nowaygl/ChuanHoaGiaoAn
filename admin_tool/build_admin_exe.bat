@echo off
chcp 65001 >nul
cd /d "%~dp0\.."
echo === DONG GOI APP QUAN TRI TAO MA (TaoMa_L96_Admin.exe) ===
python -c "import webview, PyInstaller" >nul 2>&1
if errorlevel 1 (
    python -m pip install -r requirements.txt
)
pyinstaller --noconfirm --clean --onefile --windowed --name "TaoMa_L96_Admin" --paths "." --add-data "admin_tool\web;web" admin_tool\admin_main.py
echo.
echo Hoan tat! File chay doc lap nam tai: dist\TaoMa_L96_Admin.exe
echo LUU Y: Khong chia se file admin_secret_key.json len GitHub hay cho nguoi khac!
pause
