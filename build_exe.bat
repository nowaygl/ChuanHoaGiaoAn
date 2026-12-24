@echo off
chcp 65001 >nul
echo === DONG GOI FILE .EXE OFFLINE (CHUAN HOA GIAO AN L96) ===
python -c "import webview, docx, win32com, PyInstaller" >nul 2>&1
if errorlevel 1 (
    echo Dang cai dat thu vien dong goi...
    python -m pip install -r requirements.txt
)
pyinstaller --noconfirm --clean --onefile --windowed --name "ChuanHoaGiaoAn_L96" --add-data "web;web" main.py
echo.
echo Hoan tat! File chay doc lap nam tai: dist\ChuanHoaGiaoAn_L96.exe
pause
