@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === DONG GOI DONG THOI CA 2 APP .EXE OFFLINE (L96) ===
python -c "import webview, docx, win32com, PyInstaller" >nul 2>&1
if errorlevel 1 (
    echo Dang cai dat thu vien dong goi...
    python -m pip install -r requirements.txt
)
echo.
echo [1/2] Dang build App Nguoi dung: ChuanHoaGiaoAn_L96.exe ...
pyinstaller --noconfirm --clean --onefile --windowed --name "ChuanHoaGiaoAn_L96" --add-data "web;web" main.py
if errorlevel 1 (
    echo Loi build ChuanHoaGiaoAn_L96.exe!
    pause
    exit /b 1
)
echo.
echo [2/2] Dang build App Quan tri tao ma: TaoMa_L96_Admin.exe ...
pyinstaller --noconfirm --clean --onefile --windowed --name "TaoMa_L96_Admin" --paths "." --add-data "admin_tool\web;web" admin_tool\admin_main.py
if errorlevel 1 (
    echo Loi build TaoMa_L96_Admin.exe!
    pause
    exit /b 1
)
echo.
echo ====================================================================
echo HOAN TAT CA 2 FILE .EXE:
echo   1. Gui nguoi dung : dist\ChuanHoaGiaoAn_L96.exe
echo   2. Rieng cho Admin: dist\TaoMa_L96_Admin.exe
echo ====================================================================
pause
