@echo off
chcp 65001 >nul
echo === CHUAN HOA GIAO AN QUAN SU - LU DOAN 96 ===
python -c "import webview, docx, win32com" >nul 2>&1
if errorlevel 1 (
    echo Dang cai dat thu vien can thiet...
    python -m pip install -r requirements.txt
)
python main.py
if errorlevel 1 pause
