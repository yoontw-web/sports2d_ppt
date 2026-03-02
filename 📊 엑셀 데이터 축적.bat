@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

echo ======================================
echo Exporting analysis data to Excel...
echo ======================================

python export_to_excel.py

echo.
echo Done. Check the data folder.
pause
endlocal
