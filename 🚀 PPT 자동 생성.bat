@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

echo ======================================
echo Running full PPT generation...
echo ======================================

echo [1/2] Generate PPT files
python main.py

echo.
echo [2/2] Update student metadata in PPT
python update_ppt_student_info.py

echo.
echo Done. Check the output_ppt folder.
pause
endlocal
