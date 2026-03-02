@echo off
chcp 65001 > nul
cd /d "%~dp0"

set "INPUT_DIR=%~dp0ppts_to_convert"
set "OUTPUT_DIR=%~dp0converted_pdf"

if not exist "%INPUT_DIR%" mkdir "%INPUT_DIR%"
if not exist "%OUTPUT_DIR%" mkdir "%OUTPUT_DIR%"

echo ==========================================
echo   PPT to PDF Converter
echo ==========================================
echo [1] Put .ppt/.pptx files in:
echo     %INPUT_DIR%
echo [2] PDF files will be saved to:
echo     %OUTPUT_DIR%
echo.
pause

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0convert_ppt_to_pdf.ps1" -InputDir "%INPUT_DIR%" -OutputDir "%OUTPUT_DIR%" -Recurse

echo.
echo ==========================================
if errorlevel 1 (
    echo   Finished with errors. Check logs above.
) else (
    echo   Completed successfully.
)
echo ==========================================
pause
