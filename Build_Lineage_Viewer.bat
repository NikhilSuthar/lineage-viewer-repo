@echo off
REM Lineage Viewer builder (Windows).
REM   Double-click        : lists the workbooks in this folder and examples\, you pick, then name the HTML.
REM   Drag workbook(s) on : builds them straight away -> <workbook>_Viewer.html next to the first one.
setlocal
set "HERE=%~dp0"
python -m pip show openpyxl >nul 2>&1 || python -m pip install -r "%HERE%requirements.txt"
if "%~1"=="" (
  python "%HERE%lineage_build.py" --folder "%HERE%."
) else (
  python "%HERE%lineage_build.py" %*
)
if errorlevel 1 (echo. & echo Build failed - see the messages above. & pause & exit /b 1)
echo.
echo Done. Open the HTML named above.
pause
