@echo off
chcp 65001 >nul
REM Drag one or more drawing PDFs onto this file (or double-click to process the whole "Input pdf" folder).
REM Results go to the "Output" folder: <drawing>.xlsx (MES import) + <drawing>_review.png (check against drawing).
cd /d "%~dp0"
if "%~1"=="" (
    ".venv\Scripts\python.exe" tool\pdf_to_mes.py "Input pdf"
) else (
    for %%F in (%*) do ".venv\Scripts\python.exe" tool\pdf_to_mes.py "%%~F"
)
echo.
echo Done. Yellow rows in the Excel = OCR was unsure, check them on the _review.png.
start "" "Output"
pause
