@echo off
rem Double-click to generate the single-sheet report with the command-line code.
rem The window stays open at the end (pause) so you can read the result or any error.
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py"
%PY% code\build_report.py
echo.
echo Report generated in the output folder (see above for the exact path).
pause
