@echo off
rem Double-click to open the single-sheet GUI window (this folder's run_app.py).
rem The window stays open until you close it; pause keeps errors visible if it fails.
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py"
%PY% run_app.py
echo.
echo GUI closed. If an error appeared above, install dependencies first:
echo %PY% -m pip install -r code\requirements.txt
pause
