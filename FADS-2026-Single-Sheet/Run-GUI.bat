@echo off
rem Double-click to open the previous FADS GUI, preselected to Single-sheet mode.
rem Requires the FADS-2026 folder next to this folder (as in the repository).
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py"
if not exist "..\FADS-2026\run_app.py" (
  echo Previous GUI not found: ..\FADS-2026\run_app.py
  echo Keep the FADS-2026 folder beside FADS-2026-Single-Sheet,
  echo or use Run-Report.bat to generate the report without the GUI.
  pause
  exit /b 1
)
%PY% "..\FADS-2026\run_app.py" --single
pause
