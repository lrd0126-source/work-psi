@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if not errorlevel 1 (
  py -3 psi_app.py
) else (
  python psi_app.py
)
if errorlevel 1 (
  echo Python could not start. See the included instructions.
  pause
)
