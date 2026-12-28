@echo off
rem DataButler web app - double-click to start, then use the browser page it opens.
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
python -m databutler ui %*
if errorlevel 1 (
  echo.
  echo Could not start the web app. Make sure Python and the requirements are installed:
  echo    pip install -r requirements.txt
  pause
)
