@echo off
rem Watch the DataButler_Inbox folder: every Excel/CSV file dropped in gets an automatic report.
rem Keep this window open while watching; close it (or press Ctrl+C) to stop.
cd /d "%~dp0.."
set PYTHONIOENCODING=utf-8
python -m databutler watch %*
if errorlevel 1 (
  echo.
  echo Could not start the folder watcher. Make sure Python and the requirements are installed.
  pause
)
