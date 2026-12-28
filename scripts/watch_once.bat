@echo off
rem One pass over the inbox (used by the scheduled Task Scheduler job).
cd /d "%~dp0.."
set PYTHONIOENCODING=utf-8
if not exist "DataButler_Inbox" mkdir "DataButler_Inbox"
if exist "dist\DataButler.exe" (
  "dist\DataButler.exe" watch --once >> "DataButler_Inbox\watch.log" 2>&1
) else (
  python -m databutler watch --once >> "DataButler_Inbox\watch.log" 2>&1
)
