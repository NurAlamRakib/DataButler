@echo off
rem Create a Windows Task Scheduler job that checks DataButler_Inbox every 5 minutes.
rem Drop a file into DataButler_Inbox at any time and a report appears in DataButler_Inbox\_reports.
setlocal
for %%I in ("%~dp0..") do set "ROOT=%%~fI"
set "TASK=DataButlerWatch"
schtasks /Create /SC MINUTE /MO 5 /TN "%TASK%" /TR "\"%ROOT%\scripts\watch_once.bat\"" /F
if errorlevel 1 (
  echo.
  echo Could not create the scheduled task. You can still double-click scripts\watch_folder.bat to watch manually.
) else (
  echo.
  echo Task "%TASK%" created: DataButler_Inbox is checked every 5 minutes.
  echo Drop Excel / CSV files into:  %ROOT%\DataButler_Inbox
  echo Reports appear in:           %ROOT%\DataButler_Inbox\_reports
  echo To remove the schedule later, run scripts\remove_watch_task.bat
)
pause
