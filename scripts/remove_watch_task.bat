@echo off
rem Remove the scheduled DataButlerWatch task.
schtasks /Delete /TN "DataButlerWatch" /F
pause
