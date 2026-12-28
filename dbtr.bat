@echo off
rem DataButler command line shortcut. Usage examples:
rem   dbtr clean examples\sample_messy_sales.xlsx
rem   dbtr ask examples\sample_messy_sales.xlsx "total amount by region"
rem   dbtr chat examples\sample_messy_sales.xlsx
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
python -m databutler %*
