@echo off
chcp 65001 >nul
cd /d "%~dp0"
if "%~1"=="" (
  echo This is the command-line launcher. Drag an xlsx/xlsm/xls/csv/tsv file onto this file.
  pause
  exit /b 1
)
"%~dp0python\python.exe" "%~dp0desensitize_generic.py" "%~1"
pause
