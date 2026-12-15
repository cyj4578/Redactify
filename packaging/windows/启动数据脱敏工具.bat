@echo off
setlocal
cd /d "%~dp0"
if not exist "%~dp0python\pythonw.exe" (
  echo [ERROR] Python runtime not found: python\pythonw.exe
  pause
  exit /b 1
)
start "" "%~dp0python\pythonw.exe" "%~dp0gui.py" %*
exit /b 0
