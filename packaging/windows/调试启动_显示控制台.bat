@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "%~dp0python\python.exe" (
  echo [ERROR] Python runtime not found: python\python.exe
  pause
  exit /b 1
)
"%~dp0python\python.exe" "%~dp0gui.py" %*
echo.
echo GUI exited. Copy any error text above when reporting a problem.
pause
