@echo off
setlocal
cd /d "%~dp0"
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

set "PYEXE=%USERPROFILE%\.venv\Scripts\python.exe"
if not exist "%PYEXE%" set "PYEXE=%FLOW_PYTHON%"
if not defined PYEXE set "PYEXE=python"

"%PYEXE%" -c "import fastapi, uvicorn, sqlalchemy, openpyxl, multipart" >nul 2>nul
if errorlevel 1 goto nodeps

"%PYEXE%" entrypoints\cli\main.py %*
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
  echo.
  echo 服务异常退出，错误码 %RC%
  pause
)
exit /b %RC%

:nodeps
echo 解释器缺少依赖，用这个解释器执行：
echo   "%PYEXE%" -m pip install -r requirements.txt
pause
exit /b 1
