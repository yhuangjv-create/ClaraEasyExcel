@echo off
REM ====================================================================
REM ClaraEasyExcel - VIP key generator (author only, never ship this)
REM   Double-click -> paste the customer's machine code -> get the code
REM This file is ASCII only on purpose: cmd would garble UTF-8 Chinese.
REM ====================================================================
title ClaraEasyExcel VIP key tool
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" goto use_venv

where python.exe >nul 2>nul
if %ERRORLEVEL%==0 goto use_python

where py.exe >nul 2>nul
if %ERRORLEVEL%==0 goto use_launcher

echo Python 3.11+ not found. Install it from https://www.python.org/downloads/
pause
exit /b 1

:use_venv
".venv\Scripts\python.exe" "tools\make_key.py"
goto done

:use_python
python "tools\make_key.py"
goto done

:use_launcher
py "tools\make_key.py"

:done
echo.
pause
