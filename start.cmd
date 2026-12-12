@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 goto python
py -3 -X utf8 server.py
goto done

:python
where python >nul 2>nul
if errorlevel 1 goto missing
python -X utf8 server.py
goto done

:missing
echo Python 3 is required. Install it from https://www.python.org/downloads/windows/
pause
exit /b 1

:done
if errorlevel 1 pause
