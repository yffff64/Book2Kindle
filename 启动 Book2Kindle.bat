@echo off
setlocal
set "APP=%~dp0book2kindle.py"

if not "%~1"=="" goto cli

if exist "D:\anaconda3\pythonw.exe" (
    start "" "D:\anaconda3\pythonw.exe" "%APP%"
    exit /b 0
)
where pyw >nul 2>nul
if %errorlevel%==0 (
    start "" pyw -3 "%APP%"
    exit /b 0
)
where pythonw >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw "%APP%"
    exit /b 0
)
echo Python was not found. Please install Python 3.10+ first.
pause
exit /b 1

:cli
if exist "D:\anaconda3\python.exe" (
    "D:\anaconda3\python.exe" "%APP%" %*
    exit /b %errorlevel%
)
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 "%APP%" %*
    exit /b %errorlevel%
)
where python >nul 2>nul
if %errorlevel%==0 (
    python "%APP%" %*
    exit /b %errorlevel%
)
echo Python was not found. Please install Python 3.10+ first.
exit /b 1