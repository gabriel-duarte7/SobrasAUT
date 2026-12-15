@echo off
title Monitor Visual de Sobras - Logs
cd /d "%~dp0"

for /f "tokens=5" %%a in ('netstat -aon ^| findstr ":8765 " ^| findstr "LISTENING"') do (
    taskkill /F /PID %%a >nul 2>nul
)
timeout /t 1 /nobreak >nul

where python >nul 2>nul
if %errorlevel%==0 (
    start "Servidor Sobras" cmd /k "python -u "%~dp0servidor_sobras.py""
) else (
    start "Servidor Sobras" cmd /k "py -u "%~dp0servidor_sobras.py""
)
exit /b