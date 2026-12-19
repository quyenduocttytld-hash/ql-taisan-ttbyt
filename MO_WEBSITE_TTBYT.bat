@echo off
chcp 65001 >nul
title He thong Quan ly TTBYT - Tram Y te Phuong Langbiang

cd /d "%~dp0"
set "TTBYT_HOST=0.0.0.0"
set "TTBYT_PORT=8080"

netstat -ano | findstr ":8080 " | findstr "LISTENING" >nul
if not errorlevel 1 goto open_browser

start "" /B pythonw run.py
set /a tries=0

:wait_loop
ping -n 2 127.0.0.1 >nul
netstat -ano | findstr ":8080 " | findstr "LISTENING" >nul
if not errorlevel 1 goto open_browser
set /a tries+=1
if %tries% lss 15 goto wait_loop

echo.
echo [LOI] Khong the khoi dong may chu web tai cong 8080.
echo Vui long kiem tra tep nhat ky: data\server.log
echo.
pause
exit /b 1

:open_browser
start "" "http://127.0.0.1:8080"
