@echo off
chcp 65001 >nul
title Chia se Website TTBYT trong don vi - Tram Y te Phuong Langbiang

cd /d "%~dp0"
set "TTBYT_HOST=0.0.0.0"
set "TTBYT_PORT=8080"

netstat -ano | findstr "0.0.0.0:8080 " | findstr "LISTENING" >nul
if not errorlevel 1 goto show_link

start "" /B pythonw run.py
set /a tries=0

:wait_loop
ping -n 2 127.0.0.1 >nul
netstat -ano | findstr "0.0.0.0:8080 " | findstr "LISTENING" >nul
if not errorlevel 1 goto show_link
set /a tries+=1
if %tries% lss 15 goto wait_loop

echo [LOI] Khong the khoi dong may chu tai cong 8080.
pause
exit /b 1

:show_link
netsh advfirewall firewall show rule name="TTBYT_Langbiang_8080" >nul 2>&1
if errorlevel 1 (
    netsh advfirewall firewall add rule name="TTBYT_Langbiang_8080" dir=in action=allow protocol=TCP localport=8080 >nul 2>&1
)

for /f "usebackq delims=" %%i in (`powershell -NoProfile -Command "(Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.InterfaceAlias -notlike '*Loopback*' -and $_.IPAddress -notlike '169.254.*' } | Select-Object -First 1 -ExpandProperty IPAddress)"`) do set "LAN_IP=%%i"

echo.
echo ========================================================================
echo   DUONG LINK CHIA SE TRONG MANG NOI BO (WI-FI / LAN) TRAM Y TE
echo ========================================================================
echo.
echo   - Tren may chu nay:        http://127.0.0.1:8080
echo   - Chia se cho dong nghiep: http://%LAN_IP%:8080
echo.
echo   (Da tu dong sao chep link http://%LAN_IP%:8080 vao Clipboard - Ctrl+V de gui)
echo ========================================================================
echo.
echo http://%LAN_IP%:8080| clip
pause
