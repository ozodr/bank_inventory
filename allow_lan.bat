@echo off
REM ============================================================
REM  Windows Firewall'da 8000-portni ochadi (LAN kirish uchun).
REM  Bu faylni SICHQONCHA O'NG TUGMASI -> "Run as administrator".
REM ============================================================

net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [XATO] Bu faylni administrator sifatida ishga tushiring!
    echo Sichqoncha o'ng tugmasi -^> "Run as administrator".
    pause
    exit /b 1
)

netsh advfirewall firewall delete rule name="Django LAN 8000" >nul 2>&1
netsh advfirewall firewall add rule name="Django LAN 8000" dir=in action=allow protocol=TCP localport=8000

echo.
echo [OK] 8000-port ochildi. Endi start_server.bat ni ishga tushiring.
echo Boshqa qurilmadan kiring:  http://10.16.12.79:8000
echo.
pause
