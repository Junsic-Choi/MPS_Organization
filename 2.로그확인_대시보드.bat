@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem Foreground server start (console log view, no auto-restart)
if not exist "sap_cache" mkdir "sap_cache"
echo stop> "sap_cache\server.stop"
for /f "tokens=5" %%a in ('netstat -aon ^| findstr :8890 ^| findstr LISTENING') do taskkill /f /pid %%a >nul 2>&1
ping 127.0.0.1 -n 3 >nul
del /q "sap_cache\server.stop" >nul 2>&1
echo [INFO] MPS 서버를 터미널 모드로 시작합니다. (이 창을 닫으면 서버도 종료됩니다)
start http://localhost:8890
if exist node.exe (
    node.exe server.js
) else (
    node server.js
)
pause
