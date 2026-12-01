@echo off
chcp 65001 >nul
cd /d "%~dp0"
title MPS Dashboard - background start

rem 1) Stop any running server/watchdog cleanly (stop flag -> watchdog exits after node stops)
if not exist "sap_cache" mkdir "sap_cache"
echo stop> "sap_cache\server.stop"
for /f "tokens=5" %%a in ('netstat -aon ^| findstr :8890 ^| findstr LISTENING') do taskkill /f /pid %%a >nul 2>&1
ping 127.0.0.1 -n 3 >nul
del /q "sap_cache\server.stop" >nul 2>&1

rem 2) Start the watchdog (auto-restarts the server if it crashes), hidden
wscript.exe "%~dp0run_dashboard_hidden.vbs"

echo [OK] MPS 대시보드 서버를 백그라운드에서 시작했습니다. (자동 재시작 감시 포함)
echo [INFO] 접속 주소: http://localhost:8890
ping 127.0.0.1 -n 3 >nul
rem call 로 불려도 호출한 배치(대시보드_실행.bat)가 계속 진행되도록 exit /b 사용
exit /b 0
