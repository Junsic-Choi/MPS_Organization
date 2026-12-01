@echo off
chcp 65001 >nul
cd /d "%~dp0"
title MPS Dashboard - Windows 자동 시작 등록

echo ==============================================================
echo   Windows 로그인 시 MPS 대시보드 서버를 자동 시작하도록 등록합니다.
echo   (자동 재시작 감시 포함 / 기존 start_mps_dashboard.vbs 는 대체)
echo ==============================================================
echo.
choice /c YN /m "등록하시겠습니까"
if errorlevel 2 exit /b 0

set "STARTUP=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut('%STARTUP%\MPS_Dashboard.lnk'); $s.TargetPath='wscript.exe'; $s.Arguments='\"%~dp0run_dashboard_hidden.vbs\"'; $s.WorkingDirectory='%~dp0'; $s.Save()"
if exist "%STARTUP%\start_mps_dashboard.vbs" (
    move /y "%STARTUP%\start_mps_dashboard.vbs" "%~dp0_archive\start_mps_dashboard.vbs.bak" >nul
    echo [INFO] 기존 시작 스크립트 start_mps_dashboard.vbs 는 _archive 로 옮겼습니다.
)
echo.
echo [OK] 등록 완료: %STARTUP%\MPS_Dashboard.lnk
echo      해제하려면 위 바로가기 파일을 삭제하면 됩니다.
pause
