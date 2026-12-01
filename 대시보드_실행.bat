@chcp 65001 >nul
@echo off
cd /d "%~dp0"
title [MPS Dashboard Launcher]

rem Node.js check: bundled node.exe first, then system node
if exist node.exe goto START
where node >nul 2>&1
if %errorlevel% equ 0 goto START
echo [ERROR] Node.js(node.exe)를 찾을 수 없습니다. 폴더에 node.exe가 있는지 확인해 주세요.
pause
exit /b 1

:START
call "%~dp01.배경실행_대시보드.bat"
echo [INFO] 서버 준비를 기다린 뒤 브라우저로 대시보드를 엽니다...
ping 127.0.0.1 -n 4 >nul
start "" "http://localhost:8890"
echo [OK] 대시보드를 열었습니다. 이 창은 곧 닫힙니다.
ping 127.0.0.1 -n 2 >nul
exit
