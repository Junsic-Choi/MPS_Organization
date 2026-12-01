@echo off
chcp 65001 > nul
cd /d "%~dp0"
title SAP ERP 최신 데이터 원클릭 자동 동기화 (ZPPM6680 + ZPPR6470)
color 0B

echo ==============================================================================
echo   [DN Solutions] SAP ERP 최신 소요 결합 데이터 자동 동기화
echo   ZPPM6680 (1840 남산 / 1842 성주) + ZPPR6470 (가공품 / 남산 A급 유니트)
echo   ※ SAP Logon에 미리 로그인되어 있어야 합니다.
echo ==============================================================================
echo.

set "NODE_EXE=%~dp0node.exe"
if not exist "%NODE_EXE%" set "NODE_EXE=node"

rem 대시보드 서버가 켜져 있으면 서버에서 실행 (캐시 갱신 / 부품 이력 대장 / 작업 이력이 함께 처리됨)
netstat -aon | findstr :8890 | findstr LISTENING >nul
if %errorlevel% equ 0 goto VIA_SERVER

echo [INFO] 대시보드 서버가 꺼져 있어 동기화 엔진을 직접 실행합니다.
"%NODE_EXE%" sap_automation\sync_engine.js
goto RESULT

:VIA_SERVER
echo [INFO] 대시보드 서버를 통해 동기화를 실행합니다. (진행 상황은 대시보드 화면에서도 확인 가능)
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference='Stop';" ^
  "try { $r = Invoke-RestMethod -Method Post -Uri 'http://127.0.0.1:8890/api/sync-sap' -ContentType 'application/json' -Body '{\"trigger\":\"bat\"}'; Write-Host $r.message } catch { Write-Host ('[ERROR] ' + $_.Exception.Message); exit 1 };" ^
  "Start-Sleep 3; $last='';" ^
  "while ($true) { $s = Invoke-RestMethod 'http://127.0.0.1:8890/api/sync-sap/status';" ^
  "  if ($s.statusText -ne $last) { Write-Host ('  ' + $s.statusText); $last = $s.statusText };" ^
  "  if (-not $s.running) { if ($s.error) { exit 1 } else { exit 0 } };" ^
  "  Start-Sleep 10 }"

:RESULT
if %ERRORLEVEL% EQU 0 (
    echo.
    echo ==============================================================================
    echo   [성공] 4개 파일(1840 남산, 1842 성주 생산계획 및 부품 소요량)이 최신 데이터로 동기화되었습니다.
    echo   대시보드 화면에서 새로고침(F5)하면 최신 계획이 반영됩니다.
    echo ==============================================================================
) else (
    echo.
    echo ==============================================================================
    echo   [안내] 동기화 중 오류가 발생했습니다.
    echo   SAP Logon 로그인 상태와 SAP 화면의 팝업 여부를 확인해 주세요.
    echo ==============================================================================
)
echo.
pause
