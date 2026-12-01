@echo off
rem ==========================================================================
rem  MPS Dashboard server watchdog
rem  - Runs server.js and restarts it automatically if it crashes or exits.
rem  - Stops for good only when sap_cache\server.stop exists
rem    (created by the dashboard "server shutdown" button or the launchers).
rem  - Logs: server_run.log / server_err.log (rotated above 10 MB)
rem ==========================================================================
setlocal
cd /d "%~dp0"
title MPS_Dashboard_Watchdog

set "NODE_EXE=%~dp0node.exe"
if not exist "%NODE_EXE%" set "NODE_EXE=node"

:loop
if exist "%~dp0sap_cache\server.stop" goto end

for %%A in ("server_run.log") do if %%~zA GTR 10485760 move /y "server_run.log" "server_run.old.log" >nul
for %%A in ("server_err.log") do if %%~zA GTR 10485760 move /y "server_err.log" "server_err.old.log" >nul

echo [%date% %time%] watchdog: starting server >> server_run.log
"%NODE_EXE%" server.js >> server_run.log 2>> server_err.log
echo [%date% %time%] watchdog: server exited (code %errorlevel%) >> server_run.log

if exist "%~dp0sap_cache\server.stop" goto end
rem Restart after a short pause (avoid tight crash loops)
timeout /t 5 /nobreak >nul
goto loop

:end
echo [%date% %time%] watchdog: stopped by server.stop flag >> server_run.log
endlocal
