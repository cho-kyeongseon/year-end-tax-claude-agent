@echo off
title Yeonmal
cd /d "%~dp0"
set PYTHONUTF8=1
where py >nul 2>nul
if %errorlevel%==0 (
  py -3 scripts\web_server.py %*
) else (
  python scripts\web_server.py %*
)
if errorlevel 1 pause
