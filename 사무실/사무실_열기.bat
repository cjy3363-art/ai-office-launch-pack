@echo off
rem AI office - double-click to open. Close this window to stop the office.
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if %errorlevel%==0 (
  python -X utf8 "%~dp0server.py"
) else (
  py -3 -X utf8 "%~dp0server.py"
)
pause
