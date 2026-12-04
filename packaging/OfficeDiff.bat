@echo off
rem OfficeDiff: drag two files (old, new) onto this file, or run:
rem   OfficeDiff.bat old.xlsx new.xlsx
chcp 65001 >nul
setlocal
if "%~2"=="" (
  echo Usage: drag the OLD file and the NEW file onto OfficeDiff.bat together,
  echo        or run: OfficeDiff.bat old.xlsx new.xlsx
  pause
  exit /b 2
)
where py >nul 2>nul
if %errorlevel%==0 (
  py -3 "%~dp0run.py" %*
) else (
  python "%~dp0run.py" %*
)
if errorlevel 1 pause
