@echo off
rem OfficeDiff: double-click to open the start page in your browser,
rem or drag one/two files (old, new) onto this file.
chcp 65001 >nul
setlocal
set "PYCMD="
where py >nul 2>nul && set "PYCMD=py -3"
if not defined PYCMD (python -c "import sys" >nul 2>nul && set "PYCMD=python")
if not defined PYCMD (
  echo Python 3.11 or newer is required: https://www.python.org/downloads/
  echo During setup, tick "Add python.exe to PATH".
  pause
  exit /b 1
)
echo OfficeDiff is running. Close this window to quit.
%PYCMD% "%~dp0run.py" %*
if errorlevel 1 pause
