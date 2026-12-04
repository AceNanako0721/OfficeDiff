@echo off
rem OfficeDiff: double-click to open the start page in your browser,
rem or drag one/two files (old, new) onto this file.
rem Without a console window: double-click OfficeDiff.pyw instead.
chcp 65001 >nul 2>nul
setlocal
set "PYEXE="
set "CHK=import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)"
rem 1) commands on PATH, in order (the py launcher first)
for %%C in ("py -3" "py" "python3" "python" "python3.13" "python3.12" "python3.11") do (
  if not defined PYEXE ( %%~C -c "%CHK%" >nul 2>nul && set "PYEXE=%%~C" )
)
rem 2) usual python.org install folders (per-user, all-users, old style), newest first
for %%V in (Python314 Python313 Python312 Python311 Python314-32 Python313-32 Python312-32 Python311-32) do (
  for %%R in ("%LocalAppData%\Programs\Python" "%ProgramFiles%" "%ProgramFiles(x86)%" "C:") do (
    if not defined PYEXE if exist "%%~R\%%V\python.exe" ( "%%~R\%%V\python.exe" -c "%CHK%" >nul 2>nul && set PYEXE="%%~R\%%V\python.exe" )
  )
)
if not defined PYEXE (
  echo Python 3.11 or newer was not found.
  echo Install it from https://www.python.org/downloads/
  echo ^(during setup, tick "Add python.exe to PATH"^), then run this again.
  pause
  exit /b 1
)
echo OfficeDiff is running. Close this window to quit.
%PYEXE% "%~dp0run.py" %*
if errorlevel 1 pause
