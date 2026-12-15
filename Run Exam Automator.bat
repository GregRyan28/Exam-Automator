@echo off
title Exam Automator
cd /d "%~dp0"
where py >nul 2>nul && (set PY=py -3) || (set PY=python)
%PY% --version >nul 2>nul
if errorlevel 1 (
  echo Python 3 is not installed. Get it from https://www.python.org/downloads/
  echo ^(tick "Add python.exe to PATH" during setup^), then run this file again.
  pause
  exit /b 1
)
%PY% -c "import customtkinter, pdfplumber, reportlab, openpyxl" >nul 2>nul
if errorlevel 1 (
  echo First run: installing the libraries Exam Automator needs...
  %PY% -m pip install --upgrade -r requirements.txt
  if errorlevel 1 (
    echo Installing failed - check your internet connection and try again.
    pause
    exit /b 1
  )
)
%PY% exam_automator.py
if errorlevel 1 pause
