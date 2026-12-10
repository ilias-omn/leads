@echo off
rem Double-click this file to start Business Finder. Keep the black window open while you use it.
title Business Finder
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo Python is not installed, or "Add python.exe to PATH" was not ticked during installation.
    echo Install it from https://www.python.org/downloads/ and try again.
    pause
    exit /b 1
)

python -c "import flask, phonenumbers, pandas, openpyxl, requests, bs4" >nul 2>nul
if errorlevel 1 (
    echo First start: installing the required packages, please wait...
    python -m pip install -r requirements.txt
)

python app.py
if errorlevel 1 pause
