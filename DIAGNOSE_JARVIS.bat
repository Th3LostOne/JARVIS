@echo off
title JARVIS Diagnostics
cd /d "%~dp0"
chcp 65001 >nul
py -3.10 diagnose.py %*
echo.
pause
