@echo off
cd /d "%~dp0"

:: Launch JARVIS with Python 3.10 (windowless, no console).
:: Find pythonw.exe through the py launcher so this works for any user/install path.
set "PYW="
for /f "delims=" %%p in ('py -3.10 -c "import os,sys;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))" 2^>nul') do set "PYW=%%p"
if not defined PYW (
    echo Python 3.10 was not found. Install it from https://www.python.org/downloads/
    echo then run setup.bat.
    pause
    exit /b 1
)
powershell -WindowStyle Hidden -Command "Start-Process '%PYW%' -ArgumentList '%~dp0jarvis.py' -WorkingDirectory '%~dp0'"

timeout /t 2 /nobreak >nul
exit
