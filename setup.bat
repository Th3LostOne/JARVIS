@echo off
title JARVIS Setup — LINKS Mark II
cd /d "%~dp0"

echo.
echo  ============================================================
echo   JARVIS -- LINKS MARK II  //  SETUP
echo  ============================================================
echo.

rem Use the Python launcher so this works on any PC / any username.
set PY=py -3.10
%PY% --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [!] Python 3.10 not found.
    echo     JARVIS needs exactly Python 3.10 ^(newer versions break audio packages^).
    echo     Download 3.10 from https://www.python.org/downloads/ and tick
    echo     "Add python.exe to PATH" during install, then run this again.
    pause & exit /b 1
)
for /f "delims=" %%v in ('%PY% --version') do echo [+] %%v found.

echo [+] Upgrading pip...
%PY% -m pip install --upgrade pip --quiet

echo [+] Installing core packages...
%PY% -m pip install speechrecognition pyaudio pyttsx3 requests pystray pillow psutil --quiet
if %errorlevel% neq 0 (
    echo [!] PyAudio may have failed. Trying the pipwin route...
    %PY% -m pip install pipwin --quiet && %PY% -m pipwin install pyaudio
)

echo [+] Installing voice + audio packages...
%PY% -m pip install edge-tts pygame pyaudiowpatch "numpy<2.0" --quiet

echo [+] Installing system-control packages...
%PY% -m pip install pycaw screen-brightness-control pyperclip --quiet

echo [+] Installing integrations (Spotify, Shazam, Discord)...
%PY% -m pip install spotipy shazamio pypresence icalendar recurring-ical-events faster-whisper uiautomation "sherpa-onnx==1.13.8" "numpy<2.0" --quiet

echo.
set /p DEMUCS="[?] Install Demucs + PyTorch for anime OST vocal removal? (~1 GB) [y/N]: "
if /i "%DEMUCS%"=="y" (
    echo [+] Installing Demucs + torch ^(may take a few minutes^)...
    %PY% -m pip install torch torchaudio --index-url https://download.pytorch.org/whl/cpu --quiet
    %PY% -m pip install demucs soundfile --quiet
    %PY% -m pip install "numpy<2.0" --quiet
)

echo.
echo [+] Checking everything...
%PY% diagnose.py --no-open >nul 2>&1
if %errorlevel% equ 0 (
    echo [+] All checks passed.
) else (
    echo [!] Some checks need attention -- run DIAGNOSE_JARVIS.bat for details.
)

echo.
echo  ============================================================
echo   NEXT STEPS:
echo  ============================================================
echo.
echo  1. Install Ollama:   https://ollama.com
echo  2. Pull a model:     ollama pull llama3.1:8b
echo  3. Run JARVIS:       double-click START_JARVIS.bat
echo  4. Optional keys:    create local_secrets.py ^(see README^)
echo.
echo  Look for the J icon in your system tray (bottom-right).
echo  Say "Jarvis, show commands" to see everything it can do.
echo.
pause
