@echo off
REM CohortMP3 Studio - Windows launcher. Double-click to start. Keep this window open while batches run.
setlocal EnableDelayedExpansion
cd /d "%~dp0"
title CohortMP3 Studio
set "PATH=%LOCALAPPDATA%\Microsoft\WinGet\Links;%PATH%"
echo === CohortMP3 Studio ===

REM yt-dlp needs Python 3.11 or newer
set "PY="
for %%V in (3.13 3.12 3.11) do (
  if not defined PY (
    py -%%V -c "import sys" >nul 2>nul && set "PY=py -%%V"
  )
)
if not defined PY (
  python -c "import sys; sys.exit(0 if sys.version_info >= (3,11) else 1)" >nul 2>nul && set "PY=python"
)
if not defined PY (
  echo Installing Python 3.12...
  winget install --id Python.Python.3.12 -e --accept-source-agreements --accept-package-agreements
  py -3.12 -c "import sys" >nul 2>nul && set "PY=py -3.12"
)
if not defined PY (
  echo.
  echo Python 3.11 or newer is needed. Install it from https://python.org ^(tick "Add python.exe to PATH"^), then run this again.
  pause
  exit /b 1
)
echo Using %PY%

where ffprobe >nul 2>nul
if errorlevel 1 (
  echo Installing ffmpeg...
  winget install --id Gyan.FFmpeg -e --accept-source-agreements --accept-package-agreements
)

if exist .venv\Scripts\python.exe (
  .venv\Scripts\python.exe -c "import sys; sys.exit(0 if sys.version_info >= (3,11) else 1)" >nul 2>nul || rmdir /s /q .venv
)
if not exist .venv %PY% -m venv .venv
call .venv\Scripts\activate.bat
python -m pip -q install --upgrade pip
echo Installing / updating the app and yt-dlp ^(keeps YouTube support current^)...
python -m pip -q install -U -r requirements.txt
if errorlevel 1 (
  echo Could not install the app's packages. Check the internet connection and run this again.
  pause
  exit /b 1
)

if not exist .env (
  copy .env.example .env >nul
  echo.
  echo A new .env file was created. Paste your DEEPGRAM_API_KEY and ANTHROPIC_API_KEY into it, save, close Notepad.
  notepad .env
)

python app.py
echo.
echo The app has stopped.
pause
