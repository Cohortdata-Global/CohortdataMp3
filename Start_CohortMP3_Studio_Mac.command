#!/bin/bash
# CohortMP3 Studio - Mac launcher. Double-click (first time: right-click > Open, or run: bash Start_CohortMP3_Studio_Mac.command)
cd "$(dirname "$0")"
export PATH="/opt/homebrew/bin:/usr/local/bin:$PATH"
export HOMEBREW_NO_AUTO_UPDATE=1 HOMEBREW_NO_ENV_HINTS=1
echo "=== CohortMP3 Studio ==="

ok() { "$1" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)' 2>/dev/null; }
PY=""
for c in python3.13 python3.12 python3.11 /opt/homebrew/bin/python3 /usr/local/bin/python3 python3; do
  if command -v "$c" >/dev/null && ok "$c"; then PY="$(command -v "$c")"; break; fi
done
if [ -z "$PY" ] && command -v brew >/dev/null; then
  echo "Installing Python 3.12..."; brew install python@3.12
  for c in /opt/homebrew/bin/python3.12 /usr/local/bin/python3.12; do ok "$c" && PY="$c" && break; done
fi
if [ -z "$PY" ]; then
  echo "Python 3.11 or newer is needed. Install it from https://www.python.org/downloads/ and run this again."
  read -n1 -p "Press any key to close"; exit 1
fi
echo "Using $("$PY" --version)"

if ! command -v ffprobe >/dev/null; then
  if command -v brew >/dev/null; then echo "Installing ffmpeg..."; brew install ffmpeg; fi
  command -v ffprobe >/dev/null || echo "WARNING: ffmpeg is missing - install it (brew install ffmpeg) before processing."
fi

if [ -x .venv/bin/python ] && ! ok .venv/bin/python; then rm -rf .venv; fi
[ -d .venv ] || "$PY" -m venv .venv
source .venv/bin/activate
python -m pip -q install --upgrade pip
echo "Installing / updating the app and yt-dlp (keeps YouTube support current)..."
python -m pip -q install -U -r requirements.txt || { echo "Package install failed - check the internet and run again."; read -n1; exit 1; }

if [ ! -f .env ]; then
  cp .env.example .env
  echo "A new .env file was created. Add your DEEPGRAM_API_KEY and ANTHROPIC_API_KEY, save, then run this again."
  open -e .env; read -n1 -p "Press any key to close"; exit 0
fi

python app.py
