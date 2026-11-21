#!/bin/bash
# Double-click this file on macOS. The first run installs packages (1-3 minutes).
cd "$(dirname "$0")" || exit 1

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 is not installed. Install it from https://www.python.org/downloads/ and run again."
  read -n 1 -s -r -p "Press any key to close..."
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "Creating virtual environment..."
  python3 -m venv .venv || { echo "Could not create .venv"; read -n 1 -s -r; exit 1; }
fi

source .venv/bin/activate
pip install -q -r requirements.txt || { echo "Package install failed. Check the internet connection."; read -n 1 -s -r; exit 1; }

echo "Starting the app. The browser opens in a few seconds."
echo "Keep this window open while you work. Close it to stop the app."
( sleep 4 && open "http://localhost:8501" ) &
streamlit run app.py
