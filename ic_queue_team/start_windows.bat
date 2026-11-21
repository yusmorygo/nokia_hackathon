@echo off
REM Double-click this file on Windows. The first run installs packages (1-3 minutes).
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (set PY=py) else (set PY=python)

%PY% --version >nul 2>nul
if not %errorlevel%==0 (
  echo Python is not installed. Install it from https://www.python.org/downloads/
  echo Tick "Add python.exe to PATH" during installation, then run this file again.
  pause
  exit /b 1
)

if not exist .venv (
  echo Creating virtual environment...
  %PY% -m venv .venv || (echo Could not create .venv & pause & exit /b 1)
)

call .venv\Scripts\activate.bat
pip install -q -r requirements.txt || (echo Package install failed. Check the internet connection. & pause & exit /b 1)

echo Starting the app. The browser opens in a few seconds.
echo Keep this window open while you work. Close it to stop the app.
start "" cmd /c "timeout /t 4 /nobreak >nul && start http://localhost:8501"
streamlit run app.py
pause
