@echo off
rem Start QE Agent from the project root, wherever this is launched from.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo QE Agent is not set up yet. Run setup.bat first.
  pause
  exit /b 1
)
echo QE Agent: open http://localhost:8000 in your browser. Press Ctrl+C here to stop.
".venv\Scripts\python.exe" -m uvicorn app.main:app --reload --reload-dir app --port 8000
