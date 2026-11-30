@echo off
rem Start QE Agent from the project root, wherever this is launched from.
cd /d "%~dp0"
".venv\Scripts\python.exe" -m uvicorn app.main:app --reload --reload-dir app --port 8000
