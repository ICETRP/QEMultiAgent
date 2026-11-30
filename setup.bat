@echo off
rem One-time setup for QE Agent on a Windows PC. No admin rights needed: everything goes into .venv here.
setlocal
cd /d "%~dp0"
echo.
echo === QE Agent setup ===

where python >nul 2>nul
if errorlevel 1 (
  echo [X] Python not found. Install Python 3.11+ from python.org ^(tick "Add python.exe to PATH"^)
  echo     or from Microsoft Store / Company Portal, then run setup.bat again.
  goto :fail
)
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)"
if errorlevel 1 (
  echo [X] Python 3.11 or newer is required. Found:
  python --version
  goto :fail
)

if not exist ".venv\Scripts\python.exe" (
  echo [1/4] Creating virtual environment...
  python -m venv .venv || goto :fail
)

echo [2/4] Installing Python packages ^(a few minutes^)...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo [X] Package install failed. Behind an office proxy? See OFFICE-SETUP.md, section "Proxy".
  goto :fail
)

echo [3/4] Installing Chromium for test runs...
".venv\Scripts\python.exe" -m playwright install chromium
if errorlevel 1 (
  echo [!] Chromium download was blocked. No problem: set BROWSER_CHANNEL=msedge in .env
  echo     to use the Microsoft Edge already installed on this PC.
)

echo [4/4] Downloading the Copilot runtime...
".venv\Scripts\python.exe" -m copilot download-runtime --in-process
if errorlevel 1 echo [!] Copilot runtime download blocked; it will retry on first use. See OFFICE-SETUP.md.

if not exist ".env" (
  copy ".env.example" ".env" >nul
  echo Created .env - open it and set COPILOT_GITHUB_TOKEN ^(see OFFICE-SETUP.md^).
)

echo.
echo === Setup finished. Next: edit .env, then double-click run.bat ===
pause
exit /b 0

:fail
echo.
echo Setup did not finish. See OFFICE-SETUP.md for help.
pause
exit /b 1
