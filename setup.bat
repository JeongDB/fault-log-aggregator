@echo off
rem First-time setup on a new PC: create .venv, install packages, make templates and test data.
cd /d "%~dp0"
echo ============================================================
echo  First-time setup. This takes 1-3 minutes (internet needed).
echo ============================================================
set "PY="
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)" >nul 2>&1
if not errorlevel 1 set "PY=python"
if defined PY goto have_python
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)" >nul 2>&1
if not errorlevel 1 set "PY=py -3"
if defined PY goto have_python
echo.
echo [FAILED] Python 3.11 or newer was not found.
echo   1. Install Python from https://www.python.org/downloads/
echo   2. In the installer, CHECK "Add python.exe to PATH".
echo   3. Run setup.bat again.
goto fail
:have_python
echo [1/4] Python found: %PY%
if exist ".venv\Scripts\python.exe" goto have_venv
echo [2/4] Creating virtual environment .venv ...
%PY% -m venv .venv
if errorlevel 1 goto fail
goto install
:have_venv
echo [2/4] Virtual environment .venv already exists.
:install
echo [3/4] Installing packages (pandas, openpyxl, python-pptx) ...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul 2>&1
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto fail
echo [4/4] Making log templates and test data ...
".venv\Scripts\python.exe" make_templates.py
if errorlevel 1 goto fail
".venv\Scripts\python.exe" make_test_data.py --if-missing
if errorlevel 1 goto fail
echo.
echo ===== SETUP OK : now double-click run_daily.bat =====
echo.
if /i not "%~1"=="auto" pause
exit /b 0
:fail
echo.
echo ===== SETUP FAILED : read the message above =====
echo.
if /i not "%~1"=="auto" pause
exit /b 1
