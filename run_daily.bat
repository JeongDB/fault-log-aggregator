@echo off
rem Daily refresh: work logs -> fault reports (Excel) -> PPT report
rem Double-click: window stays open at the end. Task Scheduler passes "auto" (no pause).
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" goto ready
echo [FAILED] .venv not found. Double-click setup.bat first.
cmd /c exit 1
goto done
:ready
echo ============================================================
echo  Fault log update started. Please wait about 20-30 seconds.
echo  Do NOT close this window until FINISHED / FAILED appears.
echo ============================================================
".venv\Scripts\python.exe" update_reports.py
if errorlevel 1 goto done
".venv\Scripts\python.exe" report_ppt.py
:done
set RC=%errorlevel%
if /i "%~1"=="auto" exit /b %RC%
echo.
if "%RC%"=="0" (echo ===== FINISHED OK : Excel + PPT updated =====) else (echo ===== FAILED : error code %RC% - read the message above =====)
echo.
pause
exit /b %RC%
