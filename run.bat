@echo off
:: Dev run — keeps the console visible (prints to run.log on exit).
:: For a background/tray-only start without a console, use run_bg.bat.
cd /d "%~dp0"
"C:\Python311-32\python.exe" rpa_iqc.py %* > run.log 2>&1
set RC=%ERRORLEVEL%
type run.log
echo.
echo ===== exit code: %RC% =====
pause
