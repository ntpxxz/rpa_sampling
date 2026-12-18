@echo off
:: Background launch — no console, tray icon only.
:: Logs go to run.log; right-click the tray icon → Open Log File.
cd /d "%~dp0"
start "" "C:\Python311-32\pythonw.exe" rpa_iqc.py %*
