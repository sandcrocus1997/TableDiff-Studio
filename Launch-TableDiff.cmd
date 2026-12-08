@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Launch-TableDiff.ps1" %*
exit /b %errorlevel%
