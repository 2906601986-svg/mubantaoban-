@echo off
powershell.exe -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Program\portable_launcher.ps1"
exit /b %ERRORLEVEL%
