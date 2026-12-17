@echo off
powershell.exe -NoProfile -File "%~dp0Quick.ps1"
if errorlevel 1 pause
