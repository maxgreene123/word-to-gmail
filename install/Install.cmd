@echo off
rem Installs Word to Gmail. Double-click this file. What it does is described at the top of install.ps1.
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
echo.
pause
