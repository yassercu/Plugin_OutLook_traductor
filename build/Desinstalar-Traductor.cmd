@echo off
title Traductor Outlook - Desinstalar
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Uninstall-Traductor.ps1"
echo.
pause
