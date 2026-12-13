@echo off
title Traductor Outlook - Instalar
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Traductor.ps1"
echo.
pause
