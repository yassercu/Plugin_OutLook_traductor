@echo off
REM Compila el add-in sin necesidad de Visual Studio.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1"
if errorlevel 1 (
  echo.
  echo *** La compilacion fallo. ***
  pause
  exit /b 1
)
echo.
echo Listo. Siguiente paso: install-peruser.ps1  ^(o install-allusers.ps1 como Administrador^)
pause
