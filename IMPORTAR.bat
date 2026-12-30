@echo off
title Importar medicoes
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0programa\Importar-Medicoes.ps1"
echo.
pause
