@echo off
chcp 65001 >nul
title Trocar senha
cd /d "%~dp0"
py programa_enfermaria.py --trocar-senha
echo.
pause
