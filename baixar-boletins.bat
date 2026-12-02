@echo off
chcp 65001 >nul
title Boletins SISREG
cd /d "%~dp0"
py programa_enfermaria.py --so-boletins
echo.
pause
