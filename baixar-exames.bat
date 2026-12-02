@echo off
chcp 65001 >nul
title Exames de laboratorio
cd /d "%~dp0"
py programa_enfermaria.py --so-exames
echo.
pause
