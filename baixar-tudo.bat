@echo off
chcp 65001 >nul
title Boletins e exames
cd /d "%~dp0"
py programa_enfermaria.py 
echo.
pause
