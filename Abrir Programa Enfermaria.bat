@echo off
cd /d "%~dp0"
where pyw >nul 2>nul
if errorlevel 1 (
  py "%~dp0app_enfermaria.py"
) else (
  start "" pyw "%~dp0app_enfermaria.py"
)
