@echo off
chcp 65001 >nul
title Instalar - Programa Enfermaria
echo === Instalando o Programa Enfermaria ===
echo.
where py >nul 2>nul
if errorlevel 1 (
  echo Python nao encontrado. Instalando pelo winget...
  winget install -e --id Python.Python.3.12 --accept-source-agreements --accept-package-agreements
  echo.
  echo Python instalado. FECHE esta janela e de dois cliques em instalar.bat de novo.
  pause
  exit /b
)
py -m pip install --upgrade pip
py -m pip install --upgrade playwright keyring send2trash pypdf
py -m playwright install chromium
echo.
echo Criando o atalho "Enfermaria UPA" na area de trabalho...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$p=(Get-Command pyw -ErrorAction SilentlyContinue).Source; $d=[Environment]::GetFolderPath('Desktop'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'Enfermaria UPA.lnk')); if($p){$s.TargetPath=$p; $s.Arguments=[char]34+'%~dp0app_enfermaria.py'+[char]34}else{$s.TargetPath='%~dp0Abrir Programa Enfermaria.bat'; $s.WindowStyle=7}; $s.WorkingDirectory='%~dp0'; $s.Description='Boletins SISREG e exames dos pacientes pendentes'; $s.Save()"
echo.
echo Criando a execucao automatica de todo dia as 12:00...
py "%~dp0app_enfermaria.py" --agendar
echo (para desligar, desmarque "Rodar sozinho todo dia" na janela do programa)
echo.
echo === Pronto! Abra pelo atalho "Enfermaria UPA" na area de trabalho ===
pause
