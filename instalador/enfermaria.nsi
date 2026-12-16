; Instalador do Programa Enfermaria (gerar com: makensis -DVERSAO=aaaa.mm.dd enfermaria.nsi)
Unicode true
!include "MUI2.nsh"

!ifndef VERSAO
  !define VERSAO "0"
!endif
!define NOME "Programa Enfermaria"
!define CHAVE_DESINSTALAR "Software\Microsoft\Windows\CurrentVersion\Uninstall\ProgramaEnfermaria"

Name "${NOME}"
OutFile "Instalar-Programa-Enfermaria.exe"
InstallDir "$LOCALAPPDATA\Programa Enfermaria"
RequestExecutionLevel user
SetCompressor /SOLID lzma
BrandingText "${NOME} ${VERSAO}"
VIProductVersion "1.0.0.0"
VIAddVersionKey "ProductName" "${NOME}"
VIAddVersionKey "FileDescription" "Instalador do ${NOME}"
VIAddVersionKey "ProductVersion" "${VERSAO}"
VIAddVersionKey "FileVersion" "${VERSAO}"
VIAddVersionKey "LegalCopyright" "Uso conforme TERMO-DE-USO"

!define MUI_ICON "enfermaria.ico"
!define MUI_UNICON "enfermaria.ico"
!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TITLE "Instalar o ${NOME}"
!define MUI_WELCOMEPAGE_TEXT "Este instalador coloca no computador o programa que baixa os boletins do SISREG e os laudos de laboratório e de imagem dos pacientes pendentes.$\r$\n$\r$\nEle instala o Python e um navegador próprio, se faltarem (uns 200 MB). Precisa de internet e leva de 5 a 10 minutos.$\r$\n$\r$\nUma janela preta vai mostrar o andamento: não feche essa janela.$\r$\n$\r$\nClique em Instalar para começar."
!define MUI_FINISHPAGE_TITLE "Pronto!"
!define MUI_FINISHPAGE_TEXT "O atalho Enfermaria UPA está na área de trabalho.$\r$\n$\r$\nNa primeira vez, o programa mostra o termo de uso e depois pede o seu usuário e a sua senha de cada sistema."
!define MUI_FINISHPAGE_RUN
!define MUI_FINISHPAGE_RUN_TEXT "Abrir o programa agora"
!define MUI_FINISHPAGE_RUN_FUNCTION AbrirPrograma

!define MUI_PAGE_CUSTOMFUNCTION_SHOW MudarBotao
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "PortugueseBR"

Function MudarBotao
  GetDlgItem $0 $HWNDPARENT 1
  SendMessage $0 ${WM_SETTEXT} 0 "STR:&Instalar"
FunctionEnd

Function AbrirPrograma
  ; o atalho já aponta para o Python certo (o PATH deste instalador ainda é o antigo)
  ExecShell "" "$DESKTOP\Enfermaria UPA.lnk"
FunctionEnd

Section "Programa"
  SetOutPath "$INSTDIR"
  File "..\programa_enfermaria.py"
  File "..\app_enfermaria.py"
  File "..\atualizador.py"
  File "..\LEIA-ME.md"
  File "..\TERMO-DE-USO.md"
  File "..\baixar-tudo.bat"
  File "..\baixar-boletins.bat"
  File "..\baixar-exames.bat"
  File "..\trocar-senha.bat"
  File "..\Abrir Programa Enfermaria.bat"
  File "instalar.ps1"
  File "enfermaria.ico"

  DetailPrint "Instalando Python, bibliotecas e navegador (veja a janela preta)..."
  ExecWait '"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "$INSTDIR\instalar.ps1"' $0
  StrCmp $0 "0" ok
    MessageBox MB_ICONEXCLAMATION "A instalação não terminou (veja a janela preta ou o arquivo instalacao.log em $INSTDIR).$\r$\nConfira a internet e rode o instalador de novo."
    Abort
  ok:

  WriteUninstaller "$INSTDIR\Desinstalar.exe"
  WriteRegStr HKCU "${CHAVE_DESINSTALAR}" "DisplayName" "${NOME}"
  WriteRegStr HKCU "${CHAVE_DESINSTALAR}" "DisplayVersion" "${VERSAO}"
  WriteRegStr HKCU "${CHAVE_DESINSTALAR}" "DisplayIcon" "$INSTDIR\enfermaria.ico"
  WriteRegStr HKCU "${CHAVE_DESINSTALAR}" "UninstallString" '"$INSTDIR\Desinstalar.exe"'
  WriteRegStr HKCU "${CHAVE_DESINSTALAR}" "InstallLocation" "$INSTDIR"
  WriteRegDWORD HKCU "${CHAVE_DESINSTALAR}" "NoModify" 1
  WriteRegDWORD HKCU "${CHAVE_DESINSTALAR}" "NoRepair" 1
SectionEnd

Section "Uninstall"
  ; desliga a rodada do meio-dia
  nsExec::Exec 'schtasks /Delete /TN "Enfermaria UPA meio-dia" /F'
  Delete "$DESKTOP\Enfermaria UPA.lnk"
  Delete "$SMPROGRAMS\Enfermaria UPA.lnk"
  ; só a pasta do programa; as pastas dos pacientes e as senhas guardadas não são tocadas aqui
  RMDir /r "$INSTDIR"
  DeleteRegKey HKCU "${CHAVE_DESINSTALAR}"
  MessageBox MB_ICONINFORMATION "Programa removido.$\r$\n$\r$\nA pasta Pacientes UPA (com os PDFs) não foi apagada: apague você mesmo se não precisar mais."
SectionEnd
