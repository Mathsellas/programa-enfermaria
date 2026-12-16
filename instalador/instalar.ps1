# Instalação do Programa Enfermaria (chamada pelo Instalar-Programa-Enfermaria.exe).
# Instala o Python (se faltar), as bibliotecas, o navegador do Playwright, os atalhos e o horário automático.
# Não pede senha de administrador: tudo fica no usuário atual.
$ErrorActionPreference = 'Continue'   # avisos do pip não podem parar a instalação
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$Host.UI.RawUI.WindowTitle = 'Instalando o Programa Enfermaria'
$pasta = Split-Path -Parent $MyInvocation.MyCommand.Path
try { Start-Transcript -Path (Join-Path $pasta 'instalacao.log') -Force | Out-Null } catch {}

function Passo($texto) { Write-Host ''; Write-Host "==> $texto" -ForegroundColor Cyan }
function Falhou($texto) {
    Write-Host ''; Write-Host "ERRO: $texto" -ForegroundColor Red
    Write-Host 'Tire uma foto desta tela e mande para quem te passou o programa.'
    try { Stop-Transcript | Out-Null } catch {}
    Read-Host 'Aperte Enter para fechar'
    exit 1
}

function Achar-Python {
    # 1) o "py" do python.org (aceita 3.10 ou mais novo, com tkinter)
    try {
        $p = & py -3 -c "import sys, tkinter; print(sys.executable if sys.version_info >= (3, 10) else '')" 2>$null
        if ($LASTEXITCODE -eq 0 -and $p -and (Test-Path $p.Trim())) { return $p.Trim() }
    } catch {}
    # 2) lugares onde o instalador do python.org põe o Python de um usuário só
    foreach ($v in '313', '312', '311', '310') {
        foreach ($base in "$env:LOCALAPPDATA\Programs\Python\Python$v", "$env:ProgramFiles\Python$v") {
            $c = Join-Path $base 'python.exe'
            if (Test-Path $c) { return $c }
        }
    }
    return $null
}

Passo 'Procurando o Python'
$py = Achar-Python
if (-not $py) {
    Passo 'Baixando o Python 3.12 (uns 25 MB)'
    $instalador = Join-Path $env:TEMP 'python-instalador.exe'
    $baixou = $false
    foreach ($url in 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe',
                     'https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe') {
        try { Invoke-WebRequest -Uri $url -OutFile $instalador -UseBasicParsing -ErrorAction Stop; $baixou = $true; break } catch {}
    }
    if ($baixou) {
        Passo 'Instalando o Python (1 a 3 minutos)'
        $r = Start-Process -FilePath $instalador -Wait -PassThru -ArgumentList `
            '/quiet', 'InstallAllUsers=0', 'PrependPath=1', 'Include_launcher=1', 'InstallLauncherAllUsers=0', 'Include_test=0'
        Remove-Item $instalador -ErrorAction SilentlyContinue
    } elseif (Get-Command winget -ErrorAction SilentlyContinue) {
        Passo 'Instalando o Python pelo winget'
        & winget install -e --id Python.Python.3.12 --scope user --accept-source-agreements --accept-package-agreements
    }
    $py = Achar-Python
    if (-not $py) { Falhou 'não consegui instalar o Python. Confira a internet e rode o instalador de novo.' }
}
Write-Host "Python: $py"

Passo 'Instalando as bibliotecas do programa (alguns minutos)'
& $py -m pip install --upgrade --disable-pip-version-check --no-warn-script-location pip
& $py -m pip install --upgrade --disable-pip-version-check --no-warn-script-location playwright keyring send2trash pypdf
if ($LASTEXITCODE -ne 0) { Falhou 'não consegui instalar as bibliotecas (sem internet?).' }

Passo 'Baixando o navegador que o programa usa (uns 150 MB)'
& $py -m playwright install chromium
if ($LASTEXITCODE -ne 0) { Falhou 'não consegui baixar o navegador do programa (sem internet?).' }

Passo 'Criando os atalhos'
$janela = Join-Path (Split-Path -Parent $py) 'pythonw.exe'
if (-not (Test-Path $janela)) { $janela = $py }
$app = Join-Path $pasta 'app_enfermaria.py'
$icone = Join-Path $pasta 'enfermaria.ico'
$shell = New-Object -ComObject WScript.Shell
$menu = Join-Path ([Environment]::GetFolderPath('Programs')) 'Enfermaria UPA.lnk'
foreach ($lnk in (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Enfermaria UPA.lnk'), $menu) {
    $s = $shell.CreateShortcut($lnk)
    $s.TargetPath = $janela
    $s.Arguments = '"' + $app + '"'
    $s.WorkingDirectory = $pasta
    if (Test-Path $icone) { $s.IconLocation = $icone }
    $s.Description = 'Boletins SISREG e exames dos pacientes pendentes'
    $s.Save()
}

Passo 'Ligando a rodada automática de todo dia às 12:00'
& $py $app --agendar

Write-Host ''
Write-Host 'Pronto! Abra pelo atalho "Enfermaria UPA" na área de trabalho.' -ForegroundColor Green
try { Stop-Transcript | Out-Null } catch {}
exit 0
