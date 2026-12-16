# -*- coding: utf-8 -*-
"""
Atualização do programa da enfermaria sem baixar e reinstalar tudo.

As versões novas ficam num repositório do GitHub (só código, nenhum dado de paciente).
Repositório público: funciona sem chave nenhuma. Repositório privado: precisa de uma chave
só de leitura, guardada no cofre de senhas do Windows. O programa lê o "versao.json" de lá
e, se houver versão nova, baixa os arquivos, confere cada um pelo código de verificação
(sha256) e troca.

Também dá para atualizar com um "atualizacao-*.zip" baixado (botão "Atualizar com arquivo").

Antes de trocar, guarda a versão atual em "_versao_anterior". Só troca os arquivos do
próprio programa (.py, .bat, LEIA-ME.md). Nunca mexe nas pastas dos pacientes nem nas senhas.
"""

import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path

PASTA_PROGRAMA = Path(__file__).resolve().parent
ARQ_CONFIG = PASTA_PROGRAMA / "atualizacao.json"     # {"repo": "dono/nome", "ramo": "main"}
API = os.environ.get("ENFERMARIA_API", "https://api.github.com")
RAW = os.environ.get("ENFERMARIA_RAW", "https://raw.githubusercontent.com")   # repositório público, sem chave
SERVICO_CHAVE = "enfermaria-github"                  # nome no Gerenciador de Credenciais
TEMPO_REDE = 15
REPO_PADRAO = {"repo": "Mathsellas/programa-enfermaria", "ramo": "main"}   # sem atualizacao.json
PERMITIDOS = re.compile(r"^[\w\- ]+\.(py|bat|md)$", re.I)
OBRIGATORIO = "programa_enfermaria.py"
BIBLIOTECAS = ["playwright", "keyring", "send2trash", "pypdf"]   # só instala as que faltarem


class ErroAtualizacao(Exception):
    pass


class SemConexao(ErroAtualizacao):
    """Sem internet (ou GitHub fora do ar): vale tentar de novo daqui a pouco."""


# ---------------------------------------------------------------- versão
def versao_de(texto):
    m = re.search(r'^VERSAO\s*=\s*"([\d.]+)"', texto, re.M)
    return m.group(1) if m else "0"


def versao_atual():
    try:
        return versao_de((PASTA_PROGRAMA / OBRIGATORIO).read_text(encoding="utf-8"))
    except OSError:
        return "0"


def como_numeros(versao):
    return tuple(int(x) for x in re.findall(r"\d+", str(versao)))


def mais_nova(versao):
    return como_numeros(versao) > como_numeros(versao_atual())


# ---------------------------------------------------------------- configuração
def ler_config():
    try:
        dados = json.loads(ARQ_CONFIG.read_text(encoding="utf-8"))
    except FileNotFoundError:
        dados = REPO_PADRAO   # quem recebeu o programa já busca as versões no repositório oficial
    except Exception:
        return None
    repo = str(dados.get("repo", "")).strip().strip("/")
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repo):
        return None
    return {"repo": repo, "ramo": str(dados.get("ramo") or "main")}


def ler_chave():
    try:
        import keyring
        return keyring.get_password(SERVICO_CHAVE, "chave")
    except Exception:
        return None


def configurado():
    return bool(ler_config())   # a chave só é necessária se o repositório for privado


def configurar(repo, chave, ramo="main"):
    """Guarda o repositório (arquivo, não é segredo) e a chave (cofre do Windows)."""
    repo = repo.strip().strip("/")
    m = re.search(r"github\.com/([\w.-]+/[\w.-]+?)(?:\.git)?/?$", repo)
    if m:
        repo = m.group(1)
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repo):
        raise ErroAtualizacao("o repositório deve ser no formato dono/nome, por exemplo matheus/programa-enfermaria")
    chave = chave.strip()
    if not chave:
        raise ErroAtualizacao("falta a chave")
    import keyring
    keyring.set_password(SERVICO_CHAVE, "chave", chave)
    ARQ_CONFIG.write_text(json.dumps({"repo": repo, "ramo": ramo}, indent=1), encoding="utf-8")


# ---------------------------------------------------------------- GitHub
def _baixar_arquivo(nome):
    """Conteúdo de um arquivo do repositório privado (API de conteúdo do GitHub)."""
    cfg, chave = ler_config(), ler_chave()
    if not cfg:
        raise ErroAtualizacao("atualização não configurada (repositório)")
    if chave:
        url = (f"{API}/repos/{cfg['repo']}/contents/{urllib.parse.quote(nome)}"
               f"?ref={urllib.parse.quote(cfg['ramo'])}")
    else:  # público: endereço direto do arquivo, sem o limite de consultas da API
        url = f"{RAW}/{cfg['repo']}/{urllib.parse.quote(cfg['ramo'])}/{urllib.parse.quote(nome)}"
    cabecalho = {
        "Accept": "application/vnd.github.raw",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "programa-enfermaria",
    }
    if chave:
        cabecalho["Authorization"] = f"Bearer {chave}"
    pedido = urllib.request.Request(url, headers=cabecalho)
    try:
        with urllib.request.urlopen(pedido, timeout=TEMPO_REDE) as r:
            return r.read()
    except urllib.error.HTTPError as e:
        if e.code in (403, 429) and not chave:
            raise SemConexao("o GitHub limitou as consultas agora; tento de novo mais tarde")
        if e.code in (401, 403):
            raise ErroAtualizacao("o GitHub recusou a chave (venceu ou foi apagada?). "
                                  "Crie outra e coloque em Atualizar programa > Configurar GitHub.")
        if e.code == 404 and not chave:
            raise ErroAtualizacao("o repositório de atualização não está aberto ao público. "
                                  "Peça a quem te passou o programa o arquivo .zip da versão nova "
                                  "(Atualizar programa > Usar arquivo .zip)")
        if e.code == 404:
            raise ErroAtualizacao(f"não achei {nome} no repositório (nome do repositório certo? "
                                  "a chave tem acesso a ele?)")
        if e.code >= 500:
            raise SemConexao(f"o GitHub está fora do ar agora (erro {e.code})")
        raise ErroAtualizacao(f"o GitHub respondeu com erro {e.code}")
    except (urllib.error.URLError, OSError) as e:
        raise SemConexao(f"sem conexão com o GitHub ({getattr(e, 'reason', e)})")


def procurar():
    """Devolve o manifesto ({'versao', 'arquivos': {nome: sha256}, 'novidades', 'pip'})
    se houver versão nova, ou None se já está na última. Levanta ErroAtualizacao."""
    try:
        manifesto = json.loads(_baixar_arquivo("versao.json").decode("utf-8-sig"))
    except ValueError:
        raise ErroAtualizacao("o versao.json do repositório está com defeito")
    if not isinstance(manifesto, dict) or not isinstance(manifesto.get("arquivos"), dict):
        raise ErroAtualizacao("o versao.json do repositório está com defeito")
    return manifesto if mais_nova(manifesto.get("versao", "0")) else None


def baixar_e_aplicar(manifesto):
    """Baixa cada arquivo do manifesto, confere o sha256 e aplica. Devolve a versão."""
    novos = {}
    for nome, esperado in manifesto["arquivos"].items():
        if not PERMITIDOS.match(nome):
            continue
        dados = _baixar_arquivo(nome)
        if hashlib.sha256(dados).hexdigest() != str(esperado).lower():
            raise ErroAtualizacao(f"{nome} veio diferente do esperado (download incompleto?). "
                                  "Nada foi trocado. Tente de novo mais tarde.")
        novos[nome] = dados
    return aplicar(novos, pip=manifesto.get("pip") or [])


# ---------------------------------------------------------------- por arquivo
def aplicar_arquivo(caminho):
    """Atualiza a partir de um atualizacao-*.zip (ou do zip completo do programa)."""
    try:
        pacote = zipfile.ZipFile(io.BytesIO(Path(caminho).read_bytes()))
    except (zipfile.BadZipFile, OSError):
        raise ErroAtualizacao("esse arquivo não é um pacote de atualização (zip) válido")
    novos, profundidade, pip = {}, {}, list(BIBLIOTECAS)
    for info in pacote.infolist():
        partes = [x for x in info.filename.replace("\\", "/").split("/") if x]
        if info.is_dir() or not partes or any(x.startswith("_versao_anterior") or x == ".." for x in partes):
            continue  # nunca a cópia de segurança de uma versão antiga
        nome = partes[-1]
        if nome == "versao.json":
            try:
                pip += [str(x) for x in json.loads(pacote.read(info).decode("utf-8-sig")).get("pip") or []]
            except Exception:
                pass
            continue
        if not PERMITIDOS.match(nome):
            continue
        # o mesmo arquivo em duas pastas do zip: fica o que está mais perto da raiz
        if nome in novos and profundidade[nome] <= len(partes):
            continue
        novos[nome], profundidade[nome] = pacote.read(info), len(partes)
    return aplicar(novos, pip=sorted(set(pip)))


# ---------------------------------------------------------------- troca
def aplicar(novos, pip=()):
    """Troca os arquivos do programa. Devolve a versão instalada."""
    if OBRIGATORIO not in novos:
        raise ErroAtualizacao("o pacote não tem o programa da enfermaria dentro")
    for nome, conteudo in novos.items():
        if nome.endswith(".py"):
            try:
                compile(conteudo, nome, "exec")
            except SyntaxError:
                raise ErroAtualizacao(f"{nome} do pacote está com defeito; nada foi trocado")
    versao = versao_de(novos[OBRIGATORIO].decode("utf-8", errors="replace"))

    anterior = PASTA_PROGRAMA / "_versao_anterior"
    shutil.rmtree(anterior, ignore_errors=True)
    anterior.mkdir()
    for nome in novos:
        if (PASTA_PROGRAMA / nome).exists():
            shutil.copy2(PASTA_PROGRAMA / nome, anterior / nome)

    trocados = []
    try:
        for nome, conteudo in novos.items():
            tmp = PASTA_PROGRAMA / f"~{nome}.novo"
            tmp.write_bytes(conteudo)
            os.replace(tmp, PASTA_PROGRAMA / nome)  # nunca fica arquivo pela metade
            trocados.append(nome)
    except OSError as e:
        for nome in trocados:  # volta o que já tinha trocado
            if (anterior / nome).exists():
                shutil.copy2(anterior / nome, PASTA_PROGRAMA / nome)
        raise ErroAtualizacao(f"não consegui trocar os arquivos ({e}). Nada mudou.")
    finally:
        for tmp in PASTA_PROGRAMA.glob("~*.novo"):
            try:
                tmp.unlink()
            except OSError:
                pass
    if pip:
        instalar_bibliotecas(pip)
    return versao


def instalar_bibliotecas(nomes):
    """Instala bibliotecas que a versão nova precise (ex.: ["pypdf"])."""
    nomes = [n for n in nomes if re.fullmatch(r"[A-Za-z0-9_.\-\[\]=<>]+", str(n))]
    if not nomes:
        return
    exe = Path(sys.executable)
    console = exe.with_name("python.exe")  # o pip roda melhor pelo python.exe
    exe = console if console.exists() else exe
    # sem --upgrade: só instala o que falta (atualizar o playwright pediria baixar o navegador de novo)
    subprocess.run([str(exe), "-m", "pip", "install", *nomes], capture_output=True,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def reiniciar(argumentos=()):
    """Abre o programa de novo (já na versão nova) e fecha este."""
    subprocess.Popen([sys.executable, str(PASTA_PROGRAMA / "app_enfermaria.py"), *argumentos],
                     cwd=str(PASTA_PROGRAMA))
    os._exit(0)


# ---------------------------------------------------------------- para quem publica
def gerar_manifesto(pasta, arquivos, novidades="", pip=()):
    """Gera o versao.json com o sha256 de cada arquivo (usado ao publicar no repositório)."""
    pasta = Path(pasta)
    texto = (pasta / OBRIGATORIO).read_text(encoding="utf-8")
    manifesto = {"versao": versao_de(texto), "novidades": novidades, "pip": list(pip),
                 "arquivos": {a: hashlib.sha256((pasta / a).read_bytes()).hexdigest() for a in arquivos}}
    (pasta / "versao.json").write_text(json.dumps(manifesto, ensure_ascii=False, indent=1) + "\n",
                                       encoding="utf-8")
    return manifesto


if __name__ == "__main__":  # quem publica: python atualizador.py --manifesto "o que mudou"
    if "--manifesto" in sys.argv:
        k = sys.argv.index("--manifesto")
        notas = sys.argv[k + 1] if len(sys.argv) > k + 1 else ""
        arqs = sorted(p.name for p in PASTA_PROGRAMA.iterdir() if p.is_file() and PERMITIDOS.match(p.name))
        m = gerar_manifesto(PASTA_PROGRAMA, arqs, notas, BIBLIOTECAS)
        print(f"versao.json gerado: versão {m['versao']}, {len(m['arquivos'])} arquivos")
