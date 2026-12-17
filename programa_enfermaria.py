# -*- coding: utf-8 -*-
"""
Programa da enfermaria: boletins SISREG + exames do Labor Clínico em PDF.

Como usar (detalhes no LEIA-ME.md):
  1. Na planilha do censo, aba CENSO, aperte Ctrl+A e depois Ctrl+C.
  2. Dê dois cliques em "baixar-tudo.bat" (ou baixar-boletins.bat / baixar-exames.bat).

O programa:
  - lê o censo copiado (área de transferência) ou o arquivo lista.txt;
  - pega só STATUS = PENDENTE, ignora PSIQ e linhas sem número SISREG;
  - cria uma pasta por paciente em Documentos\\Pacientes UPA;
  - SISREG: salva o boletim atual como "NOME SOBRENOME SISREG.pdf"
    (DEVOLVIDO: uma vez por dia, como "NOME SOBRENOME DEVOLVIDO SISREG.pdf";
    quando o boletim volta a PENDENTE/REENVIADA, o devolvido é apagado);
  - Labor Clínico: acha os 3 pedidos mais recentes do paciente; os de até
    5 dias são baixados sozinhos, os mais antigos ficam numa lista no fim
    para você escolher se baixa;
  - pasta de paciente que fica mais de 3 dias fora da lista vai para a Lixeira.
  - lembra o que já baixou (boletim do dia, pedidos, imagens) e não baixa de novo;
  - monta o pacote da atualização diária (PDF único por paciente) para a CRUE;
  - pode rodar sozinho todo dia às 12:00 (app_enfermaria.py --automatico).

Nenhum dado sai deste computador além do acesso aos próprios sistemas.
"""

import base64
import csv
import difflib
import getpass
import io
import json
import os
import re
import shutil
import stat
import sys
import threading
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, time, timedelta
from pathlib import Path

# ---------------------------------------------------------------- CONFIGURAÇÃO
VERSAO = "2026.12.17.1"              # sobe a cada atualização publicada
SISREG_URL = os.environ.get("SISREG_URL", "https://sisregiii.saude.gov.br/")
LAB1_URL = os.environ.get("LAB1_URL", "https://www.laborclinicomt.uniexames.com.br/logins/login")
LAB2_URL = os.environ.get("LAB2_URL", "https://ligasistemas.com.br/labsorriso/")
TC1_URL = os.environ.get("TC1_URL", "https://icdm.asl.med.br:8081/web/")
IMG2_URL = os.environ.get("IMG2_URL", "https://pacs.clinicadis.com.br/login")
DIAS_IMAGENS = 7                  # tomografia/USG/RM: tudo da última semana
# configuração de cada usuário do Windows (não vai junto quando a pasta do programa é copiada)
ARQ_CONFIG_USUARIO = Path(os.environ.get("APPDATA") or Path.home()) / "Programa Enfermaria" / "config.json"
# fora de Documentos/Área de trabalho/Imagens: o backup de pastas do OneDrive não pega
PASTA_SEGURA = Path.home() / "Pacientes UPA"


def ler_config_usuario():
    try:
        dados = json.loads(ARQ_CONFIG_USUARIO.read_text(encoding="utf-8"))
        return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def _pasta_inicial():
    if os.environ.get("PACIENTES_PASTA"):
        return Path(os.environ["PACIENTES_PASTA"])
    escolhida = ler_config_usuario().get("pasta_pacientes")
    return Path(escolhida) if escolhida else Path.home() / "Documents" / "Pacientes UPA"


PASTA_BASE = _pasta_inicial()
TEMPO_LIMITE_MS = 45_000          # SISREG costuma ser lento
DIAS_AUTOMATICO = 5               # exame com até 5 dias: baixa sozinho
QUANTOS_EXAMES = 3                # últimos 3 pedidos
DIAS_FORA_PARA_APAGAR = 2         # pasta do paciente é apagada de vez depois de 2 dias fora do censo
DIAS_IMAGENS_DE_ERRO = 7          # imagens de tela em _erros são apagadas depois disso
HORAS_CENSO_SALVO = 36            # execução automática usa o último censo lido se for desta idade
HORAS_TRAVA = 3                   # trava de "já está rodando" vencida depois disso
PARTICULAS = {"DA", "DE", "DO", "DAS", "DOS", "E", "D"}
SERVICO_SISREG = "boletins-sisreg"   # nomes no Gerenciador de Credenciais do Windows
SERVICO_LAB1 = "labor-clinico"
SERVICO_LAB2 = "resultnet-labsorriso"
SERVICO_TC1 = "tzion-icdm"
SERVICO_IMG2 = "dis-animati"
# ----------------------------------------------------------------------------


def sem_acento(txt):
    txt = unicodedata.normalize("NFD", str(txt))
    return "".join(c for c in txt if unicodedata.category(c) != "Mn").upper().strip()


def ler_data(txt):
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(txt or ""))
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


# ============================================================ LISTA DO CENSO
def ler_area_transferencia():
    try:
        import tkinter
        raiz = tkinter.Tk()
        raiz.withdraw()
        texto = raiz.clipboard_get()
        raiz.destroy()
        return texto
    except Exception:
        return ""


def extrair_pacientes(texto):
    """Censo colado (TAB) -> [{'nome', 'sisreg', 'nasc'}]."""
    linhas = list(csv.reader(io.StringIO(texto), delimiter="\t"))
    cab_idx = None
    for i, linha in enumerate(linhas):
        cels = [sem_acento(c) for c in linha]
        if any(c == "PACIENTE" for c in cels) and any("REGULACAO" in c for c in cels):
            cab_idx = i
            break

    pacientes = []
    if cab_idx is None:
        # lista.txt: "NÚMERO NOME DO PACIENTE [dd/mm/aaaa]" por linha
        for linha in texto.splitlines():
            m = re.match(r"\s*(\d{6,})\s*[;,\t\- ]\s*([^\d;]+?)\s*[;,\t ]*(\d{1,2}/\d{1,2}/\d{4})?\s*$", linha)
            if m:
                pacientes.append({"nome": m.group(2).strip(), "sisreg": m.group(1),
                                  "nasc": ler_data(m.group(3))})
        return pacientes

    cab = [sem_acento(c) for c in linhas[cab_idx]]

    def col(pred):
        for j, c in enumerate(cab):
            if pred(c):
                return j
        return None

    c_nome = col(lambda c: c == "PACIENTE")
    c_sis = col(lambda c: "REGULACAO" in c)
    c_cli = col(lambda c: c.startswith("CLINICA"))
    c_st = col(lambda c: c == "STATUS")
    c_nasc = col(lambda c: "NASCIMENTO" in c)

    vistos = set()
    for linha in linhas[cab_idx + 1:]:
        def val(j):
            return linha[j].strip() if j is not None and j < len(linha) else ""
        nome, sis = val(c_nome), re.sub(r"\D", "", val(c_sis))
        clinica, status = sem_acento(val(c_cli)), sem_acento(val(c_st))
        if not nome or not sis or "PSIQ" in clinica or sis in vistos:
            continue
        if c_st is not None and status != "PENDENTE":
            continue
        vistos.add(sis)
        pacientes.append({"nome": nome, "sisreg": sis, "nasc": ler_data(val(c_nasc))})
    return pacientes


def limpar_nome(txt):
    return re.sub(r'[<>:"/\\|?*]', "", re.sub(r"\s+", " ", sem_acento(txt))).strip(" .")


def nome_curto(nome):
    partes = [p for p in re.split(r"\s+", sem_acento(nome)) if p]
    escolhidas = [partes[0]] if partes else ["PACIENTE"]
    for p in partes[1:]:
        if p not in PARTICULAS:
            escolhidas.append(p)
            break
    return limpar_nome(" ".join(escolhidas))


# ============================================================ PASTAS
# ============================================================ TERMO DE USO
ARQ_TERMO = Path(__file__).resolve().parent / "TERMO-DE-USO.md"
# o aceite é de cada usuário do Windows (fica na pasta dele, não na pasta do programa)
ARQ_ACEITE = ARQ_CONFIG_USUARIO.parent / "termo_aceito.json"


def texto_termo():
    try:
        return ARQ_TERMO.read_text(encoding="utf-8")
    except OSError:
        return ("# Termo de uso do Programa Enfermaria\n\nVersão 1\n\nO arquivo TERMO-DE-USO.md não foi "
                "encontrado na pasta do programa. Baixe o programa de novo antes de usar.")


def versao_termo(texto=None):
    m = re.search(r"Vers[ãa]o\s+(\d+)", texto or texto_termo())
    return m.group(1) if m else "1"


def termo_aceito():
    try:
        dados = json.loads(ARQ_ACEITE.read_text(encoding="utf-8"))
    except Exception:
        return False
    return str(dados.get("versao")) == versao_termo()


def guardar_aceite():
    ARQ_ACEITE.parent.mkdir(parents=True, exist_ok=True)
    ARQ_ACEITE.write_text(json.dumps({"versao": versao_termo(), "aceito_em": datetime.now().isoformat(
        timespec="seconds")}), encoding="utf-8")


def aceitar_termo_no_console():
    """Para os .bat: mostra o termo e pede o aceite digitado. Devolve True se aceitou."""
    print(texto_termo().replace("**", ""))
    print("\nPara usar o programa, digite ACEITO e aperte Enter (qualquer outra coisa fecha).")
    if input("> ").strip().upper() != "ACEITO":
        return False
    guardar_aceite()
    return True


# ============================================================ PASTA FORA DA NUVEM (LGPD)
NUVENS = (("onedrive", "OneDrive"), ("google drive", "Google Drive"), ("googledrive", "Google Drive"),
          ("meu drive", "Google Drive"), ("my drive", "Google Drive"), ("dropbox", "Dropbox"),
          ("icloud", "iCloud"), ("box sync", "Box"), ("mega", "MEGA"))


def _caminho_real(pasta):
    """Caminho de verdade (segue atalhos de pasta/junções), mesmo que a pasta ainda não exista."""
    pasta = Path(pasta).absolute()
    existente, resto = pasta, []
    while not existente.exists() and existente.parent != existente:
        resto.insert(0, existente.name)
        existente = existente.parent
    try:
        base = Path(os.path.realpath(existente))
    except OSError:
        base = existente
    return base.joinpath(*resto)


def nuvem_da_pasta(pasta):
    """Nome do serviço de nuvem (ou 'pasta de rede') que copia esta pasta para fora do
    computador, ou None se ela fica só aqui."""
    real = _caminho_real(pasta)
    for texto in (str(pasta), str(real)):
        if texto.startswith("\\\\") or texto.startswith("//"):
            return "pasta de rede"
    if os.name == "nt" and real.drive:
        try:
            import ctypes
            if ctypes.windll.kernel32.GetDriveTypeW(real.drive + "\\") == 4:  # unidade de rede mapeada
                return "pasta de rede"
        except Exception:
            pass
    for var in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        raiz = os.environ.get(var)
        if raiz:
            try:
                real.relative_to(_caminho_real(raiz))
                return "OneDrive"
            except ValueError:
                pass
    for parte in real.parts:
        baixa = sem_acento(parte).lower()
        for chave, nome in NUVENS:
            if chave == "mega":
                if baixa in ("mega", "megasync"):
                    return nome
            elif chave in baixa:
                return nome
    return None


def mudar_pasta_base(destino, mover=True):
    """Passa a usar outra pasta para os pacientes. mover=True copia tudo da pasta atual para
    lá e só depois apaga a antiga (se a cópia falhar, nada muda). Devolve a lista de itens
    que não deu para apagar da pasta antiga."""
    global PASTA_BASE
    destino = Path(destino).absolute()
    if nuvem_da_pasta(destino):
        raise RuntimeError(f"essa pasta também vai para a nuvem ({nuvem_da_pasta(destino)}); escolha outra")
    origem = PASTA_BASE.absolute()
    if _caminho_real(origem) == _caminho_real(destino):
        raise RuntimeError("é a mesma pasta de agora")
    for a, b in ((origem, destino), (destino, origem)):
        try:
            _caminho_real(b).relative_to(_caminho_real(a))
            raise RuntimeError("uma pasta não pode ficar dentro da outra; escolha outro lugar")
        except ValueError:
            pass
    sobrou = []
    with Trava():   # não muda no meio de uma execução (a do meio-dia, por exemplo)
        if mover and origem.exists():
            try:
                shutil.copytree(origem, destino, dirs_exist_ok=True,
                                ignore=shutil.ignore_patterns(ARQ_TRAVA, "~*.tmp"))
            except Exception as e:
                raise RuntimeError(f"não consegui copiar para a pasta nova ({e}). Nada foi mudado; "
                                   "feche os PDFs abertos e tente de novo")
        destino.mkdir(parents=True, exist_ok=True)
        cfg = ler_config_usuario()
        cfg["pasta_pacientes"] = str(destino)
        ARQ_CONFIG_USUARIO.parent.mkdir(parents=True, exist_ok=True)
        ARQ_CONFIG_USUARIO.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        if mover and origem.exists():
            def anotar(funcao, caminho, erro):
                if Path(caminho).name != ARQ_TRAVA:
                    sobrou.append(Path(caminho).name)
            shutil.rmtree(origem, onerror=anotar)
        else:
            try:
                (origem / ARQ_TRAVA).unlink()
            except OSError:
                pass
        PASTA_BASE = destino
    return sobrou


def substituir(pasta, padroes, novos, apagar_antigos=True):
    """Grava os arquivos novos ({nome: bytes}) no lugar das versões anteriores do MESMO
    exame (arquivos que batem com os padrões), para nunca ficar arquivo repetido.
    Grava primeiro num temporário: se algo falhar, o arquivo antigo continua lá."""
    pasta = Path(pasta)
    temps = {}
    for nome, dados in novos.items():
        tmp = pasta / f"~{nome}.tmp"
        tmp.write_bytes(dados)
        temps[nome] = tmp
    try:
        if apagar_antigos:
            for padrao in padroes:
                for velho in pasta.glob(padrao):
                    if velho.name in novos or velho.suffix.lower() != ".pdf":
                        continue
                    try:
                        velho.unlink()
                    except OSError:
                        raise RuntimeError(f"não consegui substituir {velho.name}: "
                                           "ele está aberto em outro programa? Feche e rode de novo")
        for nome, tmp in temps.items():
            try:
                os.replace(tmp, pasta / nome)
            except OSError:
                raise RuntimeError(f"não consegui substituir {nome}: "
                                   "ele está aberto em outro programa? Feche e rode de novo")
    finally:
        for tmp in temps.values():
            if tmp.exists():
                tmp.unlink()
    return [pasta / n for n in novos]


class Pastas:
    """Uma pasta por paciente + controle de quando foi visto no censo pela última vez."""

    def __init__(self, base):
        self.base = Path(base)
        self.base.mkdir(parents=True, exist_ok=True)
        self.arq = self.base / "_controle.json"
        try:
            self.dados = json.loads(self.arq.read_text(encoding="utf-8"))
        except Exception:
            self.dados = {}
        self.tinha_pacientes = bool(self.dados)  # na 1ª vez de todas, ninguém "entrou"

    def do_paciente(self, pac):
        sis = pac["sisreg"]
        nasc = pac["nasc"].isoformat() if pac.get("nasc") else ""
        if sis in self.dados:
            nome_pasta = self.dados[sis]["pasta"]
        else:
            nome_pasta = limpar_nome(pac["nome"])
            # outro paciente (outro SISREG, outra data de nascimento) com o mesmo nome:
            # cada um fica na sua pasta
            for s2, v in self.dados.items():
                if s2 != sis and v["pasta"] == nome_pasta and (not nasc or v.get("nasc") != nasc):
                    nome_pasta = f"{nome_pasta} {sis}"
                    break
        pasta = self.base / nome_pasta
        pasta.mkdir(parents=True, exist_ok=True)
        for tmp in pasta.glob("~*.tmp"):  # sobra de execução interrompida
            try:
                tmp.unlink()
            except OSError:
                pass
        if sis not in self.dados and self.tinha_pacientes:
            novidade(nome_curto(pac["nome"]), "entrou na lista de pendentes")
        reg = self.dados.get(sis, {})  # guarda o que já foi baixado (boletim do dia, exames)
        reg.update({"pasta": nome_pasta, "visto": date.today().isoformat(), "nasc": nasc})
        self.dados[sis] = reg
        self.salvar()
        return pasta

    def salvar(self):
        with TRAVA_DADOS:
            texto = json.dumps(self.dados, indent=1, ensure_ascii=False)
            tmp = self.arq.with_name("_controle.tmp")
            tmp.write_text(texto, encoding="utf-8")
            os.replace(tmp, self.arq)

    def limpar_antigas(self):
        """Apaga de vez as pastas de quem está há DIAS_FORA_PARA_APAGAR dias ou mais fora da lista."""
        hoje, removidas = date.today(), []

        def fora(v):
            try:
                return (hoje - date.fromisoformat(v["visto"])).days >= DIAS_FORA_PARA_APAGAR
            except Exception:
                return False

        em_uso = {v.get("pasta") for v in self.dados.values() if not fora(v)}
        for sis, v in list(self.dados.items()):
            if not fora(v):
                continue
            del self.dados[sis]
            nome = v.get("pasta") or ""
            pasta = self.base / nome
            # só pasta de paciente, direto dentro de Pacientes UPA (nunca _erros, nunca a própria base)
            if (not nome or nome in em_uso or re.search(r"[\\/:]|^\.|^_", nome)
                    or pasta.resolve().parent != self.base.resolve() or not pasta.is_dir()):
                continue
            try:
                apagar_de_vez(pasta)
                removidas.append(nome)
            except OSError as e:
                print(f"  Não consegui apagar a pasta {nome} (algum arquivo aberto?): {e}")
                self.dados[sis] = v  # tenta de novo na próxima vez
        self.salvar()
        return removidas


def apagar_de_vez(caminho):
    """Apaga a pasta e tudo dentro (sem passar pela Lixeira). Tira o "somente leitura" se precisar."""
    def forcar(funcao, alvo, *_):
        os.chmod(alvo, stat.S_IWRITE)
        funcao(alvo)
    if sys.version_info >= (3, 12):
        shutil.rmtree(caminho, onexc=forcar)
    else:
        shutil.rmtree(caminho, onerror=forcar)


def limpar_erros(pasta_erros, dias=DIAS_IMAGENS_DE_ERRO):
    """Apaga de vez as imagens de tela (e diagnósticos) de _erros com mais de `dias` dias."""
    if not pasta_erros.is_dir():
        return 0
    limite = datetime.now().timestamp() - dias * 86400
    apagados = 0
    for arq in pasta_erros.iterdir():
        try:
            if arq.is_file() and arq.stat().st_mtime < limite:
                arq.unlink()
                apagados += 1
        except OSError:
            pass
    return apagados


# ============================================================ O QUE MUDOU HOJE
ARQ_NOVIDADES = "_novidades.json"
_novidades = []                  # desta execução: (hora, paciente, texto)
_trava_novidades = threading.Lock()


def novidade(paciente, texto):
    with _trava_novidades:
        _novidades.append((datetime.now().strftime("%H:%M"), paciente, texto))


def novidades_do_dia():
    """Junta as novidades desta execução com as das execuções anteriores de hoje
    (guardadas só neste computador, em _novidades.json, que recomeça a cada dia)."""
    arq = PASTA_BASE / ARQ_NOVIDADES
    hoje = date.today().isoformat()
    try:
        dados = json.loads(arq.read_text(encoding="utf-8"))
        itens = [tuple(x) for x in dados.get("itens", [])] if dados.get("dia") == hoje else []
    except Exception:
        itens = []
    ja = {(quem, texto) for _, quem, texto in itens}
    novos = 0
    with _trava_novidades:
        for hora, quem, texto in _novidades:
            # a mesma novidade de novo (por exemplo, pedido rebaixado porque um laudo falhou) não repete
            if (quem, texto) not in ja:
                ja.add((quem, texto))
                itens.append((hora, quem, texto))
                novos += 1
        _novidades.clear()
    try:
        tmp = arq.with_suffix(".tmp")
        tmp.write_text(json.dumps({"dia": hoje, "itens": itens}, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, arq)
    except OSError:
        pass
    return itens, novos


# ============================================================ CREDENCIAIS
SISTEMAS = [
    (SERVICO_SISREG, "SISREG"),
    (SERVICO_LAB1, "Labor Clínico"),
    (SERVICO_LAB2, "Lab. Municipal (ResultNET)"),
    (SERVICO_TC1, "Tomografia ICDM (Tzion)"),
    (SERVICO_IMG2, "Imagem DIS (Animati)"),
]


def perguntar_no_console(sistema):
    usuario = input(f"Usuário do {sistema}: ").strip()
    senha = getpass.getpass(f"Senha do {sistema} (não aparece ao digitar): ")
    r = input("Guardar no Gerenciador de Credenciais do Windows para as próximas vezes? (s/n) ")
    return usuario, senha, r.strip().lower().startswith("s")


def obter_credenciais(servico, sistema, trocar=False, perguntar=None):
    """Devolve (usuario, senha), ou None se a pessoa cancelar (o sistema é pulado)."""
    try:
        import keyring
    except Exception:
        keyring = None
    if keyring and not trocar:
        usuario = keyring.get_password(servico, "usuario")
        senha = keyring.get_password(servico, usuario) if usuario else None
        if usuario and senha:
            return usuario, senha
    resposta = (perguntar or perguntar_no_console)(sistema)
    if not resposta or not resposta[0] or not resposta[1]:
        return None
    usuario, senha, guardar = resposta
    if keyring and guardar:
        keyring.set_password(servico, "usuario", usuario)
        keyring.set_password(servico, usuario, senha)
    return usuario, senha


# ============================================================ SISREG
class Sisreg:
    def __init__(self, page, usuario, senha):
        self.page = page
        self.usuario = usuario
        self.senha = senha

    def na_tela_de_login(self):
        return senhas_na_tela(self.page) > 0

    def login(self):
        p = self.page
        p.goto(SISREG_URL, wait_until="domcontentloaded")
        if not self.na_tela_de_login():
            return
        campo_usuario = p.locator(
            "input[name=usuario], input[type=text]:visible").first
        campo_usuario.fill(self.usuario)
        campo_senha(p).fill(self.senha)
        botao = p.locator(
            "input[type=submit], button[type=submit], input[value*=ntrar i], button:has-text('ntrar')")
        if botao.count():
            botao.first.click()
        else:
            campo_senha(p).press("Enter")
        p.wait_for_load_state("domcontentloaded")
        p.wait_for_timeout(1500)
        if self.na_tela_de_login():
            raise RuntimeError(
                "O SISREG não aceitou o login. Confira usuário e senha "
                "(se a senha mudou, use Trocar senha na janela).")

    JS_MENU = r"""(clicar) => {
        const norm = s => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                                   .replace(/\s+/g, ' ').trim().toUpperCase();
        const cands = [...document.querySelectorAll('a, li, span, div, td, button')]
            .filter(e => norm(e.textContent) === 'SOLICITACOES');
        for (const e of cands) {
            // sobe até achar o bloco do menu que tem o título "CONSULTA ..."
            let x = e.parentElement, titulo = null;
            for (let i = 0; i < 8 && x; i++, x = x.parentElement) {
                const t = norm(x.textContent);
                if (t.includes('CONSULTA ')) { titulo = t; break; }
            }
            if (!titulo || !titulo.includes('CONSULTA HOSP')) continue;
            if (titulo.includes('CONSULTA AMB') || titulo.includes('CONSULTA GERAL')) continue;
            const a = e.closest('a') || e.querySelector('a') || e;
            const href = a.getAttribute && a.getAttribute('href');
            if (href && !/^\s*(#|javascript:)/i.test(href)) return {href: a.href};
            if (clicar) { a.click(); return {clicado: true}; }
            return {achou: true};
        }
        return null;
    }"""

    def abrir_pesquisa(self):
        """CONSULTA HOSP > SOLICITAÇÕES, até aparecer o campo Código da Solicitação."""
        p = self.page
        if self.campo_codigo().count():
            return
        if self.na_tela_de_login():
            self.login()
        # 1) procura o item do menu direto no código da página (não depende do mouse)
        for frame in p.frames:
            try:
                r = frame.evaluate(self.JS_MENU, True)
            except Exception:
                r = None
            if r and r.get("href"):
                p.goto(r["href"], wait_until="domcontentloaded")
                break
            if r and r.get("clicado"):
                p.wait_for_load_state("domcontentloaded")
                break
        else:
            # 2) plano B: passa o mouse no menu e clica
            menu = p.get_by_text(re.compile(r"CONSULTA\s+HOSP", re.I)).first
            menu.hover(timeout=10_000)
            p.wait_for_timeout(500)
            p.get_by_text(re.compile(r"^\s*SOLICITA.{1,2}ES\s*$", re.I)).first.click(timeout=10_000)
            p.wait_for_load_state("domcontentloaded")
        for _ in range(int(TEMPO_LIMITE_MS / 500)):
            if self.campo_codigo().count():
                return
            p.wait_for_timeout(500)
        raise RuntimeError("não abriu a tela de pesquisa (CONSULTA HOSP > SOLICITAÇÕES)")

    def diagnostico(self, arquivo):
        """Grava só a estrutura da tela (endereços sem parâmetros e itens do menu).
        Não grava nomes, números nem links de resultados."""
        p = self.page
        sem_param = lambda u: (u or "").split("?")[0].split("#")[0]
        linhas = [f"url: {sem_param(p.url)}",
                  f"tela de login: {self.na_tela_de_login()}",
                  f"frames: {[sem_param(f.url) for f in p.frames]}"]
        for frame in p.frames:
            try:
                itens = frame.evaluate(r"""() => {
                    const menu = /^(CONSULTA|SOLICITA|CANCELAR|PRINCIPAL|PERFIL|CONTATO|SAIR|ACESSO|EXPORTADOR)/;
                    const norm = s => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                                                 .replace(/\s+/g, ' ').trim().toUpperCase();
                    return [...document.querySelectorAll('a, li, span')]
                        .map(e => norm(e.textContent))
                        .filter(t => t.length < 40 && menu.test(t) && !/\d/.test(t))
                        .filter((t, i, a) => a.indexOf(t) === i).slice(0, 40);
                }""")
            except Exception as e:
                itens = [f"erro: {type(e).__name__}"]
            linhas.append(f"--- itens de menu no frame {sem_param(frame.url)}")
            linhas += itens
        Path(arquivo).write_text("\n".join(linhas), encoding="utf-8")

    XPATH_CODIGO = ("xpath=//td[contains(normalize-space(.),'digo da Solicita')]"
                    "/following-sibling::td[1]//input")

    def area(self):
        """Frame onde está a tela de pesquisa (a página inteira, se não houver frames)."""
        for frame in self.page.frames:
            try:
                if frame.locator(self.XPATH_CODIGO).count():
                    return frame
            except Exception:
                pass
        return self.page.main_frame

    def campo_codigo(self):
        # input na mesma linha do rótulo "Código da Solicitação", em qualquer frame
        return self.area().locator(self.XPATH_CODIGO)

    JS_MARCAR_VELHAS = r"""() => document.querySelectorAll('tr').forEach(tr => {
        const temData = [...tr.children].some(td => td.tagName === 'TD'
            && /^\s*\d{2}\.\d{2}\.\d{4}\s*$/.test(td.innerText || ''));
        if (temData) tr.setAttribute('data-pwvelho', '1');
    })"""

    def pesquisar(self, sisreg):
        """Devolve (situacao, linha_resultado) ou (None, None) se não achou."""
        self.abrir_pesquisa()
        f = self.area()
        campo = f.locator(self.XPATH_CODIGO).first
        campo.wait_for(timeout=TEMPO_LIMITE_MS)
        campo.fill(sisreg)
        # marca as linhas da pesquisa anterior, para nunca ler o paciente errado
        f.evaluate(self.JS_MARCAR_VELHAS)
        # apaga o título "RESULTADOS DA PESQUISA" antigo: só conta quando ele reaparecer
        f.evaluate(r"""() => [...document.querySelectorAll('body *')]
            .filter(e => /RESULTADOS DA PESQUISA/i.test(e.innerText || '')
                         && ![...e.children].some(c => /RESULTADOS DA PESQUISA/i.test(c.innerText || '')))
            .forEach(e => { e.textContent = ''; })""")
        f.get_by_role("button", name=re.compile("PESQUISAR", re.I)).first.click()
        # espera sumirem as linhas antigas (página recarregou ou o resultado foi trocado)
        # e aparecer o bloco RESULTADOS DA PESQUISA
        fim = TEMPO_LIMITE_MS / 500
        pronto = False
        for _ in range(int(fim)):
            self.page.wait_for_timeout(500)
            try:
                f = self.area()
                pronto = f.evaluate(
                    "() => !document.querySelector('tr[data-pwvelho]') && "
                    "/RESULTADOS DA PESQUISA/i.test(document.body.innerText)")
            except Exception:
                pronto = False  # página trocando no meio da leitura
            if pronto:
                break
        if not pronto:
            raise RuntimeError("o SISREG não respondeu à pesquisa a tempo")
        self.page.wait_for_timeout(500)
        linhas = f.locator("tr:not([data-pwvelho])").filter(
            has=f.locator(":scope > td", has_text=re.compile(r"^\s*\d{2}\.\d{2}\.\d{4}\s*$")))
        if linhas.count() == 0:
            return None, None
        linha = linhas.first
        situacao = sem_acento(linha.locator(":scope > td").last.inner_text())
        return situacao, linha

    def salvar_boletim(self, linha, destino, sisreg=None):
        p = self.page
        alvo = linha.locator(":scope > td").nth(1)
        nova_aba = None
        try:
            with p.context.expect_page(timeout=8000) as info:
                alvo.click()
            nova_aba = info.value
        except Exception:
            nova_aba = None
        pagina = nova_aba or p
        pagina.wait_for_load_state("domcontentloaded")
        try:
            pagina.wait_for_load_state("networkidle", timeout=15_000)
        except Exception:
            pagina.wait_for_timeout(2000)  # página que nunca fica parada: segue mesmo assim
        if not nova_aba and any(fr.get_by_text(re.compile("RESULTADOS DA PESQUISA", re.I)).count()
                                for fr in p.frames):
            raise RuntimeError("o boletim não abriu ao clicar no resultado")
        texto = " ".join(fr.evaluate("() => document.body ? document.body.innerText : ''")
                         for fr in pagina.frames)
        confere = sisreg in re.sub(r"\D", " ", texto).split() if sisreg else True
        try:
            pagina.emulate_media(media="print")
            dados = pagina.pdf(format="A4", print_background=True,
                               margin={"top": "8mm", "bottom": "8mm", "left": "8mm", "right": "8mm"})
            # um só boletim por pasta: o novo substitui o anterior (mesmo que o nome mude)
            substituir(destino.parent, ["*SISREG*.pdf"], {destino.name: dados})
        finally:
            pagina.emulate_media(media="screen")
            if nova_aba:
                nova_aba.close()
            else:
                # volta para a pesquisa; se não der, a próxima pesquisa reabre pelo menu
                try:
                    p.go_back(wait_until="commit", timeout=15_000)
                    p.wait_for_timeout(1000)
                except Exception:
                    pass
        return confere


# ============================================================ LABOR CLÍNICO
JS_NORM = r"""const norm = s => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                                 .replace(/\s+/g, ' ').trim().toUpperCase();"""

JS_CARTOES = r"""() => {
    %s
    const ehCartao = t => /^\s*\d{8,}/.test(t) && /\d{2}\/\d{2}\/\d{4}/.test(t)
                          && /[A-Z]{3,}/.test(norm(t).replace(/[^A-Z ]/g, ' '));
    document.querySelectorAll('[data-pwcard]').forEach(e => e.removeAttribute('data-pwcard'));
    const cands = [...document.querySelectorAll('body *')].filter(e => ehCartao(e.innerText || ''));
    // cartão = o menor elemento que ainda tem número do pedido, data e nome
    const cartoes = cands.filter(e => !cands.some(f => f !== e && e.contains(f)));
    return cartoes.map((e, i) => {
        e.setAttribute('data-pwcard', String(i));
        const linhas = (e.innerText || '').split('\n').map(s => s.trim()).filter(Boolean);
        return {
            i,
            pedido: ((e.innerText || '').match(/\d{8,}/) || [''])[0],
            datas: (e.innerText || '').match(/\d{2}\/\d{2}\/\d{4}/g) || [],
            nomes: linhas.filter(l => /[A-Za-zÀ-ú]{2,}/.test(l) && !/\d/.test(l)).map(norm),
        };
    });
}""" % JS_NORM


# Na tela do pedido, abaixo dos laudos, cada exame pedido aparece como "Liberado" ou "Aguardando".
JS_SITUACAO_LABOR = r"""() => {
    const t = (document.body.innerText || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
    return [(t.match(/\bLIBERAD[OA]S?\b/g) || []).length, (t.match(/\bAGUARDANDO\b/g) || []).length];
}"""


# Estrutura da tela para diagnóstico: só nomes de elementos, classes, títulos e rótulos de
# botões/colunas, com números trocados por #. Não pega texto de paciente.
JS_ESTRUTURA = r"""(raiz) => {
    // Só sobrevivem palavras de uma lista de termos de tela (botões, colunas, ícones).
    // Qualquer outra palavra (por exemplo, um nome de paciente) vira "…".
    const VOCAB = new Set(('visualizacao visualizar visualiza impressao imprimir impressora print printer laudo laudos ' +
        'download baixar ver abrir fechar close detalhes detalhe pedido pedidos resultado resultados exame exames ' +
        'liberado liberados aguardando status situacao data nome paciente atendimento acoes acao opcoes menu ' +
        'filtrar pesquisar buscar voltar principal complementar nascimento convenio medico entrada coleta ' +
        'disponivel parciais parcial em analise andamento novo do da de e o a os as por para fa btn icon glyphicon ' +
        'modal dialog dropdown toggle tooltip table row col sm md lg xs show fade in active disabled primary ' +
        'secondary success info warning danger default link outline pdf file eye search download-alt ' +
        'mat icon button button-icon cursor pointer text center right left card cards num top item list badge ' +
        'label header body footer content container wrapper actions action html php aspx index login ' +
        'password text radio checkbox submit hidden email senha usuario user username').split(' '));
    const norm = w => w.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
    const filtra = s => (s || '').replace(/\s+/g, ' ').trim().split(/([\s\/|:,;()\[\]"'=]+)/)
        .map(w => /^[\s\/|:,;()\[\]"'=]*$/.test(w) ? w : (VOCAB.has(norm(w)) || /^[a-z]+(-[a-z]+)+$/.test(w) ? w : '…'))
        .join('').replace(/\d/g, '#').slice(0, 80);
    const caminho = s => { try { return new URL(s, location.href).pathname.replace(/[^\/]+/g, w => filtra(w)); }
                          catch (e) { return '…'; } };
    const attrs = ['title', 'data-original-title', 'data-bs-original-title', 'aria-label', 'mattooltip',
                   'class', 'href', 'role', 'type', 'target', 'name', 'placeholder'];
    const el = raiz || document.body;
    const sel = 'button, a, i, img, svg, mat-icon, [title], [data-original-title], [data-bs-original-title],' +
                ' [aria-label], [role=button], [onclick], th, label, iframe, embed, object, .modal, [class*=modal], input';
    const out = [];
    el.querySelectorAll(sel).forEach(e => {
        if (out.length >= 250) return;
        const a = attrs.filter(n => e.getAttribute(n)).map(n => {
            const v = e.getAttribute(n);
            return `${n}="${n === 'href' ? caminho(v) : filtra(v)}"`;
        });
        if (e.hasAttribute('onclick')) a.push('onclick');
        const tag = e.tagName.toLowerCase();
        const rotulo = ['th', 'label', 'button'].includes(tag) ? ` texto="${filtra(e.innerText)}"` : '';
        // escondido: sem lugar na tela, ou dentro de algo transparente (o valor dos campos nunca é lido)
        let transparente = false;
        for (let a = e; a && a.nodeType === 1; a = a.parentElement)
            if (parseFloat(getComputedStyle(a).opacity) < 0.1) { transparente = true; break; }
        const vis = (e.offsetParent === null && tag !== 'iframe') ? ' (escondido)'
                  : (transparente ? ' (transparente)' : '');
        out.push(`${tag} ${a.join(' ')}${rotulo}${vis}`);
    });
    return out;
}"""



# Campo de senha que uma pessoa vê de verdade: com tamanho, dentro da página (não jogado
# para cima/esquerda), sem display:none/visibility:hidden e sem nenhum "pai" transparente.
# (O Tzion deixa um campo de senha numa janela transparente na tela principal.)
JS_SENHAS_NA_TELA = r"""() => {
    let n = 0;
    document.querySelectorAll('input[type=password]').forEach(e => {
        e.removeAttribute('data-pwsenha');
        const r = e.getBoundingClientRect();
        if (r.width < 2 || r.height < 2 || r.bottom + scrollY <= 0 || r.right + scrollX <= 0) return;
        for (let a = e; a && a.nodeType === 1; a = a.parentElement) {
            const st = getComputedStyle(a);
            if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) < 0.1) return;
        }
        e.setAttribute('data-pwsenha', '1');
        n++;
    });
    return n;
}"""


JS_DA_PRA_VER = r"""(e) => {
    for (let a = e; a && a.nodeType === 1; a = a.parentElement) {
        const st = getComputedStyle(a);
        if (st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity) < 0.1) return false;
    }
    const r = e.getBoundingClientRect();
    return r.width > 1 && r.height > 1 && r.bottom + scrollY > 0 && r.right + scrollX > 0;
}"""


def senhas_na_tela(p):
    try:
        return p.evaluate(JS_SENHAS_NA_TELA)
    except Exception:
        return 0


def campo_senha(p):
    if senhas_na_tela(p):
        return p.locator("input[data-pwsenha]").first
    return p.locator("input[type=password]:visible").first


JS_PROXIMA_PAGINA = r"""() => {
    // botão "próxima página" de uma lista paginada (que não esteja desativado)
    const ok = e => e.offsetParent !== null && !e.disabled && !e.classList.contains('disabled')
        && !(e.parentElement && e.parentElement.classList.contains('disabled'))
        && e.getAttribute('aria-disabled') !== 'true';
    const cands = [...document.querySelectorAll('a, button, li, span[role=button]')].filter(e => {
        const t = (e.innerText || '').trim(), r = (e.getAttribute('aria-label') || e.title || '');
        // só dentro de um paginador (ou com rótulo de próxima página), nunca um "Próximo" de assistente
        const pag = e.closest('.pagination, .pager, .dataTables_paginate, mat-paginator, nav, ' +
                              '[class*=paginat], [class*=pager], [class*=paginac], [class*=pagina]');
        return (pag && (/^(pr[oó]xim[ao]|seguinte|next|›|»|>)$/i.test(t) || e.classList.contains('next')))
            || /pr[oó]xima p[aá]gina|next page/i.test(r);
    }).filter(ok);
    document.querySelectorAll('[data-pwprox]').forEach(e => e.removeAttribute('data-pwprox'));
    if (!cands.length) return false;
    const b = cands[0].matches('li') ? (cands[0].querySelector('a, button') || cands[0]) : cands[0];
    b.setAttribute('data-pwprox', '1');
    return true;
}"""


def proxima_pagina(p, assinatura):
    """Vai para a próxima página da lista, se houver. Devolve True se a lista mudou."""
    try:
        if not p.evaluate(JS_PROXIMA_PAGINA):
            return False
        antes = p.evaluate(assinatura)
        clicar_firme(p.locator("[data-pwprox]").first, tempo=5000)
        for _ in range(20):  # até 10 s para a lista mudar
            p.wait_for_timeout(500)
            if p.evaluate(assinatura) != antes:
                p.wait_for_timeout(500)
                return True
    except Exception:
        pass
    return False


def clicar_firme(alvo, tempo=10_000):
    """Clique normal; se algo estiver por cima ou o elemento não "parecer" clicável,
    tenta forçar e, por último, dispara o clique direto no elemento."""
    try:
        alvo.click(timeout=tempo)
        return
    except Exception:
        pass
    try:
        alvo.click(timeout=3000, force=True)
        return
    except Exception:
        pass
    alvo.dispatch_event("click", timeout=3000)


def diagnostico_tela(pasta_erros, nome, pagina, raiz=None, extra=""):
    """Grava em _erros/_diagnostico <nome>.txt a estrutura da tela (sem dados de paciente)."""
    if not pasta_erros:
        return
    try:
        pasta_erros.mkdir(parents=True, exist_ok=True)
        itens = pagina.evaluate(JS_ESTRUTURA, raiz.element_handle(timeout=3000) if raiz else None)
        url = pagina.evaluate(r"""() => location.pathname.replace(/\d/g, '#')
                                  .replace(/[A-Za-zÀ-ú]{2,}(?:%20|\+|\s)[A-Za-zÀ-ú]{2,}/g, '…')""")
        texto = f"versão {VERSAO}\nendereço: {url}\n{extra}\n\n" + "\n".join(itens)
        (pasta_erros / f"_diagnostico {nome}.txt").write_text(texto, encoding="utf-8")
    except Exception:
        pass


def parecido(a, b):
    return difflib.SequenceMatcher(None, sem_acento(a), sem_acento(b)).ratio()


class OutroPaciente(Exception):
    """O laudo aberto é de outra pessoa (data de nascimento diferente)."""


# Mensagem de lista vazia: marca as que já estão na tela, para só valer uma mensagem nova.
_RE_VAZIO = r"/nenhum (pedido|resultado|registro)|n[aã]o (foram )?encontrad/i"
JS_MARCAR_VAZIO = r"""() => {
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    while (w.nextNode()) if (%s.test(w.currentNode.nodeValue) && w.currentNode.parentElement)
        w.currentNode.parentElement.setAttribute('data-pwvazio', '1');
}""" % _RE_VAZIO
JS_VAZIO_NOVO = r"""() => {
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    while (w.nextNode()) {
        const pai = w.currentNode.parentElement;
        if (pai && !pai.hasAttribute('data-pwvazio') && pai.offsetParent !== null
            && %s.test(w.currentNode.nodeValue)) return true;
    }
    return false;
}""" % _RE_VAZIO


class LaborClinico:
    nome = "Labor Clínico"

    def __init__(self, ctx, usuario, senha):
        self.ctx = ctx
        self.page = ctx.new_page()
        self.usuario = usuario
        self.senha = senha
        self.termo_atual = None
        self.det = self.page          # página onde está aberto o pedido (pode ser outra aba)
        self.pasta_erros = None
        self.diag_feito = False

    # ---------------------------------------------------------------- login
    def na_tela_de_login(self):
        return senhas_na_tela(self.page) > 0

    def fechar_aviso(self, espera=6000):
        """Fecha o aviso da LGPD clicando em ACESSAR MEUS RESULTADOS."""
        botao = self.page.get_by_text(re.compile(r"ACESSAR MEUS RESULTADOS", re.I)).first
        try:
            botao.wait_for(state="visible", timeout=espera)
            botao.click()
            self.page.wait_for_timeout(800)
        except Exception:
            pass

    def login(self):
        p = self.page
        p.goto(LAB1_URL, wait_until="domcontentloaded")
        if not self.na_tela_de_login():
            self.fechar_aviso()
            return
        senha = campo_senha(p)
        usuario = p.locator(
            "xpath=(//input[@type='password'])[1]/preceding::input"
            "[not(@type='hidden') and not(@type='checkbox') and not(@type='radio')][1]")
        usuario.fill(self.usuario)
        senha.fill(self.senha)
        # Tipo de usuário = Convênio
        for sel in p.locator("select").all():
            opcoes = sel.locator("option").all_inner_texts()
            alvo = [o for o in opcoes if "CONVENIO" in sem_acento(o)]
            if alvo:
                sel.select_option(label=alvo[0])
                break
        botao = p.get_by_role("button", name=re.compile(r"^\s*Entrar\s*$", re.I))
        if botao.count():
            botao.first.click()
        else:
            p.locator("input[type=submit]").first.click()
        p.wait_for_load_state("domcontentloaded")
        p.wait_for_timeout(1500)
        if self.na_tela_de_login():
            raise RuntimeError("o Labor Clínico não aceitou o login (se a senha mudou, use Trocar senha na janela)")
        self.fechar_aviso()

    # ---------------------------------------------------------------- pesquisa
    def campo_termo(self):
        return self.page.locator("input[placeholder*='termo' i]")

    def abrir_resultados(self):
        p = self.page
        if self.campo_termo().count():
            return
        if self.na_tela_de_login():
            self.login()
        if not self.campo_termo().count():
            link = p.get_by_role("link", name=re.compile(r"^\s*Resultados\s*$", re.I))
            if link.count():
                link.first.click()
                p.wait_for_load_state("domcontentloaded")
            self.fechar_aviso()
        self.campo_termo().first.wait_for(timeout=TEMPO_LIMITE_MS)

    def filtrar(self, termo):
        p = self.page
        self.abrir_resultados()
        # "Filtrar por" = nome do paciente
        for sel in p.locator("select").all():
            opcoes = sel.locator("option").all_inner_texts()
            alvo = [o for o in opcoes if "PACIENTE" in sem_acento(o)]
            if alvo:
                sel.select_option(label=alvo[0])
                break
        self.fechar_aviso(espera=1500)
        self.campo_termo().first.fill(termo)
        assinatura = "() => (document.body.innerText.match(/\\d{8,}/g) || []).join(',')"
        antes = p.evaluate(assinatura)
        p.evaluate(JS_MARCAR_VAZIO)  # a mensagem de "nenhum pedido" que já estava na tela não vale
        p.evaluate("() => document.querySelectorAll('[data-pwcard]').forEach(e => e.removeAttribute('data-pwcard'))")
        p.get_by_role("button", name=re.compile(r"FILTRAR", re.I)).first.click()
        p.wait_for_load_state("domcontentloaded")
        try:
            p.wait_for_load_state("networkidle", timeout=15_000)
        except Exception:
            pass
        # termo diferente do anterior: espera a lista de pedidos mudar (até 10 s)
        if termo != self.termo_atual:
            for _ in range(20):
                try:
                    if p.evaluate(assinatura) != antes or p.evaluate(JS_VAZIO_NOVO):
                        break
                except Exception:
                    pass
                p.wait_for_timeout(500)
        p.wait_for_timeout(800)
        self.termo_atual = termo

    def cartoes(self):
        # o filtrar() já esperou a lista mudar; aqui só um respiro curto (lista vazia não espera 8 s)
        try:
            self.page.wait_for_function(
                r"() => /\d{8,}/.test(document.body.innerText) || (" + JS_VAZIO_NOVO + ")()",
                timeout=2500)
        except Exception:
            return []
        return self.page.evaluate(JS_CARTOES)

    def lista_cortada(self, quantos_cartoes):
        """True se a tela mostra só parte dos pedidos ("Exibindo 20 de 3363")."""
        texto = self.page.evaluate("() => document.body.innerText")
        m = re.search(r"Exibindo\s+(\d+)\s+de\s+(\d+)", texto, re.I)
        if m:
            return int(m.group(2)) > int(m.group(1))
        return quantos_cartoes >= 20

    def casar(self, pac, cartoes):
        achados = []
        for c in cartoes:
            datas = [ler_data(d) for d in c["datas"]]
            entrada = datas[0] if datas else None
            nasc = datas[1] if len(datas) > 1 else None
            semelhanca = max([parecido(n, pac["nome"]) for n in c["nomes"]] or [0])
            if pac.get("nasc") and nasc:
                ok = nasc == pac["nasc"] and semelhanca >= 0.6
            else:
                ok = semelhanca >= 0.85
            if ok and entrada:
                achados.append({"pedido": c["pedido"], "entrada": entrada})
        return achados

    def cartoes_do_paciente(self, pac):
        """Pedidos do paciente, do mais novo ao mais antigo.

        Filtra pelo primeiro nome (aguenta erro de digitação no resto). Se a lista
        vier cortada (nome comum, muitos pedidos), filtra de novo pelo nome completo."""
        partes = sem_acento(pac["nome"]).split()
        termos = [partes[0]] + ([" ".join(partes)] if len(partes) > 1 else [])
        por_pedido = {}
        assinatura = "() => (document.body.innerText.match(/\\d{8,}/g) || []).join(',')"
        for termo in termos:
            self.filtrar(termo)
            cartoes = self.cartoes()
            total = len(cartoes)
            for _ in range(15):  # lista em várias páginas: junta todas (os pedidos novos podem
                for a in self.casar(pac, cartoes):  # estar fora da primeira)
                    a["termo"] = termo
                    por_pedido.setdefault(a["pedido"], a)
                if not proxima_pagina(self.page, assinatura):
                    break
                cartoes = self.page.evaluate(JS_CARTOES)
                total += len(cartoes)
            if total and not self.lista_cortada(total):
                break
        return sorted(por_pedido.values(), key=lambda a: (a["entrada"], a["pedido"]), reverse=True)

    # ---------------------------------------------------------------- laudo
    def abrir_pedido(self, pedido, termo):
        p = self.page
        self.fechar_aviso(espera=1500)
        if not p.locator("[data-pwcard]").count() or self.termo_atual != termo:
            self.filtrar(termo)
        dados = self.cartoes()
        alvo = [c for c in dados if c["pedido"] == pedido]
        assinatura = "() => (document.body.innerText.match(/\\d{8,}/g) || []).join(',')"
        for _ in range(15):  # pode estar numa página seguinte da lista
            if alvo or not proxima_pagina(p, assinatura):
                break
            dados = p.evaluate(JS_CARTOES)
            alvo = [c for c in dados if c["pedido"] == pedido]
        if not alvo:
            raise RuntimeError("pedido não apareceu na lista")
        novas = []

        def nova_aba(pg):
            novas.append(pg)

        self.ctx.on("page", nova_aba)
        url_antes = p.url
        mudou = False
        forte = re.compile(r"DETALHES DO PEDIDO|Resultados dispon|Laudo\s+Principal", re.I)
        fraco = re.compile(r"\bLiberad|\bAguardando", re.I)  # também aparecem nos cartões da lista

        def abriu(pg):
            texto = pg.evaluate("() => document.body.innerText") or ""
            if forte.search(texto):
                return True
            return bool(fraco.search(texto)) and not pg.locator("[data-pwcard]").count() and \
                not (pg is p and p.url == url_antes)
        try:
            clicar_firme(p.locator(f"[data-pwcard='{alvo[0]['i']}']"))
            for _ in range(80):  # até 20 s
                p.wait_for_timeout(250)
                abertas = [pg for pg in novas if not pg.is_closed()]
                if abertas:  # o pedido abriu em outra aba
                    self.det = abertas[-1]
                    self.det.wait_for_load_state("domcontentloaded")
                    mudou = True
                    break
                if p.url != url_antes or not p.locator("[data-pwcard]").count():
                    self.det, mudou = p, True
                    if abriu(p):
                        break
        finally:
            self.ctx.remove_listener("page", nova_aba)
        try:
            if not mudou:
                raise RuntimeError("o clique no cartão não abriu nada")
            for _ in range(60):  # até 15 s
                if abriu(self.det):
                    break
                self.det.wait_for_timeout(250)
            else:
                raise RuntimeError("a tela do pedido não apareceu")
        except Exception:
            if not self.diag_feito:
                self.diag_feito = True
                cartao = None if mudou else p.locator(f"[data-pwcard='{alvo[0]['i']}']")
                diagnostico_tela(self.pasta_erros, "Labor Clinico pedido", self.det, raiz=cartao,
                                 extra=f"a tela mudou: {mudou}; abriu outra aba: {self.det is not p}; "
                                       f"mudou endereço: {p.url != url_antes}")
            if mudou:
                self.voltar_lista()
            raise RuntimeError("a tela do pedido não abriu (diagnóstico gravado em _erros)")

    def baixar_laudos(self, destino_base, pedido):
        """Na tela do pedido, baixa cada 'Laudo' e substitui as versões anteriores
        deste pedido. Devolve (salvos, quantos_falharam)."""
        p = self.det
        p.wait_for_timeout(800)
        laudos = p.get_by_text(re.compile(r"^\s*Laudo", re.I))
        novos, falhas = {}, 0
        for k in range(laudos.count()):
            nome = destino_base.name if k == 0 else f"{destino_base.stem} ({k + 1}).pdf"
            try:
                novos[nome] = self.capturar_pdf(laudos.nth(k))
            except Exception:
                falhas += 1
        if not novos:
            return [], falhas
        # só apaga versões antigas deste pedido se todos os laudos vieram desta vez
        salvos = substituir(destino_base.parent, [f"LAB * {pedido}.pdf", f"LAB * {pedido} (*).pdf"],
                            novos, apagar_antigos=(falhas == 0))
        return salvos, falhas

    def capturar_pdf(self, alvo):
        """Clica no laudo e pega o PDF, venha ele em aba nova, download ou na mesma aba."""
        p, ctx = self.det, self.ctx
        novas, downloads = [], []

        def ao_baixar(d):
            downloads.append(d)

        def nova_pagina(pg):
            novas.append(pg)
            pg.on("download", ao_baixar)

        ctx.on("page", nova_pagina)
        p.on("download", ao_baixar)
        url_antes = p.url
        try:
            alvo.click()
            url = None
            for _ in range(120):  # até 30 s
                p.wait_for_timeout(250)
                if downloads:
                    break
                for pg in novas:
                    if pg.url and pg.url != "about:blank":
                        url = pg.url
                if url:
                    break
                if p.url != url_antes and re.search(r"\.pdf|amazonaws", p.url, re.I):
                    url = p.url
                    break
            if downloads:
                caminho = downloads[0].path()
                dados = Path(caminho).read_bytes()
            elif url:
                resp = ctx.request.get(url, timeout=TEMPO_LIMITE_MS)
                dados = resp.body()
            else:
                raise RuntimeError("o laudo não abriu")
            if not dados.startswith(b"%PDF"):
                raise RuntimeError("o laudo não veio em PDF")
            return dados
        finally:
            ctx.remove_listener("page", nova_pagina)
            p.remove_listener("download", ao_baixar)
            for pg in novas:
                try:
                    pg.close()
                except Exception:
                    pass
            if p.url != url_antes:
                try:
                    p.go_back(wait_until="domcontentloaded")
                except Exception:
                    pass

    def voltar_lista(self):
        if self.det is not self.page:  # o pedido estava em outra aba: só fecha
            try:
                self.det.close()
            except Exception:
                pass
            self.det = self.page
            return
        p = self.page
        try:
            p.go_back(wait_until="domcontentloaded")
            p.wait_for_timeout(800)
        except Exception:
            pass

    def arquivo(self, ped):
        return f"LAB {ped['entrada']:%d-%m-%Y} {ped['pedido']}.pdf"

    def confirmar(self, pac, ped):
        return True  # os cartões já foram conferidos pela data de nascimento

    def candidatos(self, pac):
        peds = self.cartoes_do_paciente(pac)
        for ped in peds:
            ped["fonte"] = self
            # mesmo dia: o número do pedido maior é o mais novo
            ped["ordem"] = datetime.combine(ped["entrada"], time()) + timedelta(
                microseconds=int(ped["pedido"][-6:]) if ped["pedido"][-6:].isdigit() else 0)
        return peds

    def situacao(self):
        """Na tela do pedido: "COMPLETO n", "PARCIAL liberados/total" ou "" (não deu para ler)."""
        try:
            liberados, aguardando = self.det.evaluate(JS_SITUACAO_LABOR)
        except Exception:
            return "", 0
        if not liberados and not aguardando:
            return "", 0
        if not aguardando:
            return f"COMPLETO {liberados}", 0
        return f"PARCIAL {liberados}/{liberados + aguardando}", aguardando

    def baixar_pedido(self, pac, pasta, pedido):
        self.abrir_pedido(pedido["pedido"], pedido["termo"])
        try:
            situacao, _ = self.situacao()
            anterior = pedido.get("anterior", "")
            if situacao and situacao == anterior and (pasta / self.arquivo(pedido)).exists():
                pedido["sem_novidade"] = True  # nenhum exame novo liberado desde o último download
                return [], 0
            pedido["status"] = situacao
            return self.baixar_laudos(pasta / self.arquivo(pedido), pedido["pedido"])
        finally:
            self.voltar_lista()


# ============================================================ RESULTNET (LAB. MUNICIPAL)
JS_LINHAS_RESULTNET = r"""() => {
    const linhas = [];
    document.querySelectorAll('[data-pwrow]').forEach(e => e.removeAttribute('data-pwrow'));
    document.querySelectorAll('table tbody tr').forEach(tr => {
        const tds = [...tr.children].filter(c => c.tagName === 'TD');
        if (tds.length < 4 || tr.offsetParent === null) return;
        const textos = tds.map(td => (td.innerText || '').replace(/\s+/g, ' ').trim());
        const quando = textos.find(t => /^\d{2}\/\d{2}\/\d{4}/.test(t));
        const atend = textos.find(t => /^[A-Z]{1,5}-\d{4}-\d+$/.test(t));
        // nome: a coluna "Nome"/"Paciente"; sem cabeçalho, o maior texto só de letras com mais de uma palavra
        const cabs = [...(tr.closest('table').querySelectorAll('thead th, thead td'))]
                         .map(th => (th.innerText || '').trim());
        const iNome = cabs.length === tds.length ? cabs.findIndex(t => /^(nome|paciente)/i.test(t)) : -1;
        const nome = (iNome >= 0 ? textos[iNome] : null) ||
            textos.filter(t => /^[A-Za-zÀ-ú'´`.\- ]+$/.test(t) && /[A-Za-zÀ-ú]{2,}\s+[A-Za-zÀ-ú]{2,}/.test(t))
                  .sort((a, b) => b.length - a.length)[0];
        if (!quando || !atend || !nome) return;
        tr.setAttribute('data-pwrow', atend);
        // status: a coluna com cabeçalho "Status"/"Situação"; sem cabeçalho, o texto que parece status
        const ths = [...(tr.closest('table').querySelectorAll('thead th, thead td'))]
                        .map(th => (th.innerText || '').trim());
        const iStatus = ths.findIndex(t => /^(status|situa)/i.test(t));
        const status = (iStatus >= 0 && ths.length === tds.length ? textos[iStatus] : null) ??
            ([...textos].reverse().find(t => t.length < 40 && !/posto|unidade|local|setor|laborat/i.test(t)
                && /dispon|parcia|liberad|conclu|finaliz|impress|aguard|pendent|colet|andamento|process|an[aá]lise|triagem|recebid/i.test(t)) || '');
        linhas.push({atend, quando, nome, status});
    });
    return linhas;
}"""

JS_BAIXAR_NA_PAGINA = r"""async (url) => {
    const r = await fetch(url, {credentials: 'include'});
    const b = new Uint8Array(await r.arrayBuffer());
    let s = '';
    for (let i = 0; i < b.length; i += 8192) s += String.fromCharCode.apply(null, b.subarray(i, i + 8192));
    return btoa(s);
}"""


class ResultNet:
    """Laboratório Municipal (ResultNET / LIGA Sistemas)."""
    nome = "Lab. Municipal"

    def __init__(self, ctx, usuario, senha):
        self.ctx = ctx
        self.page = ctx.new_page()
        self.usuario = usuario
        self.senha = senha
        self.preparado = False
        self.fontes_antes = set()
        self.pasta_erros = None
        self.diag_feito = False

    def na_tela_de_login(self):
        return senhas_na_tela(self.page) > 0

    def login(self):
        p = self.page
        self.preparado = False
        p.goto(LAB2_URL, wait_until="domcontentloaded")
        if not self.na_tela_de_login():
            return
        p.locator("xpath=(//input[@type='password'])[1]/preceding::input"
                  "[not(@type='hidden') and not(@type='checkbox') and not(@type='radio')][1]"
                  ).fill(self.usuario)
        campo_senha(p).fill(self.senha)
        botao = p.get_by_role("button", name=re.compile(r"^\s*Acessar\s*$", re.I))
        if botao.count():
            botao.first.click()
        else:
            campo_senha(p).press("Enter")
        p.wait_for_load_state("domcontentloaded")
        p.wait_for_timeout(1500)
        if self.na_tela_de_login():
            raise RuntimeError("o Lab. Municipal não aceitou o login (se a senha mudou, use Trocar senha na janela)")

    def escolher_opcao(self, select, preferencias):
        """Escolhe no <select> a primeira opção cujo texto bate com uma das preferências."""
        opcoes = select.locator("option").all_inner_texts()
        for pref in preferencias:
            for o in opcoes:
                if re.search(pref, sem_acento(o)):
                    select.select_option(label=o)
                    return o
        return None

    def preparar(self):
        """Período de 30 dias, máximo de linhas por página e Pesquisar (uma vez por sessão)."""
        p = self.page
        if self.na_tela_de_login():
            self.login()
        if self.preparado and p.locator("input[placeholder*='refinada' i]").count():
            return
        periodo_ok = False
        for sel in p.locator("select").all():
            textos = [sem_acento(t) for t in sel.locator("option").all_inner_texts()]
            if any("ONTEM" in t or "HOJE" in t for t in textos):
                escolhida = self.escolher_opcao(sel, [r"\b30\b", r"MES", r"\b15\b", r"\b7\b|SEMANA"])
                periodo_ok = bool(escolhida and re.search(r"30|MES", sem_acento(escolhida)))
            elif any(re.fullmatch(r"\d+", t.strip()) for t in textos):
                maior = max((t.strip() for t in sel.locator("option").all_inner_texts()
                             if t.strip().isdigit()), key=int)
                sel.select_option(label=maior)
        if not periodo_ok:
            # sem opção de 30 dias: escreve a data de início direto no campo
            inicio = (date.today() - timedelta(days=30)).strftime("%d/%m/%Y")
            p.evaluate(r"""(ini) => {
                const lab = [...document.querySelectorAll('label, span, td, div')]
                    .find(e => /^\s*In[ií]cio:?\s*$/i.test(e.textContent || ''));
                let campo = lab && (lab.querySelector('input') || lab.nextElementSibling);
                if (campo && campo.tagName !== 'INPUT') campo = campo.querySelector('input');
                if (!campo) return;
                campo.removeAttribute('readonly'); campo.removeAttribute('disabled');
                campo.value = ini;
                campo.dispatchEvent(new Event('input', {bubbles: true}));
                campo.dispatchEvent(new Event('change', {bubbles: true}));
            }""", inicio)
        p.get_by_role("button", name=re.compile(r"^\s*Pesquisar\s*$", re.I)).first.click()
        p.wait_for_load_state("domcontentloaded")
        try:
            p.wait_for_load_state("networkidle", timeout=15_000)
        except Exception:
            pass
        p.locator("input[placeholder*='refinada' i]").first.wait_for(timeout=TEMPO_LIMITE_MS)
        p.wait_for_timeout(1000)
        self.preparado = True

    def buscar(self, termo):
        self.preparar()
        campo = self.page.locator("input[placeholder*='refinada' i]").first
        campo.fill("")
        campo.fill(termo)
        self.page.wait_for_timeout(1200)
        return self.page.evaluate(JS_LINHAS_RESULTNET)

    ASSINATURA = "() => [...document.querySelectorAll('table tbody tr')].map(t => t.innerText).join('|').slice(0, 4000)"

    def linhas_de_todas_as_paginas(self, termo):
        """Pesquisa e junta as linhas de todas as páginas da tabela (até 15). Cada linha
        guarda em que página estava, para abrir o laudo depois."""
        linhas = []
        for pagina in range(15):
            lote = self.buscar(termo) if pagina == 0 else self.page.evaluate(JS_LINHAS_RESULTNET)
            for lin in lote:
                lin["pagina"] = pagina
            linhas += lote
            if not proxima_pagina(self.page, self.ASSINATURA):
                break
        return linhas

    def candidatos(self, pac):
        """Pedidos do paciente. Pesquisa pelo nome completo (lista curta, sem os pedidos de
        outras pessoas com o mesmo primeiro nome empurrando os novos para outra página) e
        também pelo primeiro nome (aguenta diferença de grafia no resto do nome)."""
        partes = sem_acento(pac["nome"]).split()
        termos = ([" ".join(partes)] if len(partes) > 1 else []) + [partes[0]]
        minimo = 0.75 if pac.get("nasc") else 0.85  # com nascimento, confere de novo no laudo
        achados = {}
        for termo in termos:
            for lin in self.linhas_de_todas_as_paginas(termo):
                if lin["atend"] in achados or parecido(lin["nome"], pac["nome"]) < minimo:
                    continue
                m = re.search(r"(\d{2})/(\d{2})/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?", lin["quando"])
                if not m:
                    continue
                quando = datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)),
                                  int(m.group(4) or 0), int(m.group(5) or 0))
                status = sem_acento(lin.get("status", ""))
                pronto = not status or bool(re.search(r"DISPON|PARCIA|LIBERAD|CONCLU|FINALIZ|IMPRESS", status))
                achados[lin["atend"]] = {"pedido": lin["atend"], "entrada": quando.date(), "ordem": quando,
                                         "termo": termo, "pagina": lin.get("pagina", 0), "fonte": self,
                                         "sem_resultado": not pronto, "status": status}
        return list(achados.values())

    def arquivo(self, ped):
        return f"LAB {ped['entrada']:%d-%m-%Y} {ped['pedido']}.pdf"

    def fechar_laudo(self):
        p = self.page
        for sel in ["button.close", "[aria-label*='close' i]", "[aria-label*='fechar' i]",
                    ".modal button:has-text('×')", ".modal-header button"]:
            botao = p.locator(sel)
            try:
                if botao.count() and botao.first.is_visible():
                    botao.first.click()
                    break
            except Exception:
                pass
        else:
            p.keyboard.press("Escape")
        p.wait_for_timeout(600)

    def pdf_do_laudo(self):
        """Pega o PDF que está dentro da janela do laudo (iframe/embed/object) aberta agora."""
        return pdf_embutido(self.ctx, self.page, ignorar=self.fontes_antes)

    def abrir_laudo(self, ped):
        """Abre a janela do laudo do atendimento. Devolve (célula de botões, nascimento mostrado)."""
        p = self.page
        self.buscar(ped["termo"])
        linha = p.locator(f"tr[data-pwrow='{ped['pedido']}']")
        for _ in range(15):  # o atendimento pode estar numa página seguinte da tabela
            if linha.count() or not proxima_pagina(p, self.ASSINATURA):
                break
            p.evaluate(JS_LINHAS_RESULTNET)  # marca as linhas desta página
        if not linha.count():
            raise RuntimeError("atendimento não apareceu na pesquisa")
        alvo = self.botao_laudo(linha)
        self.fontes_antes = set(fontes_embutidas(p))
        clicar_firme(alvo)
        # espera a janela do laudo de verdade (não o balão do ícone, que tem quase o mesmo texto)
        janela = p.locator(".modal.show, .modal.in, .modal[style*='display: block'], [role='dialog']:visible")
        for _ in range(80):  # até 20 s
            if (janela.count() and janela.first.is_visible()) or \
                    p.get_by_text(re.compile(r"Laudo do atendimento", re.I)).count():
                break
            p.wait_for_timeout(250)
        else:
            self.diagnostico(linha, "a janela do laudo não abriu depois do clique")
            raise RuntimeError("a janela do laudo não abriu (diagnóstico gravado em _erros)")
        m = None
        for _ in range(16):  # a data de nascimento pode demorar a aparecer (até 4 s)
            m = re.search(r"nascimento:?\s*(\d{2}/\d{2}/\d{4})", p.evaluate("() => document.body.innerText"), re.I)
            if m:
                break
            p.wait_for_timeout(250)
        return linha, (ler_data(m.group(1)) if m else None)

    SELETOR_LAUDO = ("[title*='Visualiza' i], [data-original-title*='Visualiza' i], [data-bs-original-title*='Visualiza' i], "
                     "[title*='Impress' i], [data-original-title*='Impress' i], [data-bs-original-title*='Impress' i], "
                     "[aria-label*='Impress' i], [aria-label*='Visualiza' i], [mattooltip*='Impress' i], "
                     ".fa-print, .glyphicon-print, .bi-printer, .mdi-printer, "
                     "mat-icon:text-is('print'), i:text-is('print')")

    def botao_laudo(self, linha):
        """O ícone da impressora ("Visualização / Impressão do Laudo") em qualquer coluna da linha."""
        cands = linha.locator(self.SELETOR_LAUDO)
        for k in range(cands.count()):
            if cands.nth(k).is_visible():
                return cands.nth(k)
        # pode estar dentro de um menu de ações fechado: abre e procura de novo
        menu = linha.locator(".dropdown-toggle, [data-toggle='dropdown'], [data-bs-toggle='dropdown'], "
                             "[aria-haspopup='true'], [aria-haspopup='menu']")
        if menu.count():
            try:
                clicar_firme(menu.first, tempo=5000)
                self.page.wait_for_timeout(500)
            except Exception:
                pass
            aberto = self.page.locator(".dropdown-menu.show, .dropdown-menu.open, .open > .dropdown-menu, "
                                       "[role='menu']:visible")
            for zona in (linha, aberto):
                todas = zona.locator(self.SELETOR_LAUDO)
                for k in range(todas.count()):
                    if todas.nth(k).is_visible():
                        return todas.nth(k)
        if cands.count():
            return cands.first  # escondido: clicar_firme tenta mesmo assim
        self.diagnostico(linha, "não achei o ícone da impressora na linha")
        raise RuntimeError("não achei o ícone da impressora na linha (diagnóstico gravado em _erros)")

    def diagnostico(self, linha, motivo):
        if self.diag_feito:
            return
        self.diag_feito = True
        diagnostico_tela(self.pasta_erros, "Lab Municipal linha", self.page, raiz=linha, extra=motivo)

    def confirmar(self, pac, ped):
        """Confere a data de nascimento no laudo, sem baixar (para pedidos antigos)."""
        if not pac.get("nasc"):
            return True
        try:
            _, nasc = self.abrir_laudo(ped)
        finally:
            self.fechar_laudo()
        return nasc is None or nasc == pac["nasc"]

    JANELA = ".modal.show, .modal.in, .modal[style*='display: block'], [role='dialog']"

    def janela(self):
        """A janela do laudo aberta agora (ou None)."""
        todas = self.page.locator(self.JANELA)
        for k in range(todas.count()):
            if todas.nth(k).is_visible():
                return todas.nth(k)
        return None

    def botoes_da_janela(self, janela):
        """Botões de imprimir/baixar dentro da janela do laudo (nunca o de fechar)."""
        achados = []
        grupos = [
            janela.locator("button, a, [role=button]").filter(
                has_text=re.compile(r"imprimir|impress|baixar|download|pdf|salvar|gerar", re.I)),
            janela.locator("[title*='Imprim' i], [title*='Baixar' i], [title*='Download' i], [title*='PDF' i], "
                           "[data-original-title*='Imprim' i], [data-original-title*='Baixar' i], "
                           "[data-original-title*='Download' i], [aria-label*='Imprim' i], "
                           "[aria-label*='Download' i], .fa-print, .fa-download, .fa-file-pdf, .fa-file-pdf-o, "
                           ".glyphicon-print, .glyphicon-download-alt, .bi-printer, .bi-download"),
        ]
        for grupo in grupos:
            for k in range(min(grupo.count(), 6)):
                b = grupo.nth(k)
                try:
                    if not b.is_visible():
                        continue
                    texto = sem_acento((b.inner_text(timeout=1000) or "") + " " +
                                       (b.get_attribute("title") or "") + " " + (b.get_attribute("class") or ""))
                except Exception:
                    continue
                # nunca fechar, e nunca enviar o laudo para fora (e-mail, WhatsApp, compartilhar)
                if re.search(r"FECHAR|CLOSE|CANCELAR|ENVIAR|E-?MAIL|ENVELOPE|WHATS|COMPARTILH|SHARE|SMS", texto):
                    continue
                achados.append(b)
                if len(achados) >= 3:
                    return achados
        return achados

    def baixar_pedido(self, pac, pasta, ped):
        p = self.page
        dados, reserva, motivo = None, None, ""
        with CapturaPdf(self.ctx, p) as cap:
            linha, nasc = self.abrir_laudo(ped)
            try:
                if nasc and pac.get("nasc") and nasc != pac["nasc"]:
                    raise OutroPaciente()
                # 1) o PDF que a janela carrega (dentro dela, pela rede, aba nova ou download)
                dados = cap.esperar(15)
                janela = self.janela()
                # 2) botões de imprimir/baixar dentro da janela
                if not dados and janela is not None:
                    for botao in self.botoes_da_janela(janela):
                        try:
                            clicar_firme(botao, tempo=5000)
                        except Exception:
                            continue
                        dados = cap.esperar(15)
                        if dados:
                            break
                        # assistente de impressão que abre depois do botão: confirma
                        confirma = p.locator(self.JANELA).get_by_role("button", name=re.compile(
                            r"^\s*(ok|confirmar|imprimir|gerar|visualizar|baixar)\s*$", re.I))
                        if confirma.count() and confirma.last.is_visible():
                            try:
                                clicar_firme(confirma.last, tempo=5000)
                                dados = cap.esperar(10)
                            except Exception:
                                pass
                        if dados:
                            break
                # 3) laudo escrito na própria janela (sem PDF): guarda a impressão dela como reserva
                if not dados and janela is not None:
                    marcas = [ped["pedido"]] + ([f"{pac['nasc']:%d/%m/%Y}"] if pac.get("nasc") else [])
                    reserva = imprimir_elemento(p, janela, marcas)
                if not dados:
                    motivo = "o PDF do laudo não apareceu depois de abrir a janela"
                    self.diagnostico_laudo(janela, cap, motivo)
            finally:
                self.fechar_laudo()
            # 4) botão de download da própria linha (download, aba nova ou rede)
            if not dados:
                baixar = linha.locator("[title*='Download' i], [data-original-title*='Download' i], "
                                       "[title*='Baixar' i], [data-original-title*='Baixar' i], "
                                       "[aria-label*='Download' i], [aria-label*='Baixar' i], "
                                       "[class*='download' i], [download]")
                for k in range(min(baixar.count(), 2)):
                    try:
                        clicar_firme(baixar.nth(k), tempo=5000)
                    except Exception:
                        continue
                    dados = cap.esperar(25)
                    if dados:
                        break
        if not dados and reserva:
            print("     (laudo sem PDF no site: salvo como impressão da janela do laudo)")
            dados = reserva
        if not dados:
            raise RuntimeError("o PDF do laudo não veio (diagnóstico gravado em _erros)")
        return substituir(pasta, [f"LAB * {ped['pedido']}.pdf"], {self.arquivo(ped): dados}), 0

    def diagnostico_laudo(self, janela, cap, motivo):
        if getattr(self, "diag_laudo", False):
            return
        self.diag_laudo = True
        diagnostico_tela(self.pasta_erros, "Lab Municipal laudo", self.page, raiz=janela,
                         extra=motivo + "\n\nrespostas do site depois do clique:\n" + cap.resumo())


def com_nova_tentativa(lab, acao):
    """Roda a ação; se der erro (sessão caiu etc.), entra de novo e tenta mais uma vez."""
    try:
        return acao()
    except OutroPaciente:
        raise
    except Exception:
        try:
            lab.login()
        except Exception:
            pass
        return acao()


def chave_exame(lab, ped):
    return f"{lab.nome}|{ped['pedido']}"


def tirar_laudos_antigos(pasta, os_tres, rotulo):
    """A pasta fica só com os laudos de laboratório dos 3 pedidos mais recentes. Um laudo de
    pedido mais antigo que esses 3 sai, mas só quando os 3 mais recentes já têm laudo
    salvo (pedido ainda sem resultado não tira o laudo de ninguém)."""
    if len(os_tres) < QUANTOS_EXAMES:
        return
    ids = {p["pedido"] for p in os_tres}
    salvos = [p for p in os_tres if any(pasta.glob(f"LAB * {p['pedido']}.pdf"))]
    if len(salvos) < QUANTOS_EXAMES:
        return
    limite = min(p["entrada"] for p in os_tres)
    for arq in pasta.glob("LAB *.pdf"):
        m = re.match(r"LAB (\d{2}-\d{2}-\d{4}) (\S+?)(?: \(\d+\))?\.pdf$", arq.name)
        if not m or m.group(2) in ids:
            continue
        try:
            quando = datetime.strptime(m.group(1), "%d-%m-%Y").date()
        except ValueError:
            continue
        if quando > limite:
            continue  # mais novo que os 3 (não deveria acontecer): não mexe
        try:
            arq.unlink()
            print(f"    exames: laudo antigo saiu da pasta (pedido de {quando:%d/%m}, fora dos 3 mais recentes)")
        except OSError:
            pass


def ja_baixado(reg, pasta, lab, ped):
    """True se este pedido já foi baixado inteiro antes e não mudou desde então.
    Pedido que estava com resultado parcial é baixado de novo quando a situação muda."""
    r = reg.get("exames", {}).get(chave_exame(lab, ped))
    if not r or r.get("recusado") or not (pasta / lab.arquivo(ped)).exists():
        return False
    antes, agora = r.get("status", ""), ped.get("status", "")
    return not ("PARCIA" in antes and agora != antes)


TRAVA_DADOS = threading.RLock()   # o controle (_controle.json) é mexido por vários sites ao mesmo tempo


def registrar_exame(reg, lab, ped, **extra):
    with TRAVA_DADOS:
        reg.setdefault("exames", {})[chave_exame(lab, ped)] = {
            "status": ped.get("status", ""), "dia": date.today().isoformat(), **extra}


def no_site(fonte, acao):
    """Roda a ação no navegador do próprio site (cada site tem a sua linha de execução).
    Devolve um "futuro"; .result() espera e devolve o resultado (ou levanta o erro)."""
    site = getattr(fonte, "site", None)
    rotulo = getattr(_contexto, "rotulo", None)
    if site is None:
        return _Pronto(acao)
    return site.rodar(com_rotulo, rotulo, acao)


class _Pronto:
    """Mesmo jeito de um futuro, para quando a ação roda na hora (sem site próprio)."""

    def __init__(self, acao):
        try:
            self.valor, self.erro = acao(), None
        except Exception as e:  # noqa: BLE001
            self.valor, self.erro = None, e

    def result(self):
        if self.erro:
            raise self.erro
        return self.valor


def etapa_exames(labs, pac, pasta, reg=None):
    """Os 3 pedidos mais recentes somando os laboratórios; até 5 dias baixa,
    mais antigos viram pendência. Pedido já baixado antes (reg) não é baixado de novo.
    Os dois laboratórios trabalham ao mesmo tempo. Devolve (pendencias, resumo_parcial)."""
    hoje = date.today()
    reg = reg if reg is not None else {}
    ja = 0
    pend, res = [], {"exames": 0, "aguardando": [], "sem_exame": [], "falhas": []}
    rotulo = nome_curto(pac["nome"])
    pedidos = []
    buscas = [(lab, no_site(lab, lambda lab=lab: com_nova_tentativa(lab, lambda: lab.candidatos(pac))))
              for lab in labs]
    for lab, futuro in buscas:
        try:
            pedidos += futuro.result()
        except Exception as e:
            msg = str(e).splitlines()[0][:150]
            res["falhas"].append((rotulo, f"exames ({lab.nome}): {msg}"))
            print(f"    exames ({lab.nome}): FALHOU na busca ({msg})")
    if not pedidos:
        if not res["falhas"]:
            res["sem_exame"].append(rotulo)
            print("    exames: nenhum pedido encontrado nos laboratórios")
        return pend, res
    pedidos.sort(key=lambda d: d["ordem"], reverse=True)

    def tratar(ped):
        """Um pedido (roda no navegador do laboratório dele). Devolve o que aconteceu."""
        lab = ped["fonte"]
        idade = (hoje - ped["entrada"]).days
        if ja_baixado(reg, pasta, lab, ped):
            return ("ja",)
        if idade > DIAS_AUTOMATICO:
            r = reg.get("exames", {}).get(chave_exame(lab, ped), {})
            if (pasta / lab.arquivo(ped)).exists() or r.get("recusado"):
                return ("ja",)  # já baixado, ou você já disse que não quer
            try:
                if not com_nova_tentativa(lab, lambda: lab.confirmar(pac, ped)):
                    return ("outro",)  # homônimo: data de nascimento diferente, não conta
            except Exception:
                pass  # na dúvida, deixa na lista para você decidir
            return ("pendente", idade)
        if ped.get("sem_resultado"):
            return ("aguardando",)
        ped["anterior"] = reg.get("exames", {}).get(chave_exame(lab, ped), {}).get("status", "")
        try:
            salvos, falhas = com_nova_tentativa(lab, lambda: lab.baixar_pedido(pac, pasta, ped))
        except OutroPaciente:
            return ("outro",)
        except Exception as e:
            return ("falha", str(e).splitlines()[0][:150])
        return ("baixado", salvos, falhas)

    contados, k, os_tres = 0, 0, []
    while contados < QUANTOS_EXAMES and k < len(pedidos):
        # os próximos que faltam para completar 3 vão juntos, cada um no seu laboratório
        lote = pedidos[k:k + QUANTOS_EXAMES - contados]
        k += len(lote)
        futuros = [(ped, no_site(ped["fonte"], lambda ped=ped: tratar(ped))) for ped in lote]
        for ped, futuro in futuros:
            lab = ped["fonte"]
            quando = f"{ped['entrada']:%d/%m} ({lab.nome})"
            try:
                r = futuro.result()
            except Exception as e:
                r = ("falha", str(e).splitlines()[0][:150])
            if r[0] == "outro":
                continue  # homônimo não conta: o próximo pedido entra no lugar
            contados += 1  # os 3 mais recentes contam mesmo sem resultado ainda
            os_tres.append(ped)
            if r[0] == "ja":
                ja += 1
            elif r[0] == "pendente":
                pend.append((pac, pasta, ped, r[1]))
                print(f"    exames: pedido de {quando}, {r[1]} dias, ficou para você decidir")
            elif r[0] == "aguardando":
                res["aguardando"].append(f"{rotulo} ({quando})")
                print(f"    exames: pedido de {quando} ainda sem resultado")
            elif r[0] == "falha":
                res["falhas"].append((rotulo, f"exames: pedido de {quando}: {r[1]}"))
                print(f"    exames: pedido de {quando} FALHOU ({r[1]})")
            elif ped.get("sem_novidade"):
                ja += 1
            else:
                _, salvos, falhas = r
                parcial = re.match(r"PARCIAL (\d+)/(\d+)", ped.get("status", ""))
                if salvos:
                    res["exames"] += len(salvos)
                    extra = f", só {parcial.group(1)} de {parcial.group(2)} exames liberados" if parcial else ""
                    o_que = "mais exames liberados" if ped.get("anterior") else "resultado novo"
                    novidade(rotulo, f"laboratório: {o_que} no pedido de {quando}"
                                     + (f" ({parcial.group(1)} de {parcial.group(2)} liberados)" if parcial else ""))
                    print(f"    exames: pedido de {quando} salvo ({len(salvos)} laudo(s){extra})")
                    if parcial:
                        res["aguardando"].append(f"{rotulo} ({quando}: {parcial.group(1)} de "
                                                 f"{parcial.group(2)} liberados, baixa de novo quando sair o resto)")
                    if not falhas:
                        registrar_exame(reg, lab, ped)
                if falhas:
                    res["falhas"].append((rotulo, f"exames: {falhas} laudo(s) do pedido de {quando} não abriram"))
                    print(f"    exames: {falhas} laudo(s) do pedido de {quando} não abriram")
                if not salvos and not falhas:
                    res["aguardando"].append(f"{rotulo} ({quando})")
                    print(f"    exames: pedido de {quando} ainda sem resultado")
    if not res["falhas"]:  # com a lista completa dos dois laboratórios: tira os laudos antigos
        tirar_laudos_antigos(pasta, os_tres, rotulo)
    if not (pend or res["exames"] or res["aguardando"] or res["falhas"] or contados):
        res["sem_exame"].append(rotulo)
        print("    exames: nenhum pedido deste paciente nos laboratórios (só homônimos)")
    elif ja and not (pend or res["exames"] or res["aguardando"] or res["falhas"]):
        print(f"    exames: nada novo ({ja} pedido(s) já baixado(s) antes)")
    return pend, res


# ============================================================ TOMOGRAFIAS: TZION (ICDM)
JS_LINHAS_TZION = r"""() => {
    const norm = s => (s || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
                                 .replace(/\s+/g, ' ').trim().toUpperCase();
    const marcado = td => {
        if (!td) return null;
        const cb = td.querySelector('input[type=checkbox]');
        if (cb) return cb.checked;
        const classes = [td, ...td.querySelectorAll('*')]
            .map(e => (e.getAttribute('class') || '').toLowerCase()).join(' ');
        const icone = (td.innerText || '').toLowerCase();
        if (/fa-square-o|\bfa-square\b|unchecked|uncheck|outline_blank|fa-times|fa-ban/.test(classes)
            || /outline_blank/.test(icone)) return false;
        if (/fa-check|check-square|glyphicon-ok|\bchecked\b|\bcheck\b/.test(classes)
            || /^check_box$|^check$|^done$/.test(icone.trim())) return true;
        const t = norm(td.innerText);
        if (/^(SIM|S|TRUE|✓|✔)$/.test(t)) return true;
        if (/^(NAO|N|FALSE)$/.test(t)) return false;
        return null;
    };
    const linhas = [];
    document.querySelectorAll('[data-pwtc]').forEach(e => e.removeAttribute('data-pwtc'));
    // tabela comum; se não houver, grade "ui-grid" (linhas e células feitas de div)
    let trs = [...document.querySelectorAll('tbody tr')].filter(tr => tr.offsetParent !== null);
    const grade = !trs.length;
    if (grade) trs = [...document.querySelectorAll('.ui-grid-row, [role=row]')]
        .filter(r => r.offsetParent !== null && r.querySelector('.ui-grid-cell, [role=gridcell]'));
    trs.forEach((tr, k) => {
        const tds = grade ? [...tr.querySelectorAll('.ui-grid-cell, [role=gridcell]')]
                          : [...tr.children].filter(c => c.tagName === 'TD');
        if (tds.length < (grade ? 4 : 6)) return;
        const txt = tds.map(td => (td.getAttribute('title') || td.innerText || '').replace(/\s+/g, ' ').trim());
        const iData = txt.findIndex(t => /^\d{2}\/\d{2}\/\d{4}\s+\d{1,2}:\d{2}/.test(t));
        const iIdade = txt.findIndex(t => /^\d+\s*a/i.test(t));
        if (iData < 0 || iIdade < 1) return;
        const id = (txt.find(t => /^\d{3,}/.test(t)) || '').match(/^\d+/);
        tr.setAttribute('data-pwtc', String(k));
        linhas.push({
            k, id: id ? id[0] : '', nome: norm(txt[iIdade - 1]), idade: parseInt(txt[iIdade], 10),
            quando: txt[iData], procedimento: txt[iIdade + 2] || '',
            laudado: marcado(tds[iData + 2]),
        });
    });
    return linhas;
}"""


JS_FORMA_TZION = r"""() => {
    const forma = t => { t = (t || '').replace(/\s+/g, ' ').trim(); if (!t) return 'vazio';
        if (/^\d{2}\/\d{2}\/\d{4}/.test(t)) return 'data' + (/\d{1,2}:\d{2}/.test(t) ? '+hora' : '');
        if (/^\d+\s*a/i.test(t)) return 'idade';
        if (/^\d+$/.test(t)) return 'numero';
        return 'texto'; };
    const vis = e => e.offsetParent !== null;
    const ths = [...document.querySelectorAll('thead th, .ui-grid-header-cell, [role=columnheader]')]
        .filter(vis).map(e => (e.innerText || '').replace(/\s+/g, ' ').trim()).filter(Boolean).slice(0, 20);
    const trs = [...document.querySelectorAll('tbody tr')].filter(vis);
    const grade = [...document.querySelectorAll('.ui-grid-row, [role=row]')].filter(vis);
    const linhas = trs.length ? trs : grade;
    const amostra = linhas.slice(0, 3).map(r => [...r.querySelectorAll(
        trs.length ? ':scope > td' : '.ui-grid-cell, [role=gridcell]')]
        .map(c => forma(c.getAttribute('title') || c.innerText)).join(' | '));
    return {ths, trs: trs.length, grade: grade.length, amostra};
}"""


def idade_em(nasc, quando):
    anos = quando.year - nasc.year
    if (quando.month, quando.day) < (nasc.month, nasc.day):
        anos -= 1
    return anos


def nome_bate(nome_lista, nome_censo, tem_nasc, minimo=0.8):
    """Compara nomes. Se a lista corta o nome ('RIBEIR...'), compara só o pedaço visível,
    mas isso só vale quando há data de nascimento para confirmar pela idade. Sem
    nascimento no censo, o nome tem que estar inteiro e quase igual."""
    a = sem_acento(nome_lista).replace("…", "...")
    b = sem_acento(nome_censo)
    if a.endswith("..."):
        if not tem_nasc:
            return False
        a = a[:-3].strip()
        b = b[:len(a)]
    return parecido(a, b) >= (minimo if tem_nasc else 0.9)


def campo_usuario(p):
    """O campo de usuário visível da tela de login (pelo nome/rótulo; senão, o último campo
    de texto visível antes da senha)."""
    candidatos = p.locator(
        "input[autocomplete='username'], input[type='email'], "
        "input[name*='user' i], input[id*='user' i], input[name*='login' i], input[id*='login' i], "
        "input[name*='usuario' i], input[id*='usuario' i], input[placeholder*='usu' i], "
        "input[placeholder*='login' i], input[formcontrolname*='user' i], input[formcontrolname*='login' i]")
    for k in range(candidatos.count()):
        c = candidatos.nth(k)
        try:
            if c.is_visible() and (c.get_attribute("type") or "text").lower() not in ("password", "hidden",
                                                                                      "checkbox", "radio"):
                return c
        except Exception:
            continue
    senha = "//input[@data-pwsenha]" if senhas_na_tela(p) else "//input[@type='password']"
    anteriores = p.locator(f"xpath=({senha})[1]/preceding::input"
                           "[not(@type='hidden') and not(@type='checkbox') and not(@type='radio')"
                           " and not(@type='submit') and not(@type='button')]")
    for k in range(anteriores.count() - 1, -1, -1):  # o mais perto da senha primeiro
        c = anteriores.nth(k)
        try:
            if c.is_visible():
                return c
        except Exception:
            continue
    return anteriores.last


def digitar(campo, texto):
    """Apaga o campo e digita tecla a tecla (alguns sites ignoram o texto colado de uma vez).
    Confere no fim; se não bateu, preenche direto."""
    campo.click()
    campo.fill("")
    campo.press_sequentially(texto, delay=40)
    try:
        if campo.input_value() != texto:
            campo.fill(texto)
    except Exception:
        pass


def entrar_com_teclado(p, usuario, senha, nome_botao):
    senha_campo = campo_senha(p)
    digitar(campo_usuario(p), usuario)
    digitar(senha_campo, senha)
    p.wait_for_timeout(300)
    botao = p.get_by_role("button", name=nome_botao)
    if not botao.count():
        botao = p.locator("input[type=submit], button[type=submit]")
    if botao.count() and botao.first.is_visible():
        clicar_firme(botao.first)
    else:
        senha_campo.press("Enter")
    try:
        p.wait_for_load_state("networkidle", timeout=15_000)
    except Exception:
        pass


def aviso_da_tela(p):
    """Mensagem de erro que o site mostrou no login (ex.: "Senha incorreta"), curta."""
    try:
        texto = p.evaluate(r"""() => {
            const sel = '.alert, .error, .erro, .toast, .snackbar, .mat-error, mat-error, .mat-snack-bar-container,'
                      + ' .invalid-feedback, .text-danger, .help-block, [role=alert], .swal2-popup, .notification';
            const vistos = [...document.querySelectorAll(sel)].filter(e => e.offsetParent !== null)
                .map(e => e.innerText.trim()).filter(Boolean);
            if (vistos.length) return vistos[0];
            const m = document.body.innerText.match(/[^\n]*(incorret|inv[aá]lid|invalid|bloquead|expirad|n[aã]o encontrad|tentativas)[^\n]*/i);
            return m ? m[0] : '';
        }""")
    except Exception:
        return ""
    return re.sub(r"\s+", " ", texto or "").strip()[:120]


class Tzion:
    """Tomografias do ICDM (Tzion Report Center)."""
    nome = "Tomografia ICDM"

    def __init__(self, ctx, usuario, senha):
        self.ctx = ctx
        self.page = ctx.new_page()
        self.usuario = usuario
        self.senha = senha
        self.semana_ok = False

    def na_tela_de_login(self):
        if re.search(r"/main\.html", self.page.url or "", re.I):
            return False  # tela principal do Tzion (tem campos de senha escondidos em janelas)
        return senhas_na_tela(self.page) > 0

    def login(self):
        p = self.page
        self.semana_ok = False
        p.goto(TC1_URL, wait_until="domcontentloaded")
        p.wait_for_timeout(1500)
        if not self.na_tela_de_login():
            return
        try:
            p.wait_for_load_state("networkidle", timeout=10_000)  # a tela de login monta aos poucos
        except Exception:
            pass
        entrar_com_teclado(p, self.usuario, self.senha, re.compile(r"^\s*(Entrar|Acessar|Login)\s*$", re.I))
        for _ in range(40):  # até 20 s para sair da tela de login
            if not self.na_tela_de_login():
                return
            p.wait_for_timeout(500)
        aviso = aviso_da_tela(p)
        diagnostico_tela(getattr(self, "pasta_erros", None), "Tzion login", p,
                         extra="o login não passou" + (f"; o site disse: {aviso}" if aviso else ""))
        raise RuntimeError("o Tzion não aceitou o login"
                           + (f" (o site disse: {aviso})" if aviso else "")
                           + ". Confira se o mesmo usuário e senha entram no site pelo Chrome; "
                             "se entrarem, use Trocar senha na janela e digite de novo")

    def campo_nome(self):
        return self.page.locator(
            "xpath=//*[normalize-space(text())='Nome do paciente']/following::input[1]")

    def buscar(self, termo):
        p = self.page
        if self.na_tela_de_login():
            self.login()
        self.campo_nome().first.wait_for(timeout=TEMPO_LIMITE_MS)
        self.esperar_tela_aparecer()
        if not self.semana_ok:
            if self.escolher_semana():
                pass
            elif self.periodo_por_datas():
                print("    imagem (Tomografia ICDM): sem a opção Semana; marquei os últimos "
                      f"{DIAS_IMAGENS} dias nas datas do filtro")
            else:
                print("    imagem (Tomografia ICDM): não consegui marcar Semana, sigo com o filtro do site")
                self.diagnostico_busca("não achei a opção Semana nem as datas do filtro")
            for sel in p.locator("select").all():
                try:
                    nums = [t.strip() for t in sel.locator("option").all_inner_texts() if t.strip().isdigit()]
                    if "25" not in nums:
                        continue
                    maior = max(nums, key=int)
                    try:
                        sel.select_option(label=maior, timeout=5000)
                    except Exception:  # <select> escondido atrás de um menu enfeitado: muda pelo código
                        sel.evaluate("""(s, v) => { const o = [...s.options].find(o => o.text.trim() === v);
                            if (o) { s.value = o.value; s.dispatchEvent(new Event('change', {bubbles: true})); } }""",
                                     maior)
                except Exception:
                    pass
            self.semana_ok = True
            try:
                p.wait_for_load_state("networkidle", timeout=5000)
            except Exception:
                pass
        campo = self.campo_nome().first
        campo.fill(termo)
        p.evaluate("() => document.querySelectorAll('[data-pwtc]').forEach(e => e.removeAttribute('data-pwtc'))")
        if not self.clicar_buscar():
            campo.press("Enter")  # sem botão que dê para clicar: Enter no campo do nome
        try:
            p.wait_for_load_state("networkidle", timeout=15_000)
        except Exception:
            pass
        p.wait_for_timeout(1500)
        return p.evaluate(JS_LINHAS_TZION)

    def esperar_tela_aparecer(self):
        """A tela principal do Tzion entra transparente e aparece aos poucos (enquanto carrega).
        Antes disso nenhum filtro dá para clicar: espera o campo do nome ficar de fato visível."""
        campo = self.campo_nome().first
        for _ in range(60):   # até 30 s
            if self.a_vista(campo):
                self.page.wait_for_timeout(500)   # termina de aparecer
                return True
            self.page.wait_for_timeout(500)
        return False

    def periodo_por_datas(self):
        """Sem a opção Semana: põe a data inicial do filtro (campo com dd/mm/aaaa) em hoje - 7 dias."""
        p = self.page
        campos = p.locator("input[type=text]")
        datas = []
        for k in range(min(campos.count(), 40)):
            c = campos.nth(k)
            try:
                if self.a_vista(c) and re.fullmatch(r"\s*\d{2}/\d{2}/\d{4}\s*", c.input_value(timeout=1000) or ""):
                    datas.append(c)
            except Exception:
                continue
        if not datas:
            return False
        inicio = (date.today() - timedelta(days=DIAS_IMAGENS)).strftime("%d/%m/%Y")
        fim = date.today().strftime("%d/%m/%Y")
        try:
            for campo, valor in zip(datas[:2], (inicio, fim)):
                campo.click(timeout=3000)
                campo.fill(valor)
                campo.evaluate("e => { e.dispatchEvent(new Event('input', {bubbles: true}));"
                               " e.dispatchEvent(new Event('change', {bubbles: true})); e.blur(); }")
                p.keyboard.press("Escape")   # fecha o calendário que abre ao clicar
            return datas[0].input_value(timeout=1000).strip() == inicio
        except Exception:
            return False

    def a_vista(self, alvo):
        try:
            return alvo.is_visible() and alvo.evaluate(JS_DA_PRA_VER)
        except Exception:
            return False

    def clicar_buscar(self):
        """O botão que faz a busca (no Tzion é um link com a lupa, icon-search). Os botões
        "Buscar" dos filtros de médico/convênio são menus (dropdown-toggle) e não servem."""
        p = self.page
        grupos = [
            p.locator("a:has(i.icon-search), button:has(i.icon-search), a:has(.fa-search), "
                      "button:has(.fa-search), a:has(.glyphicon-search), button:has(.glyphicon-search)"),
            p.locator("button, a, input[type=submit], input[type=button], [role=button]").filter(
                has_text=re.compile(r"^\s*(Buscar|Pesquisar)\s*$", re.I)),
        ]
        for grupo in grupos:
            for k in range(min(grupo.count(), 12)):
                b = grupo.nth(k)
                try:
                    if "dropdown-toggle" in (b.get_attribute("class") or "") or not self.a_vista(b):
                        continue
                    clicar_firme(b, tempo=5000)
                    return True
                except Exception:
                    continue
        self.diagnostico_busca("não achei o botão de buscar")
        return False

    def escolher_semana(self):
        """Filtro de data "Semana": botão/opção à vista, ou dentro de um menu que precisa abrir."""
        p = self.page
        nome = re.compile(r"^\s*(Semana|[ÚU]ltim[ao]s? 7 dias|7 dias)\s*$", re.I)
        try:
            semana = p.get_by_label(nome)
            for k in range(semana.count()):
                if self.a_vista(semana.nth(k)):
                    semana.nth(k).check(timeout=5000)
                    return True
        except Exception:
            pass
        opcoes = p.get_by_text(nome)

        def clicar_opcao():
            for k in range(min(opcoes.count(), 8)):
                if self.a_vista(opcoes.nth(k)):
                    clicar_firme(opcoes.nth(k), tempo=5000)
                    return True
            return False

        try:
            if clicar_opcao():
                return True
        except Exception:
            pass
        # dentro de um menu: abre cada menu à vista (menos os "Buscar" de médico/convênio) e procura
        menus = p.locator(".dropdown-toggle, [data-toggle='dropdown'], [aria-haspopup='true'], select")
        for k in range(min(menus.count(), 12)):
            m = menus.nth(k)
            try:
                if not self.a_vista(m) or re.search(r"BUSCAR", sem_acento(m.inner_text(timeout=1000))):
                    continue
                if (m.evaluate("e => e.tagName") or "").upper() == "SELECT":
                    textos = m.locator("option").all_inner_texts()
                    certo = [t for t in textos if nome.match(t)]
                    if certo:
                        m.select_option(label=certo[0], timeout=5000)
                        return True
                    continue
                clicar_firme(m, tempo=5000)
                p.wait_for_timeout(400)
                if clicar_opcao():
                    return True
                p.keyboard.press("Escape")
                if self.a_vista(m):
                    try:
                        m.click(timeout=2000)  # fecha o menu aberto à toa
                    except Exception:
                        pass
            except Exception:
                continue
        return False

    def diagnostico_busca(self, motivo):
        if getattr(self, "diag_busca", False):
            return
        self.diag_busca = True
        diagnostico_tela(getattr(self, "pasta_erros", None), "Tzion busca", self.page, extra=motivo)

    def casar(self, pac, linhas):
        achados = []
        motivos = self.motivos = {"linhas": len(linhas), "outro nome": 0, "idade diferente": 0,
                                  "mais antigas": 0}
        for lin in linhas:
            m = re.search(r"(\d{2})/(\d{2})/(\d{4})\s+(\d{1,2}):(\d{2})", lin["quando"])
            if not m or not nome_bate(lin["nome"], pac["nome"], bool(pac.get("nasc"))):
                motivos["outro nome"] += 1
                continue
            quando = datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)),
                              int(m.group(4)), int(m.group(5)))
            if quando.date() < date.today() - timedelta(days=DIAS_IMAGENS):
                motivos["mais antigas"] += 1
                continue   # mais velho que a última semana (o filtro do site pode mostrar mais)
            # homônimo: a idade da lista tem que bater com o nascimento do censo
            idade = lin["idade"]
            idade_ok = isinstance(idade, (int, float)) and idade == idade  # NaN = idade ilegível
            if pac.get("nasc") and idade_ok and \
                    min(abs(idade_em(pac["nasc"], d) - idade) for d in (quando.date(), date.today())) > 0:
                motivos["idade diferente"] += 1
                continue
            achados.append({"id": lin["id"] or quando.strftime("%H%M%S"), "quando": quando,
                            "laudado": lin["laudado"], "procedimento": lin["procedimento"]})
        return achados

    def exames(self, pac):
        """Tomografias da última semana deste paciente. Busca pelo primeiro nome e,
        se não achar, olha a lista inteira da semana (cobre erro no primeiro nome)."""
        termo = sem_acento(pac["nome"]).split()[0]
        self.resumo = None
        achados = self.casar(pac, self.buscar(termo))
        termo_usado = termo
        primeira = dict(self.motivos)
        if not achados and pac.get("nasc"):  # lista inteira só com nascimento para conferir
            achados = self.casar(pac, self.buscar(""))
            termo_usado = ""
        for a in achados:
            a["termo"] = termo_usado
        if not achados:
            partes = [f"{v} {k}" for k, v in primeira.items() if k != "linhas" and v]
            self.resumo = (f"nenhuma tomografia da última semana (a busca pelo nome trouxe "
                           f"{primeira['linhas']} linha(s)" + (": " + ", ".join(partes) if partes else "")
                           + f"; a lista da semana tem {self.motivos['linhas']})")
            if not primeira["linhas"] and not self.motivos["linhas"]:
                self.diagnostico_lista()
        return achados

    def diagnostico_lista(self):
        """Busca sem nenhuma linha lida: grava (uma vez) como a lista está montada, sem dados de paciente."""
        if getattr(self, "diag_lista", False):
            return
        self.diag_lista = True
        try:
            f = self.page.evaluate(JS_FORMA_TZION)
            extra = ("a busca não trouxe nenhuma linha que o programa saiba ler\n"
                     f"linhas de tabela à vista: {f['trs']}; linhas de grade: {f['grade']}\n"
                     f"colunas: {' | '.join(f['ths']) or '(nenhuma)'}\n"
                     + "\n".join(f"forma da linha {k + 1}: {a}" for k, a in enumerate(f["amostra"])))
        except Exception as e:
            extra = f"a busca não trouxe nenhuma linha ({str(e)[:100]})"
        diagnostico_tela(getattr(self, "pasta_erros", None), "Tzion lista", self.page, extra=extra)

    def arquivo(self, ex):
        return f"TC {ex['quando']:%d-%m-%Y} {ex['id']}.pdf"

    def baixar(self, pac, pasta, ex):
        p, ctx = self.page, self.ctx
        linhas = self.buscar(ex["termo"])
        alvo = [l for l in linhas if (l["id"] or "") == ex["id"] or
                (not l["id"] and ex["quando"].strftime("%d/%m/%Y %H:%M") in l["quando"])]
        if not alvo:
            raise RuntimeError("exame não apareceu na lista")
        linha = p.locator(f"[data-pwtc='{alvo[0]['k']}']")
        impressora = linha.locator("[title*='mprim' i], [data-original-title*='mprim' i], "
                                   "[title*='print' i], .fa-print, [class*='print' i]")
        if not impressora.count():
            raise RuntimeError("não achei a impressora na linha do exame")
        botao = impressora.first
        dados = capturar_documento(ctx, p, botao, aceita_html=ex["laudado"] is True,
                                   pasta_erros=getattr(self, "pasta_erros", None), nome_diag="Tzion laudo")
        return substituir(pasta, [f"TC * {ex['id']}.pdf"], {self.arquivo(ex): dados})[0]


_diagnosticos_feitos = set()


def capturar_documento(ctx, p, botao, aceita_html=True, pasta_erros=None, nome_diag=None, raiz=None):
    """Clica no botão do laudo e devolve o PDF, venha ele como download, resposta do site,
    aba nova, visualizador dentro da página ou depois de um assistente de impressão.
    aceita_html=False: não imprime página HTML (pode ser um aviso de laudo pendente).
    Se não vier, grava (uma vez por site) o diagnóstico da tela em _erros/_diagnostico <nome_diag>.txt."""
    antes = set(fontes_embutidas(p))
    novas, downloads = [], []
    cap = CapturaPdf(ctx, p).__enter__()  # respostas do site depois do clique

    def ao_baixar(d):
        downloads.append(d)

    def nova_pagina(pg):
        novas.append(pg)
        pg.on("download", ao_baixar)

    ctx.on("page", nova_pagina)
    p.on("download", ao_baixar)
    try:
        try:
            botao.click(timeout=5000)
        except Exception:
            botao.dispatch_event("click")  # ícone pequeno/escondido: clica pelo código
        dados, confirmou = None, 0
        for _ in range(80):  # até ~40 s
            p.wait_for_timeout(500)
            if downloads:
                dados = Path(downloads[0].path()).read_bytes()
                break
            for pg in novas:
                if pg.url and pg.url != "about:blank":
                    try:
                        pg.wait_for_load_state("domcontentloaded", timeout=10_000)
                    except Exception:
                        pass
                    if re.search(r"\.pdf|application/pdf", pg.url, re.I) or pg.url.startswith("blob:"):
                        dados = buscar_bytes(ctx, pg, pg.url)
                    else:
                        dados = pdf_embutido(ctx, pg)
                        if not dados:
                            pg.wait_for_timeout(2000)
                            dados = pdf_embutido(ctx, pg)
                        if not dados and aceita_html:  # laudo em HTML: imprime a própria página
                            pg.emulate_media(media="print")
                            dados = pg.pdf(format="A4", print_background=True)
                    break
            if dados:
                break
            dados = pdf_embutido(ctx, p, ignorar=antes)
            if dados:
                break
            dados = cap.procurar()
            if dados:
                break
            # assistente de impressão: confirma (Imprimir / Gerar / Visualizar / OK), nunca "enviar"
            if confirmou < 2:
                # em qualquer janela aberta de verdade (o Tzion tem janelas transparentes "abertas")
                ok = p.locator("[role=dialog], .modal, .k-window").get_by_role("button", name=re.compile(
                    r"imprimir|gerar|visualizar|baixar|download|pdf|^\s*ok\s*$|confirmar", re.I))
                ok = ok.filter(has_not_text=re.compile(r"enviar|e-?mail|whats|compartilh|share|sms", re.I))
                for k in range(min(ok.count(), 10)):
                    try:
                        if ok.nth(k).is_visible() and ok.nth(k).evaluate(JS_DA_PRA_VER):
                            clicar_firme(ok.nth(k), tempo=5000)
                            confirmou += 1
                            break
                    except Exception:
                        continue
        if not dados or not dados.startswith(b"%PDF"):
            if pasta_erros and nome_diag and nome_diag not in _diagnosticos_feitos:
                _diagnosticos_feitos.add(nome_diag)
                diagnostico_tela(pasta_erros, nome_diag, p, raiz=raiz,
                                 extra="o laudo não veio em PDF depois do clique\n\nrespostas do site:\n"
                                       + cap.resumo())
            raise RuntimeError("o laudo não abriu em PDF (diagnóstico gravado em _erros)")
        return dados
    finally:
        cap.__exit__(None, None, None)
        ctx.remove_listener("page", nova_pagina)
        p.remove_listener("download", ao_baixar)
        for pg in novas:
            try:
                pg.close()
            except Exception:
                pass
        try:
            p.keyboard.press("Escape")
        except Exception:
            pass


def _mascarar_caminho(url):
    """Só o caminho do endereço, sem números nem trechos que possam ser nome (para diagnóstico)."""
    from urllib.parse import urlsplit
    try:
        caminho = urlsplit(url).path
    except Exception:
        return "…"
    partes = []
    for parte in caminho.split("/"):
        parte = re.sub(r"\d", "#", parte)
        if len(parte) > 24 or "%" in parte or re.search(r"[A-Z]{3,}|[^\x00-\x7f]", parte):
            parte = "…"
        partes.append(parte)
    return "/".join(partes)[:120]


def _pdf_de_texto(corpo):
    """PDF escondido em base64 numa resposta de texto/JSON (começa com JVBERi0, que é "%PDF-")."""
    m = re.search(rb"JVBERi0[A-Za-z0-9+/=\\]{60,}", corpo)
    if not m:
        return None
    b64 = m.group(0).replace(b"\\/", b"/").replace(b"\\n", b"").replace(b"\\r", b"").replace(b"\\", b"")
    try:
        dados = base64.b64decode(b64 + b"=" * (-len(b64) % 4))
    except Exception:
        return None
    return dados if dados.startswith(b"%PDF") else None


class CapturaPdf:
    """Escuta o navegador enquanto um laudo é aberto e acha o PDF por onde ele vier:
    download, resposta do site (inclusive PDF em base64 dentro de JSON), aba nova,
    visualizador dentro da página ou de um quadro (iframe/embed/object, blob:, ?file=)."""

    TIPOS_IGNORADOS = {"image", "stylesheet", "script", "font", "media", "websocket", "manifest"}

    def __init__(self, ctx, pagina):
        self.ctx, self.p = ctx, pagina
        self.respostas, self.downloads, self.novas = [], [], []
        self.pedidos = set()   # pedidos feitos ao site depois que a escuta começou
        self.vistas = 0
        self.antes = set()

    def __enter__(self):
        self.antes = set(fontes_embutidas(self.p))  # visíveis antes do clique não contam
        self.ctx.on("request", self._pedido)
        self.ctx.on("response", self._resposta)
        self.ctx.on("page", self._pagina)
        self.p.on("download", self._baixou)
        return self

    def __exit__(self, *erro):
        for alvo, evento, funcao in ((self.ctx, "request", self._pedido), (self.ctx, "response", self._resposta),
                                     (self.ctx, "page", self._pagina), (self.p, "download", self._baixou)):
            try:
                alvo.remove_listener(evento, funcao)
            except Exception:
                pass
        for pg in self.novas:
            try:
                pg.close()
            except Exception:
                pass
        return False

    def _pedido(self, req):
        self.pedidos.add(req)

    def _resposta(self, r):
        # resposta de pedido feito antes (por exemplo, o laudo de outro atendimento que ainda
        # estava carregando) nunca conta: poderia ser de outro paciente
        if r.request in self.pedidos:
            self.respostas.append(r)

    def _baixou(self, d):
        self.downloads.append(d)

    def _pagina(self, pg):
        self.novas.append(pg)
        pg.on("download", self._baixou)

    def _da_resposta(self, r):
        try:
            if r.request.resource_type in self.TIPOS_IGNORADOS:
                return None
            h = r.headers
            tipo = (h.get("content-type") or "").lower()
            disp = (h.get("content-disposition") or "").lower()
        except Exception:
            return None
        e_pdf = "pdf" in tipo or ".pdf" in disp or "octet-stream" in tipo or "attachment" in disp
        e_texto = "json" in tipo or "text/plain" in tipo or "xml" in tipo
        if not (e_pdf or e_texto):
            return None
        try:
            corpo = r.body()
        except Exception:
            corpo = b""
        if e_pdf:
            i = corpo.find(b"%PDF", 0, 1024)
            if i >= 0:
                return corpo[i:]
            if not corpo and r.request.method == "GET":
                return buscar_bytes(self.ctx, self.p, r.url)
            return _pdf_de_texto(corpo[:80_000_000])
        return _pdf_de_texto(corpo[:80_000_000])

    def procurar(self):
        if self.downloads:
            try:
                dados = Path(self.downloads[0].path()).read_bytes()
                if dados.startswith(b"%PDF"):
                    return dados
            except Exception:
                pass
            self.downloads.pop(0)
        while self.vistas < len(self.respostas):
            r = self.respostas[self.vistas]
            self.vistas += 1
            dados = self._da_resposta(r)
            if dados:
                return dados
        for pg in list(self.novas):
            try:
                url = pg.url or ""
                if not url or url == "about:blank":
                    continue
                if re.search(r"\.pdf|application/pdf", url, re.I) or url.startswith(("blob:", "data:")):
                    dados = buscar_bytes(self.ctx, pg, url)
                else:
                    dados = pdf_embutido(self.ctx, pg)
                if dados:
                    return dados
            except Exception:
                pass
        dados = pdf_embutido(self.ctx, self.p, ignorar=self.antes)
        if dados:
            return dados
        for fr in self.p.frames[1:]:  # quadro visível que navegou direto para um PDF ou blob
            url = fr.url or ""
            if not (url.startswith(("blob:", "data:application/pdf"))
                    or re.search(r"\.pdf\b|application/pdf", url, re.I)):
                continue
            try:
                if not fr.frame_element().is_visible():
                    continue  # quadro de uma janela de laudo já fechada
            except Exception:
                continue
            dados = buscar_bytes(self.ctx, self.p, url)
            if dados:
                return dados
        return None

    def esperar(self, segundos):
        fim = datetime.now() + timedelta(seconds=segundos)
        while True:
            dados = self.procurar()
            if dados or datetime.now() >= fim:
                return dados
            self.p.wait_for_timeout(500)

    def resumo(self):
        """Lista o que o site mandou (só tipo e caminho mascarado), para o diagnóstico."""
        linhas = []
        for r in self.respostas:
            try:
                if r.request.resource_type in self.TIPOS_IGNORADOS:
                    continue
                h = r.headers
                linhas.append(f"{r.request.method} {r.request.resource_type} {_mascarar_caminho(r.url)} -> "
                              f"{r.status} {(h.get('content-type') or '?').split(';')[0]} "
                              f"{h.get('content-length') or '?'} bytes")
            except Exception:
                continue
        linhas += [f"aba nova: {_mascarar_caminho(pg.url)}" for pg in self.novas]
        linhas += [f"quadro: {_mascarar_caminho(fr.url)}" for fr in self.p.frames[1:]]
        return "\n".join(linhas[-60:]) or "(nenhuma)"


JS_SO_O_ELEMENTO = r"""(el) => {
    let alvo = el.querySelector('.modal-content') || el;
    alvo.setAttribute('data-pwimprimir', '1');
    const st = document.createElement('style');
    st.id = 'pw-imprimir';
    st.textContent = `body, body * { visibility: hidden !important; }
        [data-pwimprimir], [data-pwimprimir] * { visibility: visible !important; }
        [data-pwimprimir] { position: absolute !important; left: 0 !important; top: 0 !important;
            width: 100% !important; max-height: none !important; overflow: visible !important;
            transform: none !important; box-shadow: none !important; margin: 0 !important; }
        html, body, .modal, .modal-dialog { overflow: visible !important; height: auto !important; }`;
    document.head.appendChild(st);
}"""


def imprimir_elemento(p, elemento, marcas=()):
    """PDF só com o conteúdo de uma janela que mostra o laudo em texto (sem PDF por trás).
    Não imprime janela vazia, só com cabeçalho, com visualizador de PDF, nem janela que
    não mostra nenhuma das marcas (nº do atendimento ou nascimento): pode ser outro aviso."""
    try:
        info = elemento.evaluate("""e => ({texto: (e.innerText || '').replace(/\\s+/g, ' ').trim(),
            pdf: e.querySelectorAll('iframe, embed, object, canvas').length})""")
        if info["pdf"] or len(info["texto"]) < 400:
            return None
        if marcas and not any(m and m.upper() in info["texto"].upper() for m in marcas):
            return None
        elemento.evaluate(JS_SO_O_ELEMENTO)
        p.emulate_media(media="screen")
        return p.pdf(format="A4", print_background=True,
                     margin={"top": "10mm", "bottom": "10mm", "left": "8mm", "right": "8mm"})
    except Exception:
        return None
    finally:
        try:
            p.emulate_media(media="null")
            p.evaluate("""() => { const s = document.getElementById('pw-imprimir'); if (s) s.remove();
                document.querySelectorAll('[data-pwimprimir]').forEach(e => e.removeAttribute('data-pwimprimir')); }""")
        except Exception:
            pass


def buscar_bytes(ctx, pagina, url):
    dados = b""
    if not url.startswith("blob:"):
        try:
            dados = ctx.request.get(url, timeout=TEMPO_LIMITE_MS).body()
        except Exception:
            dados = b""
    if not dados.startswith(b"%PDF"):
        for fr in pagina.frames:
            try:
                dados = base64.b64decode(fr.evaluate(JS_BAIXAR_NA_PAGINA, url))
            except Exception:
                continue
            if dados.startswith(b"%PDF"):
                break
    return dados if dados.startswith(b"%PDF") else None


def fontes_embutidas(pagina):
    """Endereços de iframe/embed/object visíveis na página e dentro dos seus quadros."""
    fontes = []
    for fr in pagina.frames:
        try:
            fontes += fr.evaluate("""() => [...document.querySelectorAll('iframe, embed, object')]
                .filter(e => e.offsetParent !== null || e.getClientRects().length)
                .map(e => e.src || e.data || e.getAttribute('src') || e.getAttribute('data') || '')
                .filter(Boolean)""")
        except Exception:
            continue
    return list(dict.fromkeys(fontes))


def pdf_embutido(ctx, pagina, ignorar=()):
    """PDF mostrado dentro da página (iframe/embed/object), inclusive via visualizador ?file=.
    Fontes que já estavam na tela antes do clique (ignorar) não contam."""
    from urllib.parse import unquote, urljoin
    for fonte in fontes_embutidas(pagina):
        if fonte in ignorar:
            continue
        urls = [fonte]
        m = re.search(r"[?&#]file=([^&#]+)", fonte)
        if m:
            urls.insert(0, urljoin(fonte, unquote(m.group(1))))
        for url in urls:
            if url.startswith("about:"):
                continue
            dados = buscar_bytes(ctx, pagina, url)
            if dados:
                return dados
    return None


# ============================================================ IMAGENS: DIS (ANIMATI PACS)
JS_LINHAS_DIS = r"""() => {
    const norm = s => (s || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
                                 .replace(/\s+/g, ' ').trim().toUpperCase();
    const linhas = [];
    document.querySelectorAll('[data-pwdis]').forEach(e => e.removeAttribute('data-pwdis'));
    document.querySelectorAll('tbody tr').forEach((tr, k) => {
        const tds = [...tr.children].filter(c => c.tagName === 'TD');
        if (tds.length < 6 || tr.offsetParent === null) return;
        const txt = tds.map(td => (td.innerText || '').replace(/\s+/g, ' ').trim());
        const iData = txt.findIndex(t => /^\d{2}\/\d{2}\/\d{4}\s+\d{1,2}:\d{2}/.test(t));
        let iNome = txt.findIndex(t => /[♀♂]\s*\d+\s*$/.test(t));
        if (iNome < 0) iNome = iData - 2;
        if (iData < 0 || iNome < 0) return;
        const m = txt[iNome].match(/^(.*?)\s*[♀♂]?\s*(\d+)?\s*$/);
        const link = [...tr.querySelectorAll('a, button, span')]
            .find(e => /baixar\s+laudo/i.test(e.innerText || ''));
        tr.setAttribute('data-pwdis', String(k));
        linhas.push({
            k, id: (txt[iNome - 1] || '').match(/^\d+$/) ? txt[iNome - 1] : '',
            nome: norm(m ? m[1] : txt[iNome]), idade: m && m[2] ? parseInt(m[2], 10) : null,
            quando: txt[iData], mod: txt[iData + 1] || '', descricao: txt[iData + 2] || '',
            laudado: !!link,
        });
    });
    return linhas;
}"""

TIPOS_IMAGEM = [("MR", "RM"), ("CT", "TC"), ("US", "USG"), ("CR", "RX"), ("DX", "RX"), ("MG", "MAMO")]


class Dis:
    """TC, USG e RM do DIS Centro de Diagnóstico (Animati PACS)."""
    nome = "Imagem DIS"

    def __init__(self, ctx, usuario, senha):
        self.ctx = ctx
        self.page = ctx.new_page()
        self.usuario = usuario
        self.senha = senha

    def na_tela_de_login(self):
        return senhas_na_tela(self.page) > 0

    def login(self):
        p = self.page
        p.goto(IMG2_URL, wait_until="domcontentloaded")
        p.wait_for_timeout(1500)
        if not self.na_tela_de_login():
            return
        p.locator("xpath=(//input[@type='password'])[1]/preceding::input"
                  "[not(@type='hidden') and not(@type='checkbox') and not(@type='radio')][1]"
                  ).fill(self.usuario)
        campo_senha(p).fill(self.senha)
        botao = p.get_by_role("button", name=re.compile(r"Acessar|Entrar", re.I))
        if botao.count():
            botao.first.click()
        else:
            campo_senha(p).press("Enter")
        p.wait_for_load_state("domcontentloaded")
        p.wait_for_timeout(2500)
        if self.na_tela_de_login():
            raise RuntimeError("o DIS não aceitou o login (se a senha mudou, use Trocar senha na janela)")

    def campo_paciente(self):
        return self.page.locator(
            "xpath=//*[starts-with(normalize-space(text()),'Paciente')]/following::input[1]")

    def buscar(self, termo):
        p = self.page
        if self.na_tela_de_login():
            self.login()
        campo = self.campo_paciente().first
        campo.wait_for(timeout=TEMPO_LIMITE_MS)
        campo.fill(termo)
        p.evaluate("() => document.querySelectorAll('[data-pwdis]').forEach(e => e.removeAttribute('data-pwdis'))")
        p.get_by_role("button", name=re.compile(r"Buscar exames", re.I)).first.click()
        try:
            p.wait_for_load_state("networkidle", timeout=15_000)
        except Exception:
            pass
        p.wait_for_timeout(1500)
        return p.evaluate(JS_LINHAS_DIS)

    def casar(self, pac, linhas):
        limite = datetime.now() - timedelta(days=DIAS_IMAGENS)
        achados = []
        for lin in linhas:
            m = re.search(r"(\d{2})/(\d{2})/(\d{4})\s+(\d{1,2}):(\d{2})", lin["quando"])
            if not m or not nome_bate(lin["nome"], pac["nome"], bool(pac.get("nasc"))):
                continue
            quando = datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)),
                              int(m.group(4)), int(m.group(5)))
            if quando < limite:
                continue
            idade = lin["idade"]
            if pac.get("nasc") and isinstance(idade, int) and \
                    min(abs(idade_em(pac["nasc"], d) - idade) for d in (quando.date(), date.today())) > 0:
                continue  # homônimo: idade diferente
            tipo = next((t for cod, t in TIPOS_IMAGEM if cod in lin["mod"].upper()), "IMAGEM")
            achados.append({"id": lin["id"], "quando": quando, "laudado": lin["laudado"],
                            "tipo": tipo, "descricao": lin["descricao"]})
        return achados

    def exames(self, pac):
        """Busca pelo primeiro nome; se não achar, pelo último sobrenome (cobre erro no primeiro nome)."""
        partes = [x for x in sem_acento(pac["nome"]).split() if x not in PARTICULAS]
        termos = [partes[0]] + ([partes[-1]] if len(partes) > 1 and pac.get("nasc") else [])
        for termo in termos:
            achados = self.casar(pac, self.buscar(termo))
            if achados:
                for a in achados:
                    a["termo"] = termo
                return achados
        return []

    def arquivo(self, ex):
        desc = limpar_nome(re.sub(r"^\s*[A-Z]{2,4}\s*-\s*", "", ex["descricao"]))[:40].strip()
        return f"{ex['tipo']} {ex['quando']:%d-%m-%Y %H%M} {desc} DIS.pdf".replace("  ", " ")

    def baixar(self, pac, pasta, ex):
        p = self.page
        linhas = self.buscar(ex["termo"])
        alvo = [l for l in linhas if ex["quando"].strftime("%d/%m/%Y %H:%M") in l["quando"]
                and nome_bate(l["nome"], pac["nome"], bool(pac.get("nasc")))
                and l["descricao"] == ex["descricao"]]
        if not alvo:
            raise RuntimeError("exame não apareceu na lista")
        linha = p.locator(f"tr[data-pwdis='{alvo[0]['k']}']")
        botao = linha.get_by_text(re.compile(r"Baixar\s+laudo", re.I)).first
        dados = capturar_documento(self.ctx, p, botao)
        nome = self.arquivo(ex)
        antigo = f"{ex['tipo']} {ex['quando']:%d-%m-%Y %H%M} DIS.pdf"  # nome da versão anterior do programa
        return substituir(pasta, [nome, antigo], {nome: dados})[0]


def etapa_imagens(fontes, pac, pasta):
    """Todos os exames de imagem da última semana; os ainda sem laudo vão para o resumo."""
    res = {"imagens": 0, "sem_laudo": [], "falhas": []}
    rotulo = nome_curto(pac["nome"])
    ja = 0
    for fonte in fontes:
        try:
            exames = com_nova_tentativa(fonte, lambda: fonte.exames(pac))
        except Exception as e:
            msg = str(e).splitlines()[0][:150]
            res["falhas"].append((rotulo, f"imagem ({fonte.nome}): {msg}"))
            print(f"    imagem ({fonte.nome}): FALHOU na busca ({msg})")
            continue
        if not exames:
            print(f"    imagem ({fonte.nome}): " + (getattr(fonte, "resumo", None) or "nenhum exame da última semana"))
        for ex in exames:
            quando = f"{ex.get('tipo', 'TC')} de {ex['quando']:%d/%m %H:%M} ({fonte.nome})"
            if ex["laudado"] is False:
                res["sem_laudo"].append(f"{rotulo} ({quando})")
                print(f"    imagem: {quando} ainda sem laudo")
                continue
            if (pasta / fonte.arquivo(ex)).exists():
                ja += 1
                continue  # já baixada antes
            try:
                com_nova_tentativa(fonte, lambda: fonte.baixar(pac, pasta, ex))
                res["imagens"] += 1
                print(f"    imagem: {quando} salva")
                novidade(rotulo, f"imagem: {quando} com laudo")
            except Exception as e:
                msg = str(e).splitlines()[0][:150]
                if ex["laudado"] is None:
                    res["sem_laudo"].append(f"{rotulo} ({quando}, não consegui abrir o laudo)")
                    print(f"    imagem: {quando} não abriu, talvez ainda sem laudo ({msg})")
                else:
                    res["falhas"].append((rotulo, f"imagem: {quando}: {msg}"))
                    print(f"    imagem: {quando} FALHOU ({msg})")
    if ja and not (res["imagens"] or res["sem_laudo"] or res["falhas"]):
        print(f"    imagem: nada novo ({ja} exame(s) já baixado(s) antes)")
    return res


# ============================================================ PACOTE DA ATUALIZAÇÃO (CRUE)
def data_do_arquivo(arq):
    m = re.search(r"(\d{2})-(\d{2})-(\d{4})(?: (\d{2})(\d{2}))?", arq.name)
    if not m:
        return datetime.min
    try:
        return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)),
                        int(m.group(4) or 0), int(m.group(5) or 0))
    except ValueError:
        return datetime.min


def montar_pacote(pasta, rotulo, reg):
    """Junta num PDF só: boletim SISREG de hoje + laudos de laboratório + exames de imagem
    (mais novos primeiro). Fica um pacote por pasta, trocado a cada execução.
    Só monta se o boletim de hoje já foi baixado. Devolve True se montou."""
    if reg.get("boletim") != date.today().isoformat():
        return False
    if "DEVOLV" in (reg.get("boletim_situacao") or ""):
        # boletim devolvido não vai para a CRUE (atualize no SISREG primeiro);
        # o pacote de outro dia também sai, para não ser enviado por engano
        for velho in pasta.glob("* ATUALIZACAO *.pdf"):
            try:
                velho.unlink()
            except OSError:
                pass
        return False
    boletins = sorted(a for a in pasta.glob("*SISREG*.pdf") if "DEVOLVIDO" not in a.name)
    if not boletins:
        return False
    try:
        from pypdf import PdfWriter
    except ImportError:
        raise RuntimeError("falta instalar o pypdf (rode o instalar.bat de novo)")
    todos = [a for a in pasta.glob("*.pdf") if not a.name.startswith("~")]
    labs = sorted((a for a in todos if a.name.startswith("LAB ")), key=data_do_arquivo, reverse=True)
    imagens = sorted((a for a in todos if a not in labs and a not in boletins
                      and "ATUALIZACAO" not in a.name), key=data_do_arquivo, reverse=True)
    escritor, pulados = PdfWriter(), []
    for arq in boletins[:1] + labs + imagens:
        try:
            escritor.append(str(arq), outline_item=arq.stem)
        except Exception:
            pulados.append(arq.name)
    saida = io.BytesIO()
    escritor.write(saida)
    nome = f"{rotulo} ATUALIZACAO {date.today():%d-%m-%Y}.pdf"
    substituir(pasta, ["* ATUALIZACAO *.pdf"], {nome: saida.getvalue()})
    if pulados:
        print(f"    pacote CRUE de {rotulo}: não consegui juntar {', '.join(pulados)}")
    return True


# ============================================================ TRABALHO EM PARALELO
_contexto = threading.local()   # paciente que a linha de execução atual está tratando


def com_rotulo(rotulo, acao, *args):
    antes = getattr(_contexto, "rotulo", None)
    _contexto.rotulo = rotulo
    try:
        return acao(*args)
    finally:
        _contexto.rotulo = antes


class SaidaComRotulo:
    """Junta o que cada linha de execução escreve e solta linha por linha, com o nome do
    paciente na frente, para as mensagens dos sites não se misturarem."""

    def __init__(self, destino):
        self.destino = destino
        self.buffers = threading.local()
        self.trava = threading.Lock()

    def write(self, texto):
        if getattr(_contexto, "rotulo", None) is None and not getattr(self.buffers, "b", ""):
            with self.trava:  # sem paciente (ex.: a pergunta do console): sai na hora, sem esperar o fim da linha
                self.destino.write(texto)
                self.destino.flush()
            return len(texto)
        buf = getattr(self.buffers, "b", "") + texto
        *linhas, resto = buf.split("\n")
        self.buffers.b = resto
        if linhas:
            rotulo = getattr(_contexto, "rotulo", None)
            saida = "".join((f"  {rotulo} | {l.strip()}\n" if rotulo and l.strip() else l + "\n")
                            for l in linhas)
            with self.trava:
                self.destino.write(saida)
                self.destino.flush()
        return len(texto)

    def flush(self):
        pass


class Site:
    """Um site com navegador próprio na sua própria linha de execução.
    (O Playwright não deixa usar o mesmo navegador em linhas diferentes.)"""

    def __init__(self, nome):
        self.nome = nome
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix=nome)
        self.pw = self.nav = self.ctx = None

    def rodar(self, acao, *args):
        return self.executor.submit(acao, *args)

    def abrir(self):
        def _abrir():
            from playwright.sync_api import sync_playwright
            self.pw = sync_playwright().start()
            self.nav = abrir_navegador(self.pw)
            self.ctx = self.nav.new_context(viewport={"width": 1300, "height": 900}, locale="pt-BR",
                                            accept_downloads=True)
            self.ctx.set_default_timeout(TEMPO_LIMITE_MS)
        return self.rodar(_abrir)

    def fechar(self):
        def _fechar():
            for coisa in (self.nav, self.pw):
                try:
                    coisa.close() if coisa is self.nav else coisa.stop()
                except Exception:
                    pass
        try:
            self.rodar(_fechar).result(timeout=60)
        except Exception:
            pass
        self.executor.shutdown(wait=False)


# ============================================================ PRINCIPAL
def abrir_navegador(pw):
    caminho = os.environ.get("NAVEGADOR")
    if caminho:
        return pw.chromium.launch(executable_path=caminho, headless=True)
    try:
        return pw.chromium.launch(channel="chrome", headless=True)
    except Exception:
        return pw.chromium.launch(headless=True)


ARQ_CENSO = "_censo.json"


def guardar_censo(pacientes):
    """Guarda (só neste computador, junto das pastas) o último censo lido, para a
    execução automática do meio-dia, quando ninguém copiou o censo."""
    if nuvem_da_pasta(PASTA_BASE):
        return   # pasta na nuvem: nada de paciente é gravado lá
    PASTA_BASE.mkdir(parents=True, exist_ok=True)
    dados = {"lido": datetime.now().isoformat(timespec="minutes"),
             "pacientes": [{"nome": p["nome"], "sisreg": p["sisreg"],
                            "nasc": p["nasc"].isoformat() if p.get("nasc") else ""} for p in pacientes]}
    arq = PASTA_BASE / ARQ_CENSO
    tmp = arq.with_suffix(".tmp")
    tmp.write_text(json.dumps(dados, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, arq)


def censo_guardado():
    """Último censo lido, se não for velho demais. Devolve (pacientes, quando) ou ([], None)."""
    try:
        dados = json.loads((PASTA_BASE / ARQ_CENSO).read_text(encoding="utf-8"))
        lido = datetime.fromisoformat(dados["lido"])
    except Exception:
        return [], None
    if datetime.now() - lido > timedelta(hours=HORAS_CENSO_SALVO):
        return [], lido
    pacientes = [{"nome": p["nome"], "sisreg": p["sisreg"],
                  "nasc": date.fromisoformat(p["nasc"]) if p.get("nasc") else None}
                 for p in dados.get("pacientes", [])]
    return pacientes, lido


def carregar_pacientes(texto=None, usar_guardado=False):
    pasta_script = Path(__file__).resolve().parent
    arq_lista = pasta_script / "lista.txt"
    if texto is None:
        texto = ler_area_transferencia()
    pacientes = extrair_pacientes(texto.lstrip("\ufeff")) if texto else []
    origem = "censo copiado"
    if not pacientes and usar_guardado:
        pacientes, lido = censo_guardado()
        if pacientes:
            origem = f"último censo lido, de {lido:%d/%m às %H:%M}"
        elif lido:
            print(f"O último censo lido é de {lido:%d/%m às %H:%M}, velho demais para usar.")
    if not pacientes and arq_lista.exists():
        bruto = arq_lista.read_bytes()
        try:
            texto_lista = bruto.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto_lista = bruto.decode("cp1252", errors="replace")
        pacientes = extrair_pacientes(texto_lista)
        origem = "lista.txt"
    if pacientes and not origem.startswith("último"):
        try:
            guardar_censo(pacientes)
        except Exception:
            pass
    return pacientes, origem


def escolher_no_console(itens):
    """Mostra a lista numerada e devolve os números escolhidos (1, 2, ...)."""
    for k, item in enumerate(itens, 1):
        print(f"  {k}) {item}")
    r = input("Quais quer baixar? Digite os números (ex: 1,3), T para todos, "
              "ou só Enter para nenhum: ").strip().upper()
    if r == "T":
        return list(range(1, len(itens) + 1))
    return [int(x) for x in re.findall(r"\d+", r) if 1 <= int(x) <= len(itens)]


def main():
    args = set(sys.argv[1:])
    if "--trocar-senha" in args:
        print("   ".join(f"{k}) {nome}" for k, (_, nome) in enumerate(SISTEMAS, 1)))
        r = input("Qual senha quer trocar? ").strip()
        if r.isdigit() and 1 <= int(r) <= len(SISTEMAS):
            servico, nome = SISTEMAS[int(r) - 1]
            obter_credenciais(servico, nome, trocar=True)
        print("Pronto.")
        return
    if not termo_aceito() and not aceitar_termo_no_console():
        print("Termo não aceito: nada foi feito.")
        return
    executar("--so-exames" not in args, "--so-boletins" not in args)


def tarefa_boletim(sis, pac, pasta, reg, pastas, pasta_erros, n):
    """Boletim SISREG de um paciente (roda no navegador do SISREG). Devolve o resumo parcial."""
    rotulo = nome_curto(pac["nome"])
    res = {"boletins": 0, "boletins_antes": 0, "devolvidos": [], "falhas": [], "conferir": []}
    hoje = date.today().isoformat()
    # boletim normal de hoje: não pesquisa de novo. DEVOLVIDO de hoje: pesquisa a cada
    # execução para ver se já foi atualizado (aí o devolvido sai e entra o novo).
    devolvido_hoje = (reg.get("boletim") == hoje and "DEVOLV" in (reg.get("boletim_situacao") or "")
                      and any(pasta.glob("*DEVOLVIDO*SISREG*.pdf")))
    if (reg.get("boletim") == hoje and not devolvido_hoje
            and any(a for a in pasta.glob("*SISREG*.pdf") if "DEVOLVIDO" not in a.name)):
        res["boletins_antes"] += 1
        print("    boletim: já baixado hoje")
        return res
    for tentativa in (1, 2):
        try:
            situacao, linha = sis.pesquisar(pac["sisreg"])
            if situacao is not None:
                with TRAVA_DADOS:
                    antes, reg["situacao"] = reg.get("situacao"), situacao
                if antes and antes != situacao:
                    novidade(rotulo, f"boletim mudou de {antes} para {situacao}")
            if situacao is None:
                res["falhas"].append((rotulo, "boletim não encontrado no SISREG"))
                print("    boletim: NÃO ENCONTRADO")
            elif "DEVOLV" in situacao and devolvido_hoje:
                res["devolvidos"].append(rotulo)
                res["boletins_antes"] += 1
                print("    boletim: DEVOLVIDO (já baixado hoje), atualize no SISREG")
            else:
                devolvido = "DEVOLV" in situacao
                era_devolvido = any(pasta.glob("*DEVOLVIDO*SISREG*.pdf"))
                nome = f"{rotulo} DEVOLVIDO SISREG.pdf" if devolvido else f"{rotulo} SISREG.pdf"
                # substitui qualquer *SISREG*.pdf da pasta: o devolvido some quando entra o novo
                confere = sis.salvar_boletim(linha, pasta / nome, pac["sisreg"])
                res["boletins"] += 1
                with TRAVA_DADOS:
                    reg["boletim"] = hoje
                    reg["boletim_situacao"] = situacao
                pastas.salvar()
                if devolvido:
                    res["devolvidos"].append(rotulo)
                    print("    boletim: DEVOLVIDO, salvo como devolvido (atualize no SISREG)")
                elif era_devolvido:
                    print(f"    boletim: salvo ({situacao}); o devolvido foi apagado")
                    novidade(rotulo, "boletim devolvido apagado, entrou o atualizado")
                else:
                    print(f"    boletim: salvo ({situacao})")
                if not confere:
                    res["conferir"].append(rotulo)
                    print("    boletim: o número SISREG não aparece no PDF: confira")
            return res
        except Exception as e:
            if tentativa == 1:
                try:
                    sis.login()
                except Exception:
                    pass
                continue
            msg = str(e).splitlines()[0][:150]
            res["falhas"].append((rotulo, f"boletim: {msg}"))
            print(f"    boletim: FALHOU ({msg})")
            pasta_erros.mkdir(exist_ok=True)
            try:
                sis.page.screenshot(path=str(pasta_erros / f"sisreg {n}.png"), full_page=True)
            except Exception:
                pass
            if not getattr(sis, "diag_feito", False):
                try:
                    sis.diagnostico(pasta_erros / "_diagnostico.txt")
                    sis.diag_feito = True
                except Exception:
                    pass
    return res


def foto_do_erro(fonte, pasta_erros, n):
    pasta_erros.mkdir(exist_ok=True)
    try:
        fonte.page.screenshot(path=str(pasta_erros / f"{fonte.nome} {n}.png"), full_page=True)
    except Exception:
        pass


def _rodar_sites(pacientes, pastas, pasta_erros, cred, fazer_boletim, fazer_exames, juntar, sites, andamento):
    """Cada site num navegador próprio, todos ao mesmo tempo:
    SISREG, os dois laboratórios (juntos, por causa da regra dos 3 últimos) e cada site de imagem."""
    # pastas de todos antes de começar (os sites mexem nelas ao mesmo tempo)
    fila = []
    for n, pac in enumerate(pacientes, 1):
        pasta = pastas.do_paciente(pac)
        fila.append((n, pac, pasta, pastas.dados[pac["sisreg"]]))

    def preparar(classe, servico, nome_site):
        if not cred.get(servico):
            return None
        site = Site(nome_site)
        sites.append(site)
        return site, classe, cred[servico]

    planos = []
    if fazer_boletim:
        planos.append(("sisreg", preparar(None, SERVICO_SISREG, "SISREG")))
    if fazer_exames:
        planos += [("lab", preparar(LaborClinico, SERVICO_LAB1, "Labor")),
                   ("lab", preparar(ResultNet, SERVICO_LAB2, "LabMunicipal")),
                   ("imagem", preparar(Tzion, SERVICO_TC1, "Tzion")),
                   ("imagem", preparar(Dis, SERVICO_IMG2, "DIS"))]
    planos = [(tipo, pl) for tipo, pl in planos if pl]

    # abre os navegadores e entra em todos os sites ao mesmo tempo
    aberturas = {site: site.abrir() for _, (site, _, _) in planos}

    def entrar(site, classe, c):
        aberturas[site].result()  # se o navegador não abriu, mostra o motivo verdadeiro
        obj = Sisreg(site.ctx.new_page(), *c) if classe is None else classe(site.ctx, *c)
        obj.site = site
        obj.pasta_erros = pasta_erros
        obj.login()
        return obj

    logins = [(tipo, site, site.rodar(entrar, site, classe, c)) for tipo, (site, classe, c) in planos]
    print("Entrando nos sistemas (todos ao mesmo tempo)...")
    sis, labs, imagens = None, [], []
    for tipo, site, futuro in logins:
        nome = {"SISREG": "SISREG", "Labor": "Labor Clínico", "LabMunicipal": "Lab. Municipal",
                "Tzion": "Tomografia ICDM", "DIS": "Imagem DIS"}[site.nome]
        try:
            obj = futuro.result()
        except Exception as e:
            msg = str(e).splitlines()[0][:200]
            print(f"  {nome}: {msg}")
            o_que = {"sisreg": "nenhum boletim baixado", "lab": "nenhum exame dele baixado",
                     "imagem": "nenhum exame de imagem dele baixado"}[tipo]
            juntar({"falhas": [(nome, f"login falhou, {o_que} ({msg})")]})
            continue
        print(f"  {nome}: entrou")
        if tipo == "sisreg":
            sis = obj
        elif tipo == "lab":
            labs.append(obj)
        else:
            imagens.append(obj)

    # andamento: cada (site, paciente) é um passo
    etapas = (1 if sis else 0) + (1 if labs else 0) + len(imagens)
    total = max(1, etapas * len(fila))
    feitos = [0]
    trava = threading.Lock()

    def passo(texto):
        with trava:
            feitos[0] += 1
            k = feitos[0]
        if andamento:
            andamento(k, total, texto)

    futuros = []
    if sis:
        def boletim(n, pac, pasta, reg):
            try:
                juntar(tarefa_boletim(sis, pac, pasta, reg, pastas, pasta_erros, n))
            finally:
                passo(f"{nome_curto(pac['nome'])}: boletim")
        futuros += [sis.site.rodar(com_rotulo, nome_curto(pac["nome"]), boletim, n, pac, pasta, reg)
                    for n, pac, pasta, reg in fila]

    for fonte in imagens:
        def imagem(fonte, n, pac, pasta):
            try:
                parcial = etapa_imagens([fonte], pac, pasta)
                juntar(parcial)
                if parcial["falhas"]:
                    foto_do_erro(fonte, pasta_erros, n)
            except Exception as e:
                msg = str(e).splitlines()[0][:150]
                juntar({"falhas": [(nome_curto(pac["nome"]), f"imagem ({fonte.nome}): {msg}")]})
                print(f"    imagem ({fonte.nome}): FALHOU ({msg})")
            finally:
                passo(f"{nome_curto(pac['nome'])}: {fonte.nome}")
        futuros += [fonte.site.rodar(com_rotulo, nome_curto(pac["nome"]), imagem, fonte, n, pac, pasta)
                    for n, pac, pasta, _ in fila]

    pendencias = []
    coordenador = None
    if labs:
        # um "coordenador" por paciente (3 ao mesmo tempo) manda o trabalho para os dois laboratórios
        coordenador = ThreadPoolExecutor(max_workers=3, thread_name_prefix="labs")

        def exames(n, pac, pasta, reg):
            try:
                pend, parcial = etapa_exames(labs, pac, pasta, reg)
                pastas.salvar()
                with trava:
                    pendencias.append((n, pend))
                juntar(parcial)
                if parcial["falhas"]:
                    for lab in labs:
                        lab.site.rodar(foto_do_erro, lab, pasta_erros, n).result()
            except Exception as e:
                msg = str(e).splitlines()[0][:150]
                juntar({"falhas": [(nome_curto(pac["nome"]), f"exames: {msg}")]})
                print(f"    exames: FALHOU ({msg})")
            finally:
                passo(f"{nome_curto(pac['nome'])}: laboratórios")
        futuros += [coordenador.submit(com_rotulo, nome_curto(pac["nome"]), exames, n, pac, pasta, reg)
                    for n, pac, pasta, reg in fila]

    for futuro in futuros:
        try:
            futuro.result()
        except Exception as e:
            print(f"  erro inesperado: {str(e).splitlines()[0][:150]}")
    if coordenador:
        coordenador.shutdown(wait=True)
    pastas.salvar()
    pendencias.sort(key=lambda x: x[0])  # na ordem do censo
    return [p for _, lista in pendencias for p in lista], labs


def _exames_antigos(pendencias, labs, pastas, escolher, juntar):
    """Exames com mais de 5 dias: você escolhe quais baixar."""
    if not (labs and pendencias):
        return
    print("\n======= EXAMES COM MAIS DE %d DIAS (não baixados) =======" % DIAS_AUTOMATICO)
    itens = [f"{nome_curto(pac['nome'])}: pedido de {ped['entrada']:%d/%m/%Y} "
             f"({idade} dias, {ped['fonte'].nome})" for pac, _, ped, idade in pendencias]
    escolhidos = escolher(itens)
    if escolhidos is None:  # execução automática: ninguém para responder
        for item in itens:
            print(f"  {item}")
        print("  Ficam para você escolher quando rodar pela janela.")
        return
    if not escolhidos:
        print("  nenhum escolhido para baixar")
    for k, (pac, _, ped, _) in enumerate(pendencias, 1):
        if k not in escolhidos:  # você disse que não quer: não pergunta de novo
            registrar_exame(pastas.dados[pac["sisreg"]], ped["fonte"], ped, recusado=True)
    pastas.salvar()
    futuros = []
    for k in escolhidos:
        pac, pasta, ped, _ = pendencias[k - 1]
        lab = ped["fonte"]
        def baixar(lab=lab, pac=pac, pasta=pasta, ped=ped):
            return com_nova_tentativa(lab, lambda: lab.baixar_pedido(pac, pasta, ped))
        futuros.append((k, pac, ped, lab, no_site(lab, baixar)))
    for k, pac, ped, lab, futuro in futuros:
        try:
            salvos, falhas = futuro.result()
            if salvos and not falhas:
                registrar_exame(pastas.dados[pac["sisreg"]], lab, ped)
                pastas.salvar()
            juntar({"exames": len(salvos)})
            print(f"  {itens[k - 1]}: salvo ({len(salvos)} laudo(s))" if salvos
                  else f"  {itens[k - 1]}: sem resultado")
        except OutroPaciente:
            print(f"  {itens[k - 1]}: não era este paciente (data de nascimento diferente)")
        except Exception as e:
            print(f"  {itens[k - 1]}: FALHOU ({str(e).splitlines()[0][:150]})")


class JaRodando(Exception):
    """Outra execução (manual ou a do meio-dia) já está rodando."""


class Trava:
    """Impede duas execuções ao mesmo tempo (por exemplo, a automática do meio-dia
    começar enquanto você roda pela janela)."""

    def __init__(self):
        self.arq = PASTA_BASE / ARQ_TRAVA

    def __enter__(self):
        PASTA_BASE.mkdir(parents=True, exist_ok=True)
        for _ in range(2):
            try:
                fd = os.open(self.arq, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(fd, f"{os.getpid()}|{datetime.now().isoformat()}".encode())
                os.close(fd)
                return self
            except FileExistsError:
                try:
                    marcada = self.arq.stat().st_mtime
                    idade = datetime.now().timestamp() - marcada
                    pid = self.arq.read_text(encoding="utf-8", errors="replace").split("|")[0].strip()
                except OSError:
                    continue
                # quem marcou ainda está aberto? (janela fechada no meio ou computador
                # reiniciado deixam a marca para trás: essa não vale)
                # (marca de versão antiga, sem o número do programa, também não vale)
                vivo = processo_vivo(int(pid), desde=marcada) if pid.isdigit() else False
                if vivo and idade < HORAS_TRAVA * 3600:
                    raise JaRodando("o programa já está rodando (outra janela ou a execução do meio-dia). "
                                    "Espere terminar e tente de novo.")
                try:
                    self.arq.unlink()  # sobra de uma execução que caiu
                except OSError:
                    pass
        raise JaRodando("não consegui marcar que o programa está rodando")

    def __exit__(self, *_):
        soltar_trava()


ARQ_TRAVA = "_rodando.trava"


def processo_vivo(pid, desde=None):
    """O programa com esse número ainda está aberto neste computador? Se o Windows já deu
    o mesmo número a outro programa aberto depois da marca (desde), não conta."""
    if pid <= 0:
        return False
    if pid == os.getpid():
        return True
    if os.name == "nt":
        import ctypes
        k32 = ctypes.windll.kernel32
        h = k32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return k32.GetLastError() == 5  # acesso negado = existe (de outro usuário)
        try:
            codigo = ctypes.c_ulong()
            if k32.GetExitCodeProcess(h, ctypes.byref(codigo)) and codigo.value != 259:  # STILL_ACTIVE
                return False
            if desde is not None:
                tempos = [ctypes.c_ulonglong() for _ in range(4)]
                if k32.GetProcessTimes(h, *[ctypes.byref(t) for t in tempos]):
                    criado = (tempos[0].value - 116444736000000000) / 1e7  # FILETIME -> segundos
                    if criado > desde + 5:
                        return False  # outro programa com o número reaproveitado
            return True
        finally:
            k32.CloseHandle(h)
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except OSError:
        return True
    return True


def soltar_trava():
    """Apaga a marca de "rodando" se ela for desta execução (chamado também ao fechar a janela)."""
    arq = PASTA_BASE / ARQ_TRAVA
    try:
        dono = arq.read_text(encoding="utf-8", errors="replace").split("|")[0].strip()
    except OSError:
        return
    if not dono.isdigit() or int(dono) == os.getpid():  # marca antiga, sem número: também sai
        try:
            arq.unlink()
        except OSError:
            pass


def executar(fazer_boletim, fazer_exames, texto_censo=None, perguntar=None, escolher=None,
             abrir_pasta=True, automatico=False, andamento=None, so_sisreg=None):
    """Roda tudo. A janela (app_enfermaria.py) passa perguntar/escolher próprios;
    no console são usados input() e getpass. automatico=True (meio-dia): não pergunta
    nada, usa só senhas guardadas e o último censo lido. so_sisreg: número SISREG (ou lista
    de números) dos pacientes escolhidos; roda só eles e não apaga pasta de ninguém. Devolve o resumo."""
    if not termo_aceito():
        print("BLOQUEADO: o termo de uso ainda não foi aceito neste usuário do Windows. "
              "Abra o programa pelo atalho Enfermaria UPA e aceite o termo.")
        return None
    nuvem = nuvem_da_pasta(PASTA_BASE)
    if nuvem:
        print(f"BLOQUEADO: a pasta dos pacientes ({PASTA_BASE}) é copiada para fora deste computador "
              f"({nuvem}). Pela LGPD os PDFs dos pacientes ficam só aqui. Abra o programa pelo atalho "
              "Enfermaria UPA e clique em Mudar pasta para tirar a pasta da nuvem.")
        return None
    if automatico:
        perguntar = lambda sistema: None  # noqa: E731
        escolher = lambda itens: None  # noqa: E731
    with Trava():
        return _executar(fazer_boletim, fazer_exames, texto_censo, perguntar, escolher,
                         abrir_pasta, automatico, andamento, so_sisreg)


def _executar(fazer_boletim, fazer_exames, texto_censo, perguntar, escolher, abrir_pasta, automatico,
              andamento=None, so_sisreg=None):
    escolher = escolher or escolher_no_console
    pacientes, origem = carregar_pacientes(texto_censo, usar_guardado=automatico)
    if not pacientes:
        print("Não achei pacientes.\n"
              "Abra a planilha do censo, aba CENSO, aperte Ctrl+A e Ctrl+C e rode de novo.\n"
              "(ou escreva em lista.txt uma linha por paciente: NÚMERO NOME DD/MM/AAAA)")
        return
    if so_sisreg:
        escolhidos = {so_sisreg} if isinstance(so_sisreg, str) else set(so_sisreg)
        pacientes = [p for p in pacientes if p["sisreg"] in escolhidos]
        if not pacientes:
            print("Os pacientes escolhidos não estão mais no censo copiado.")
            return
        print(f"Só os escolhidos ({len(pacientes)}): " + ", ".join(nome_curto(p["nome"]) for p in pacientes) + ".")
    else:
        print(f"{len(pacientes)} paciente(s) pendente(s) encontrados ({origem}).")

    with _trava_novidades:
        _novidades.clear()
    pastas = Pastas(PASTA_BASE)
    pasta_erros = PASTA_BASE / "_erros"
    erros_apagados = limpar_erros(pasta_erros)
    cred = {}
    for servico, nome in SISTEMAS:
        if (servico == SERVICO_SISREG and fazer_boletim) or (servico != SERVICO_SISREG and fazer_exames):
            cred[servico] = obter_credenciais(servico, nome, perguntar=perguntar)
            if cred[servico] is None:
                if automatico:
                    print(f"{nome}: senha não guardada no computador, fica de fora. "
                          "Rode uma vez pela janela e marque Guardar.")
                else:
                    print(f"{nome}: sem usuário e senha, este sistema fica de fora hoje.")

    resumo = {"boletins": 0, "boletins_antes": 0, "pacotes": 0, "devolvidos": [], "falhas": [],
              "exames": 0, "conferir": [],
              "imagens": 0, "sem_laudo": [],
              "aguardando": [], "sem_exame": []}
    trava_resumo = threading.Lock()

    def juntar(parcial):
        with trava_resumo:
            for chave, valor in parcial.items():
                resumo[chave] += valor

    saida_original = sys.stdout
    sys.stdout = SaidaComRotulo(saida_original)
    sites = []
    try:
        pendencias, labs = _rodar_sites(pacientes, pastas, pasta_erros, cred, fazer_boletim, fazer_exames,
                                        juntar, sites, andamento)
        _exames_antigos(pendencias, labs, pastas, escolher, juntar)
    finally:
        for site in sites:
            site.fechar()
        sys.stdout = saida_original

    # ---------------------------------------- pacote da atualização diária (CRUE)
    for pac in pacientes:
        reg = pastas.dados.get(pac["sisreg"], {})
        pasta = PASTA_BASE / reg.get("pasta", "")
        if not reg.get("pasta") or not pasta.is_dir():
            continue
        try:
            if montar_pacote(pasta, nome_curto(pac["nome"]), reg):
                resumo["pacotes"] += 1
        except Exception as e:
            resumo["falhas"].append((nome_curto(pac["nome"]), f"pacote CRUE: {str(e).splitlines()[0][:150]}"))

    removidas = [] if so_sisreg else pastas.limpar_antigas()
    hoje_mudou, resumo["novidades"] = novidades_do_dia()  # novidades: só as desta execução

    print("\n=========== O QUE MUDOU HOJE ===========")
    if hoje_mudou:
        for hora, quem, texto in sorted(hoje_mudou, key=lambda x: (x[1], x[0])):  # por paciente
            print(f"  NOVO  {hora}  {quem}: {texto}")
    else:
        print("  nada novo hoje até agora")
    print("\n================ RESUMO ================")
    if fazer_boletim:
        print(f"Boletins salvos: {resumo['boletins']}   Já baixados hoje: {resumo['boletins_antes']}"
              f"   Devolvidos: {len(resumo['devolvidos'])}")
        for r in resumo["devolvidos"]:
            print(f"  DEVOLVIDO   {r} (salvo com DEVOLVIDO no nome; atualize no SISREG)")
        for r in resumo["conferir"]:
            print(f"  CONFERIR    {r} (número SISREG não aparece no boletim salvo)")
    if fazer_exames:
        print(f"Laudos de laboratório salvos: {resumo['exames']}")
        for r in resumo["aguardando"]:
            print(f"  SEM RESULTADO AINDA  {r}")
        for r in resumo["sem_exame"]:
            print(f"  SEM PEDIDO NO LAB    {r}")
        print(f"Exames de imagem salvos: {resumo['imagens']}")
        for r in resumo["sem_laudo"]:
            print(f"  IMAGEM SEM LAUDO     {r}")
    print(f"Pacotes da atualização CRUE prontos: {resumo['pacotes']} (só de quem tem o boletim de hoje)")
    for r, motivo in resumo["falhas"]:
        print(f"  FALHA       {r}: {motivo}")
    if removidas:
        print(f"Pastas apagadas ({DIAS_FORA_PARA_APAGAR} dias ou mais fora do censo): " + ", ".join(removidas))
    if erros_apagados:
        print(f"Imagens de erro com mais de {DIAS_IMAGENS_DE_ERRO} dias apagadas: {erros_apagados}")
    print(f"\nPasta: {PASTA_BASE}")
    if resumo["falhas"]:
        print(f"As imagens em {pasta_erros} mostram a tela na hora da falha. "
              "Apague depois de olhar (têm dados de paciente).")
    if abrir_pasta:
        try:
            os.startfile(str(PASTA_BASE))  # abre a pasta no Windows
        except Exception:
            pass
    return resumo


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nInterrompido.")
    except Exception as e:
        print(f"\nERRO: {e}")
