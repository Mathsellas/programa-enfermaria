# -*- coding: utf-8 -*-
"""
Janela do programa da enfermaria (boletins SISREG, laboratório e imagem).

Abra com dois cliques em "Abrir Programa Enfermaria.bat" (ou no atalho da área de
trabalho que o instalar.bat cria). Todo o trabalho continua em programa_enfermaria.py;
esta janela só mostra os botões, o andamento e pede senha/escolhas quando precisa.
"""

import base64
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import programa_enfermaria as prog  # noqa: E402
import atualizador  # noqa: E402

COR_TOPO = "#0F4C5C"
COR_TOPO_TEXTO = "#FFFFFF"
COR_FUNDO = "#F4F6F8"
COR_OK = "#1B7F3B"
COR_AVISO = "#B35C00"
COR_ERRO = "#C0262D"
NOME_TAREFA = "Enfermaria UPA meio-dia"
HORA_AUTOMATICA = "12:00"


# ---------------------------------------------------------------- termo de uso (fica no programa_enfermaria)
texto_termo, termo_aceito, guardar_aceite = prog.texto_termo, prog.termo_aceito, prog.guardar_aceite


# ---------------------------------------------------------------- horário automático
def _powershell(script):
    codigo = base64.b64encode(script.encode("utf-16-le")).decode()
    return subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-EncodedCommand", codigo],
                          capture_output=True, text=True,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def _aspas(txt):
    return "'" + str(txt).replace("'", "''") + "'"


def tarefa_existe():
    if os.name != "nt":
        return False
    r = subprocess.run(["schtasks", "/Query", "/TN", NOME_TAREFA], capture_output=True,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return r.returncode == 0


def agendar(ligar=True):
    """Cria (ou apaga) no Agendador de Tarefas do Windows a execução diária automática.
    Roda com o seu usuário, só quando ele estiver conectado. Devolve (ok, mensagem)."""
    if os.name != "nt":
        return False, "O horário automático só funciona no Windows."
    if not ligar:
        r = _powershell(f"Unregister-ScheduledTask -TaskName {_aspas(NOME_TAREFA)} -Confirm:$false")
        return r.returncode == 0, (r.stderr or "").strip()
    exe = Path(sys.executable)
    janela = exe.with_name("pythonw.exe")
    exe = janela if janela.exists() else exe
    script = Path(__file__).resolve()
    argumento = '"' + str(script) + '" --automatico'
    ps = f"""
$ErrorActionPreference = 'Stop'
$a = New-ScheduledTaskAction -Execute {_aspas(exe)} -Argument {_aspas(argumento)} `
     -WorkingDirectory {_aspas(script.parent)}
$t = New-ScheduledTaskTrigger -Daily -At {_aspas(HORA_AUTOMATICA)}
$s = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
     -ExecutionTimeLimit (New-TimeSpan -Hours 3)
Register-ScheduledTask -TaskName {_aspas(NOME_TAREFA)} -Action $a -Trigger $t -Settings $s `
     -Description 'Baixa boletins SISREG e exames dos pendentes' -Force | Out-Null
"""
    r = _powershell(ps)
    return r.returncode == 0, (r.stderr or "").strip()


def avisar_windows(titulo, texto):
    """Aviso no canto da tela do Windows (só números, nunca nome de paciente: o aviso
    pode aparecer com a tela bloqueada). Não espera nem trava o programa."""
    if os.name != "nt":
        return
    ps = f"""
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$n = New-Object System.Windows.Forms.NotifyIcon
$n.Icon = [System.Drawing.SystemIcons]::Information
$n.BalloonTipTitle = {_aspas(titulo)}
$n.BalloonTipText = {_aspas(texto)}
$n.Visible = $true
$n.ShowBalloonTip(15000)
Start-Sleep -Seconds 16
$n.Dispose()
"""
    codigo = base64.b64encode(ps.encode("utf-16-le")).decode()
    try:
        subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-EncodedCommand", codigo],
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except OSError:
        pass


class SaidaParaFila:
    """Tudo que o programa 'imprime' vai para a janela."""

    def __init__(self, fila):
        self.fila = fila

    def write(self, texto):
        if texto:
            self.fila.put(("log", texto))

    def flush(self):
        pass


class App:
    def __init__(self, root, automatico=False):
        self.root = root
        self.automatico = automatico
        self.fila = queue.Queue()
        self.rodando = False
        self.ja_rodou = False         # depois de uma rodada, a atualização não reabre a janela
        self.versao_pendente = None   # versão nova achada no meio de uma rodada
        self.texto_censo = None
        sys.stdout = SaidaParaFila(self.fila)
        sys.stderr = SaidaParaFila(self.fila)

        root.title("Enfermaria UPA: boletins e exames")
        root.geometry("900x660")
        root.minsize(720, 520)
        root.configure(bg=COR_FUNDO)

        estilo = ttk.Style()
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass
        estilo.configure("TFrame", background=COR_FUNDO)
        estilo.configure("TLabel", background=COR_FUNDO, font=("Segoe UI", 10))
        estilo.configure("Passo.TLabel", font=("Segoe UI", 10, "bold"))
        estilo.configure("Status.TLabel", font=("Segoe UI", 10))
        estilo.configure("TButton", font=("Segoe UI", 10), padding=(12, 6))
        estilo.configure("Principal.TButton", font=("Segoe UI", 11, "bold"), padding=(16, 8),
                         foreground="#FFFFFF", background=COR_TOPO)
        estilo.map("Principal.TButton", background=[("disabled", "#9AB3BA"), ("active", "#13627A")])
        estilo.configure("TCheckbutton", background=COR_FUNDO)
        estilo.configure("TRadiobutton", background=COR_FUNDO)
        estilo.configure("Horizontal.TProgressbar", troughcolor="#DDE3E7", background="#2A8C82",
                         bordercolor="#DDE3E7", lightcolor="#2A8C82", darkcolor="#2A8C82")

        # ---- topo
        topo = tk.Frame(root, bg=COR_TOPO)
        topo.pack(fill="x")
        tk.Label(topo, text=f"versão {prog.VERSAO}", bg=COR_TOPO, fg="#CFE3E8",
                 font=("Segoe UI", 9)).place(relx=1.0, x=-18, y=14, anchor="ne")
        link_termo = tk.Label(topo, text="Termo de uso", bg=COR_TOPO, fg="#FFFFFF", cursor="hand2",
                              font=("Segoe UI", 9, "underline"))
        link_termo.place(relx=1.0, x=-18, y=36, anchor="ne")
        link_termo.bind("<Button-1>", lambda e: self.mostrar_termo(pedir_aceite=False))
        tk.Label(topo, text="Enfermaria UPA", bg=COR_TOPO, fg=COR_TOPO_TEXTO,
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=18, pady=(12, 0))
        tk.Label(topo, text="Boletins SISREG, laboratório e exames de imagem de cada paciente pendente",
                 bg=COR_TOPO, fg="#CFE3E8", font=("Segoe UI", 10)).pack(anchor="w", padx=18, pady=(0, 12))

        # ---- rodapé (empacotado antes do corpo para nunca sumir quando a janela é pequena)
        rodape = ttk.Frame(root, padding=(18, 0, 18, 12))
        rodape.pack(side="bottom", fill="x")
        ttk.Button(rodape, text="Abrir pasta dos pacientes", command=self.abrir_pasta).pack(side="left")
        self.bt_senha = ttk.Button(rodape, text="Trocar senha", command=self.trocar_senha)
        self.bt_senha.pack(side="left", padx=8)
        self.bt_atualizar = ttk.Button(rodape, text="Atualizar programa", command=self.janela_atualizar)
        self.bt_atualizar.pack(side="left")
        self.var_auto = tk.BooleanVar(value=tarefa_existe())
        ttk.Checkbutton(rodape, text=f"Rodar sozinho todo dia às {HORA_AUTOMATICA}",
                        variable=self.var_auto, command=self.mudar_horario).pack(side="left", padx=8)
        self.lbl_pasta = ttk.Label(rodape, text="", foreground="#13627A", cursor="hand2")
        self.lbl_pasta.pack(side="right")
        self.lbl_pasta.bind("<Button-1>", lambda e: self.dialogo_pasta())
        self.mostrar_pasta()

        corpo = ttk.Frame(root, padding=(18, 12, 18, 8))
        corpo.pack(fill="both", expand=True)

        # ---- passo 1: censo
        ttk.Label(corpo, text="1. Na planilha do censo, aba CENSO, aperte Ctrl+A e depois Ctrl+C",
                  style="Passo.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")
        linha_censo = ttk.Frame(corpo)
        linha_censo.grid(row=1, column=0, columnspan=3, sticky="we", pady=(4, 12))
        self.lbl_censo = ttk.Label(linha_censo, text="Censo ainda não lido.", style="Status.TLabel")
        self.lbl_censo.pack(side="left")
        self.bt_ler = ttk.Button(linha_censo, text="Ler censo copiado", command=self.ler_censo)
        self.bt_ler.pack(side="right")

        # ---- passo 2: botões
        ttk.Label(corpo, text="2. Escolha o que baixar", style="Passo.TLabel").grid(
            row=2, column=0, columnspan=3, sticky="w")
        botoes = ttk.Frame(corpo)
        botoes.grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 12))
        self.bt_tudo = ttk.Button(botoes, text="Baixar tudo", style="Principal.TButton",
                                  command=lambda: self.iniciar(True, True))
        self.bt_bol = ttk.Button(botoes, text="Só boletins SISREG", command=lambda: self.iniciar(True, False))
        self.bt_ex = ttk.Button(botoes, text="Só exames (laboratório e imagem)",
                                command=lambda: self.iniciar(False, True))
        self.bt_um = ttk.Button(botoes, text="Escolher pacientes...", command=self.iniciar_um)
        for b in (self.bt_tudo, self.bt_bol, self.bt_ex, self.bt_um):
            b.pack(side="left", padx=(0, 8))

        # ---- andamento
        self.lbl_status = ttk.Label(corpo, text="Pronto para começar.", style="Status.TLabel", wraplength=840)
        self.lbl_status.grid(row=4, column=0, columnspan=3, sticky="w")
        self.barra = ttk.Progressbar(corpo, mode="determinate")
        self.barra.grid(row=5, column=0, columnspan=3, sticky="we", pady=(4, 8))

        # ---- registro
        quadro = ttk.Frame(corpo)
        quadro.grid(row=6, column=0, columnspan=3, sticky="nsew")
        self.log = tk.Text(quadro, wrap="word", height=12, font=("Consolas", 10), bg="#FFFFFF", relief="solid",
                           borderwidth=1, padx=8, pady=6, state="disabled")
        rolagem = ttk.Scrollbar(quadro, command=self.log.yview)
        self.log.configure(yscrollcommand=rolagem.set)
        self.log.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")
        self.log.tag_configure("ok", foreground=COR_OK)
        self.log.tag_configure("aviso", foreground=COR_AVISO)
        self.log.tag_configure("erro", foreground=COR_ERRO)
        self.log.tag_configure("titulo", font=("Consolas", 10, "bold"))

        corpo.columnconfigure(0, weight=1)
        corpo.rowconfigure(6, weight=1)

        root.protocol("WM_DELETE_WINDOW", self.fechar)
        if not automatico and not termo_aceito():
            for b in self.botoes_trava():
                b.state(["disabled"])
            self.lbl_status.configure(text="Leia e aceite o termo de uso para começar.", foreground=COR_AVISO)
            root.after(300, lambda: self.mostrar_termo(pedir_aceite=True))  # depois do aceite, confere a pasta
        elif not automatico:
            root.after(400, self.checar_nuvem)
        if automatico:
            root.iconify()  # fica só na barra de tarefas, sem atrapalhar
        elif termo_aceito() and not prog.nuvem_da_pasta(prog.PASTA_BASE):
            self.ler_censo(silencioso=True)
        self.root.after(100, self.processar_fila)
        # ao abrir: procura versão nova no GitHub e atualiza sozinho; sem internet, tenta de novo
        # até conectar (a execução automática espera a primeira tentativa)
        threading.Thread(target=self.conferir_versao, daemon=True).start()

    # ------------------------------------------------------------ censo
    def ler_censo(self, silencioso=False):
        try:
            texto = self.root.clipboard_get()
        except tk.TclError:
            texto = ""
        pacientes, origem = prog.carregar_pacientes(texto)
        self.texto_censo = texto
        if pacientes:
            self.lbl_censo.configure(text=f"{len(pacientes)} paciente(s) pendente(s) encontrados ({origem}).",
                                     foreground=COR_OK)
        else:
            self.lbl_censo.configure(text="Nenhum paciente encontrado. Copie a aba CENSO (Ctrl+A, Ctrl+C) "
                                          "e clique em Ler censo copiado.", foreground=COR_AVISO)
            if not silencioso:
                messagebox.showwarning("Censo", "Não achei pacientes pendentes no que foi copiado.\n\n"
                                       "Na planilha do censo, aba CENSO, aperte Ctrl+A e Ctrl+C.")
        return pacientes

    # ------------------------------------------------------------ execução
    def iniciar_automatico(self):
        """Execução do meio-dia: usa o censo copiado, se houver, ou o último censo lido."""
        try:
            texto = self.root.clipboard_get()
        except tk.TclError:
            texto = ""
        self.texto_censo = texto
        self.lbl_censo.configure(text=f"Execução automática das {HORA_AUTOMATICA}.", foreground=COR_OK)
        self.comecar(True, True, len(prog.censo_guardado()[0]) or 1)

    def botoes_trava(self):
        return (self.bt_tudo, self.bt_bol, self.bt_ex, self.bt_um, self.bt_ler, self.bt_senha, self.bt_atualizar)

    def iniciar(self, fazer_boletim, fazer_exames):
        if self.rodando:
            return
        pacientes = self.ler_censo()
        if not pacientes:
            return
        self.comecar(fazer_boletim, fazer_exames, len(pacientes))

    def iniciar_um(self):
        """Baixa tudo (boletim, laboratório e imagem) só dos pacientes escolhidos no censo copiado."""
        if self.rodando:
            return
        pacientes = self.ler_censo()
        if not pacientes:
            return
        escolhidos = self.dialogo_pacientes(pacientes)
        if escolhidos:
            self.comecar(True, True, len(escolhidos), so_sisreg=escolhidos)

    def dialogo_pacientes(self, pacientes):
        """Lista do censo com uma caixinha por paciente. Devolve os números SISREG marcados."""
        janela = self.dialogo_base("Escolher pacientes")
        janela.resizable(True, True)
        resposta = {}
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both", expand=True)
        ttk.Label(quadro, text="Marque os pacientes (baixa boletim, laboratório e imagem só deles):",
                  style="Passo.TLabel").pack(anchor="w")
        meio = ttk.Frame(quadro)
        meio.pack(fill="both", expand=True, pady=10)
        area = tk.Canvas(meio, bg=COR_FUNDO, highlightthickness=0, width=560,
                         height=min(360, 28 * len(pacientes) + 10))
        rolagem = ttk.Scrollbar(meio, command=area.yview)
        lista = ttk.Frame(area)
        lista.bind("<Configure>", lambda e: area.configure(scrollregion=area.bbox("all")))
        area.create_window((0, 0), window=lista, anchor="nw")
        area.configure(yscrollcommand=rolagem.set)
        area.pack(side="left", fill="both", expand=True)
        if len(pacientes) > 12:
            rolagem.pack(side="left", fill="y")
            area.bind_all("<MouseWheel>", lambda e: area.yview_scroll(int(-e.delta / 120), "units"))
        ordem = sorted(pacientes, key=lambda p: prog.sem_acento(p["nome"]))
        marcas = []
        for p in ordem:
            v = tk.BooleanVar(value=False)
            # nascimento junto para separar homônimos
            texto = p["nome"] + (f"   (nasc. {p['nasc']:%d/%m/%Y})" if p.get("nasc") else "")
            ttk.Checkbutton(lista, text=texto, variable=v).pack(anchor="w", pady=1)
            marcas.append(v)

        def baixar(_=None):
            marcados = [p["sisreg"] for p, v in zip(ordem, marcas) if v.get()]
            if marcados:
                resposta["r"] = marcados
                janela.destroy()

        def fechar():
            try:
                area.unbind_all("<MouseWheel>")
            except tk.TclError:
                pass
            janela.destroy()

        linha = ttk.Frame(janela, padding=(18, 0, 18, 14))
        linha.pack(fill="x")
        ttk.Button(linha, text="Marcar todos", command=lambda: [v.set(True) for v in marcas]).pack(side="left")
        ttk.Button(linha, text="Desmarcar", command=lambda: [v.set(False) for v in marcas]).pack(
            side="left", padx=8)
        ttk.Button(linha, text="Baixar dos marcados", style="Principal.TButton", command=baixar).pack(side="right")
        ttk.Button(linha, text="Cancelar", command=fechar).pack(side="right", padx=8)
        janela.bind("<Return>", baixar)
        janela.protocol("WM_DELETE_WINDOW", fechar)
        self.root.wait_window(janela)
        try:
            area.unbind_all("<MouseWheel>")
        except tk.TclError:
            pass
        return resposta.get("r")

    def comecar(self, fazer_boletim, fazer_exames, quantos, so_sisreg=None):
        self.rodando = True
        for b in self.botoes_trava():
            b.state(["disabled"])
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.barra.configure(value=0, maximum=quantos)
        self.lbl_status.configure(text="Entrando nos sistemas...", foreground="")
        texto = self.texto_censo
        threading.Thread(target=self.trabalho, args=(fazer_boletim, fazer_exames, texto, so_sisreg),
                         daemon=True).start()

    def trabalho(self, fazer_boletim, fazer_exames, texto, so_sisreg=None):
        resumo = None
        try:
            resumo = prog.executar(fazer_boletim, fazer_exames, texto_censo=texto,
                                   perguntar=self.perguntar_da_tarefa,
                                   escolher=self.escolher_da_tarefa, abrir_pasta=False,
                                   automatico=self.automatico, so_sisreg=so_sisreg,
                                   andamento=lambda k, t, txt: self.fila.put(("progresso", k, t, txt)))
        except prog.JaRodando as e:
            print(f"\n{e}")
            if self.automatico:
                os._exit(0)  # a outra execução já está cuidando de tudo
        except Exception as e:
            print(f"\nERRO: {e}")
        self.fila.put(("fim", resumo))

    def esperar_janela(self, tipo, dado):
        """Chamado pela tarefa em segundo plano: pede algo à janela e espera a resposta."""
        pronto, caixa = threading.Event(), {}
        self.fila.put((tipo, dado, pronto, caixa))
        pronto.wait()
        return caixa.get("resposta")

    def perguntar_da_tarefa(self, sistema):
        return self.esperar_janela("senha", sistema)

    def escolher_da_tarefa(self, itens):
        return self.esperar_janela("escolha", itens) or []

    def processar_fila(self):
        try:
            while True:
                item = self.fila.get_nowait()
                tipo = item[0]
                if tipo == "log":
                    self.escrever(item[1])
                elif tipo in ("senha", "escolha"):
                    _, dado, pronto, caixa = item
                    try:
                        if tipo == "senha":
                            caixa["resposta"] = self.dialogo_senha(dado)
                        else:
                            caixa["resposta"] = self.dialogo_escolha(dado)
                    finally:
                        pronto.set()
                elif tipo == "fim":
                    self.terminar(item[1])
                elif tipo == "progresso":
                    _, k, total, texto = item
                    self.barra.configure(maximum=total, value=k)
                    self.lbl_status.configure(text=f"Andamento: {k} de {total} (último: {texto})")
                elif tipo == "versao":
                    self.oferecer_versao(item[1])
                elif tipo == "instalado":
                    self.fim_instalacao()
        except queue.Empty:
            pass
        self.root.after(100, self.processar_fila)

    def escrever(self, texto):
        self.log.configure(state="normal")
        for linha in texto.splitlines(keepends=True):
            tag = ()
            m = re.match(r"\[(\d+)/(\d+)\]\s*(.*)", linha)
            if m:
                tag = ("titulo",)
                self.barra.configure(maximum=int(m.group(2)), value=int(m.group(1)) - 1)
                self.lbl_status.configure(text=f"Paciente {m.group(1)} de {m.group(2)}: {m.group(3).strip()}")
            elif re.match(r"\s*NOVO\b", linha):
                tag = ("ok",)
            elif re.search(r"FALH|ERRO|não consegui|não abri", linha, re.I):
                tag = ("erro",)
            elif re.search(r"DEVOLVIDO|SEM LAUDO|SEM RESULTADO|sem resultado|sem laudo|CONFERIR|"
                           r"decidir|NÃO ENCONTRADO|fica de fora", linha):
                tag = ("aviso",)
            elif re.search(r"\bsalv[oa]s?\b|prontos?:", linha, re.I):
                tag = ("ok",)
            elif linha.startswith("====") or "RESUMO" in linha or "MUDOU HOJE" in linha:
                tag = ("titulo",)
            self.log.insert("end", linha, tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def terminar(self, resumo):
        self.rodando = False
        self.ja_rodou = True
        if self.versao_pendente:
            manifesto, self.versao_pendente = self.versao_pendente, None
            self.root.after(1000, lambda: self.instalar_sem_reabrir(manifesto))
        for b in self.botoes_trava():
            b.state(["!disabled"])
        self.barra.configure(value=self.barra["maximum"])
        if resumo is None:
            self.lbl_status.configure(text="Não terminou. Veja o registro abaixo.", foreground=COR_ERRO)
            self.root.title("Enfermaria UPA: não terminou, veja o registro")
            if self.automatico:
                avisar_windows("Enfermaria UPA", f"A rodada das {HORA_AUTOMATICA} não terminou. "
                                                 "Abra o programa e veja o registro.")
            return
        partes = [f"{resumo['boletins']} boletim(ns)", f"{resumo['exames']} laudo(s) de laboratório",
                  f"{resumo['imagens']} exame(s) de imagem"]
        falhas = len(resumo["falhas"])
        if resumo.get("pacotes"):
            partes.append(f"{resumo['pacotes']} pacote(s) da CRUE")
        texto = f"Pronto às {datetime.now():%H:%M}: " + ", ".join(partes) + "."
        if falhas:
            texto += f" {falhas} falha(s), veja o resumo abaixo."
        if resumo.get("novidades"):
            texto += f" {resumo['novidades']} novidade(s) nesta rodada."
        self.lbl_status.configure(text=texto, foreground=COR_ERRO if falhas else COR_OK)
        self.root.title(f"Enfermaria UPA: pronto às {datetime.now():%H:%M}")
        if self.automatico:
            aviso = (f"{resumo['boletins']} boletim(ns), {resumo['exames']} laudo(s) de laboratório, "
                     f"{resumo['imagens']} de imagem. {resumo.get('novidades', 0)} novidade(s), "
                     f"{falhas} falha(s).")
            avisar_windows(f"Enfermaria UPA: rodada das {HORA_AUTOMATICA} terminou", aviso)

    # ------------------------------------------------------------ diálogos
    def dialogo_base(self, titulo):
        janela = tk.Toplevel(self.root)
        janela.title(titulo)
        janela.configure(bg=COR_FUNDO)
        janela.transient(self.root)
        janela.resizable(False, False)
        janela.withdraw()
        janela.after(0, lambda: self.centralizar(janela))
        return janela

    def mostrar_termo(self, pedir_aceite):
        """Termo de uso. Na primeira vez (ou quando o termo muda) só libera o programa depois do aceite."""
        janela = self.dialogo_base("Termo de uso")
        janela.resizable(True, True)
        quadro = ttk.Frame(janela, padding=(18, 14, 18, 8))
        quadro.pack(fill="both", expand=True)
        caixa = tk.Text(quadro, wrap="word", width=86, height=22, font=("Segoe UI", 10), bg="#FFFFFF",
                        relief="solid", borderwidth=1, padx=12, pady=10)
        rolagem = ttk.Scrollbar(quadro, command=caixa.yview)
        caixa.configure(yscrollcommand=rolagem.set)
        caixa.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")
        caixa.tag_configure("titulo", font=("Segoe UI", 13, "bold"), spacing1=4, spacing3=6)
        caixa.tag_configure("secao", font=("Segoe UI", 11, "bold"), spacing1=10, spacing3=4)
        for linha in texto_termo().splitlines():
            tag = ()
            if linha.startswith("## "):
                linha, tag = linha[3:], ("secao",)
            elif linha.startswith("# "):
                linha, tag = linha[2:], ("titulo",)
            caixa.insert("end", linha.replace("**", "") + "\n", tag)
        caixa.configure(state="disabled")

        linha = ttk.Frame(janela, padding=(18, 4, 18, 14))
        linha.pack(fill="x")
        if not pedir_aceite:
            ttk.Button(linha, text="Fechar", command=janela.destroy).pack(side="right")
            return

        def recusar():
            janela.destroy()
            self.root.destroy()
            os._exit(0)

        def aceitar():
            try:
                guardar_aceite()
            except OSError as e:
                messagebox.showerror("Termo de uso", f"Não consegui guardar o aceite:\n\n{e}", parent=janela)
                return
            janela.destroy()
            for b in self.botoes_trava():
                b.state(["!disabled"])
            self.lbl_status.configure(text="Pronto para começar.", foreground="")
            if prog.nuvem_da_pasta(prog.PASTA_BASE):
                self.root.after(200, self.checar_nuvem)
            else:
                self.ler_censo(silencioso=True)

        marcado = tk.BooleanVar(value=False)
        bt_aceito = ttk.Button(linha, text="Aceito", style="Principal.TButton", command=aceitar)
        bt_aceito.state(["disabled"])
        ttk.Checkbutton(linha, text="Li o termo de uso e concordo com ele", variable=marcado,
                        command=lambda: bt_aceito.state(["!disabled" if marcado.get() else "disabled"])).pack(
            side="left")
        bt_aceito.pack(side="right")
        ttk.Button(linha, text="Não aceito (fechar)", command=recusar).pack(side="right", padx=8)
        janela.protocol("WM_DELETE_WINDOW", recusar)

    # ------------------------------------------------------------ pasta dos pacientes (fora da nuvem)
    def mostrar_pasta(self):
        self.lbl_pasta.configure(text=f"Mudar pasta · {prog.PASTA_BASE}")

    def botoes_baixar(self):
        return (self.bt_tudo, self.bt_bol, self.bt_ex, self.bt_um, self.bt_ler)

    def checar_nuvem(self):
        """A pasta dos pacientes não pode ir para a nuvem: bloqueia os downloads até mudar."""
        nuvem = prog.nuvem_da_pasta(prog.PASTA_BASE)
        if not nuvem:
            return
        for b in self.botoes_baixar():
            b.state(["disabled"])
        self.lbl_status.configure(text=f"Downloads bloqueados: a pasta dos pacientes está no {nuvem}. "
                                       "Clique em Mudar pasta, no canto de baixo, para tirar da nuvem.",
                                  foreground=COR_ERRO)
        self.dialogo_pasta(nuvem)

    def dialogo_pasta(self, nuvem=None):
        if self.rodando:
            messagebox.showinfo("Pasta dos pacientes", "Espere terminar o que está baixando.")
            return
        janela = self.dialogo_base("Pasta dos pacientes")
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both")
        if nuvem:
            ttk.Label(quadro, text=f"A pasta dos pacientes está no {nuvem}", style="Passo.TLabel",
                      foreground=COR_ERRO).pack(anchor="w")
            explica = (f"Os PDFs dos pacientes estão em:\n{prog.PASTA_BASE}\n\n"
                       f"Essa pasta é copiada para fora deste computador ({nuvem}). Pela LGPD, os documentos "
                       "dos pacientes devem ficar só aqui. Enquanto a pasta estiver na nuvem, o programa não baixa nada.")
        else:
            ttk.Label(quadro, text="Onde ficam os PDFs dos pacientes", style="Passo.TLabel").pack(anchor="w")
            explica = (f"Pasta atual:\n{prog.PASTA_BASE}\n\nA pasta precisa ficar só neste computador "
                       "(fora do OneDrive, Google Drive, Dropbox ou pasta de rede).")
        ttk.Label(quadro, text=explica, wraplength=520, justify="left").pack(anchor="w", pady=(6, 12))

        def mudar(destino):
            try:
                self.root.configure(cursor="watch")
                self.root.update()
                sobrou = prog.mudar_pasta_base(destino)
            except Exception as e:
                self.root.configure(cursor="")
                messagebox.showerror("Pasta dos pacientes", str(e), parent=janela)
                return
            self.root.configure(cursor="")
            janela.destroy()
            self.mostrar_pasta()
            if termo_aceito():   # sem o aceite os botões continuam travados
                for b in self.botoes_trava():
                    b.state(["!disabled"])
                self.lbl_status.configure(text="Pronto para começar.", foreground="")
            texto = f"Pronto. Os PDFs agora ficam em:\n{prog.PASTA_BASE}"
            if sobrou:
                texto += ("\n\nNão consegui apagar alguns arquivos da pasta antiga (estavam abertos?). "
                          "Apague a pasta antiga à mão.")
            if nuvem in ("OneDrive", "Google Drive", "Dropbox", "iCloud", "Box", "MEGA"):
                texto += (f"\n\nImportante: o {nuvem} guarda os arquivos apagados na lixeira dele, na internet, "
                          "por algumas semanas. Entre no site do " + nuvem + " e esvazie a lixeira.")
            messagebox.showinfo("Pasta dos pacientes", texto)

        def escolher():
            from tkinter import filedialog
            caminho = filedialog.askdirectory(parent=janela, title="Escolha onde guardar a pasta Pacientes UPA",
                                              initialdir=str(Path.home()))
            if caminho:
                mudar(Path(caminho) / "Pacientes UPA")

        linha = ttk.Frame(quadro)
        linha.pack(fill="x")
        seguro = prog.PASTA_SEGURA
        if prog.nuvem_da_pasta(seguro) or seguro.absolute() == prog.PASTA_BASE.absolute():
            seguro = None
        if seguro:
            ttk.Label(quadro, text=f"Pasta segura sugerida (só neste computador):\n{seguro}", wraplength=520,
                      justify="left").pack(anchor="w", pady=(0, 10), before=linha)
            ttk.Button(linha, text="Mover para a pasta segura", style="Principal.TButton",
                       command=lambda: mudar(seguro)).pack(side="left")
        ttk.Button(linha, text="Escolher outra pasta...", command=escolher).pack(side="left", padx=8)
        ttk.Button(linha, text="Agora não", command=janela.destroy).pack(side="right")

    def centralizar(self, janela):
        """Mostra o diálogo no meio da janela principal."""
        janela.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - janela.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - janela.winfo_reqheight()) // 3
        janela.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        janela.deiconify()
        janela.lift()
        try:
            janela.grab_set()   # só depois de aparecer, senão o Tk recusa
        except tk.TclError:
            pass

    def dialogo_senha(self, sistema):
        """Pede usuário e senha. Devolve (usuario, senha, guardar) ou None."""
        janela = self.dialogo_base(f"Entrar no {sistema}")
        resposta = {}
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both")
        ttk.Label(quadro, text=f"Usuário e senha do {sistema}", style="Passo.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
        ttk.Label(quadro, text="Usuário").grid(row=1, column=0, sticky="w")
        usuario = ttk.Entry(quadro, width=32)
        usuario.grid(row=1, column=1, pady=3)
        ttk.Label(quadro, text="Senha").grid(row=2, column=0, sticky="w")
        senha = ttk.Entry(quadro, width=32, show="•")
        senha.grid(row=2, column=1, pady=3)
        guardar = tk.BooleanVar(value=True)
        ttk.Checkbutton(quadro, text="Guardar neste computador (cofre de senhas do Windows)",
                        variable=guardar).grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))

        def ok(_=None):
            if usuario.get().strip() and senha.get():
                resposta["r"] = (usuario.get().strip(), senha.get(), guardar.get())
                janela.destroy()

        linha = ttk.Frame(quadro)
        linha.grid(row=4, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(linha, text="Pular este sistema", command=janela.destroy).pack(side="right")
        ttk.Button(linha, text="Entrar", style="Principal.TButton", command=ok).pack(side="right", padx=8)
        janela.bind("<Return>", ok)
        usuario.focus_set()
        self.root.wait_window(janela)
        return resposta.get("r")

    def dialogo_escolha(self, itens):
        """Exames com mais de 5 dias: a pessoa marca quais quer baixar. Devolve [1, 3, ...]."""
        janela = self.dialogo_base("Exames antigos")
        janela.resizable(True, True)
        resposta = {"r": []}
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both", expand=True)
        ttk.Label(quadro, text=f"Estes exames têm mais de {prog.DIAS_AUTOMATICO} dias e não foram baixados.\n"
                               "Marque os que quer baixar:", style="Passo.TLabel").pack(anchor="w")

        area = tk.Canvas(quadro, bg=COR_FUNDO, highlightthickness=0, height=min(320, 30 * len(itens) + 10),
                         width=560)
        rolagem = ttk.Scrollbar(quadro, command=area.yview)
        lista = ttk.Frame(area)
        lista.bind("<Configure>", lambda e: area.configure(scrollregion=area.bbox("all")))
        area.create_window((0, 0), window=lista, anchor="nw")
        area.configure(yscrollcommand=rolagem.set)
        area.pack(side="left", fill="both", expand=True, pady=10)
        if len(itens) > 10:
            rolagem.pack(side="left", fill="y", pady=10)
        marcas = []
        for item in itens:
            v = tk.BooleanVar(value=False)
            ttk.Checkbutton(lista, text=item, variable=v).pack(anchor="w", pady=2)
            marcas.append(v)

        def baixar():
            resposta["r"] = [k for k, v in enumerate(marcas, 1) if v.get()]
            janela.destroy()

        linha = ttk.Frame(janela, padding=(18, 0, 18, 14))
        linha.pack(fill="x")
        ttk.Button(linha, text="Marcar todos", command=lambda: [v.set(True) for v in marcas]).pack(side="left")
        ttk.Button(linha, text="Baixar marcados", style="Principal.TButton", command=baixar).pack(side="right")
        ttk.Button(linha, text="Nenhum", command=janela.destroy).pack(side="right", padx=8)
        self.root.wait_window(janela)
        return resposta["r"]

    def trocar_senha(self):
        janela = self.dialogo_base("Trocar senha")
        escolha = tk.IntVar(value=0)
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both")
        ttk.Label(quadro, text="De qual sistema?", style="Passo.TLabel").pack(anchor="w", pady=(0, 8))
        for k, (_, nome) in enumerate(prog.SISTEMAS):
            ttk.Radiobutton(quadro, text=nome, variable=escolha, value=k).pack(anchor="w", pady=2)

        def seguir():
            janela.destroy()
            servico, nome = prog.SISTEMAS[escolha.get()]
            r = prog.obter_credenciais(servico, nome, trocar=True, perguntar=self.dialogo_senha)
            if r:
                messagebox.showinfo("Trocar senha", f"Senha do {nome} atualizada.")

        ttk.Button(quadro, text="Continuar", style="Principal.TButton", command=seguir).pack(
            anchor="e", pady=(12, 0))

    # ------------------------------------------------------------ atualização
    def conferir_versao(self):
        """Roda em segundo plano ao abrir. Sem internet, tenta de novo de tempos em tempos
        (30 s, 1 min, 2 min... até 5 min) enquanto o programa estiver aberto."""
        if not atualizador.configurado():
            self.fila.put(("versao", None))
            return
        espera, avisou = 30, False
        while True:
            try:
                manifesto = atualizador.procurar()
                break
            except atualizador.SemConexao:
                if not avisou:
                    avisou = True
                    print("(Sem internet para procurar atualização. Tento de novo sozinho assim que conectar.)")
                    if self.automatico:
                        self.fila.put(("versao", None))  # não segura a rodada do meio-dia
                time.sleep(espera)
                espera = min(espera * 2, 300)
            except Exception as e:
                print(f"(Não consegui procurar atualização: {e})")
                manifesto = None
                break
        if avisou and self.automatico and not manifesto:
            return  # a rodada já foi liberada lá em cima
        self.fila.put(("versao", manifesto))

    def oferecer_versao(self, manifesto):
        """Resultado da procura ao abrir: atualiza sozinho, sem perguntar."""
        if self.automatico and not self.rodando and not self.ja_rodou:
            # rodada do meio-dia ainda não começou: atualiza e já roda na versão nova
            if manifesto:
                try:
                    atualizador.baixar_e_aplicar(manifesto)
                    atualizador.reiniciar(["--automatico"])
                except Exception as e:
                    print(f"(Atualização automática falhou, sigo na versão atual: {e})")
            self.root.after(500, self.iniciar_automatico)
            return
        if not manifesto:
            return
        if self.rodando:
            self.versao_pendente = manifesto  # instala quando a rodada terminar
            print(f"(Versão nova {manifesto['versao']} encontrada: instalo quando terminar esta rodada.)")
            return
        if self.ja_rodou:
            self.instalar_sem_reabrir(manifesto)
            return
        if any(isinstance(w, tk.Toplevel) for w in self.root.winfo_children()):
            self.root.after(5000, lambda: self.oferecer_versao(manifesto))  # espera fechar a janelinha
            return
        print(f"Atualizando o programa para a versão {manifesto['versao']}...")
        self.lbl_status.configure(text=f"Atualizando para a versão {manifesto['versao']}...", foreground=COR_OK)
        self.root.update()
        try:
            atualizador.baixar_e_aplicar(manifesto)
        except Exception as e:
            print(f"(Atualização automática falhou, sigo na versão atual: {e})")
            self.lbl_status.configure(text="Pronto para começar.", foreground="")
            return
        atualizador.reiniciar()  # abre de novo já na versão nova

    def instalar_sem_reabrir(self, manifesto):
        """Depois de uma rodada: troca os arquivos sem fechar a janela (o registro continua à vista).
        A versão nova vale na próxima vez que o programa abrir. Nunca durante uma rodada:
        os botões ficam travados enquanto instala, em segundo plano."""
        if self.rodando:
            self.versao_pendente = manifesto
            return
        self.rodando = True
        for b in self.botoes_trava():
            b.state(["disabled"])
        self.lbl_status.configure(text=f"Instalando a versão {manifesto['versao']}...", foreground="")

        def instalar():
            try:
                versao = atualizador.baixar_e_aplicar(manifesto)
                print(f"(Versão {versao} instalada. Ela vale na próxima vez que você abrir o programa.)")
            except Exception as e:
                print(f"(Atualização automática falhou, sigo na versão atual: {e})")
            self.fila.put(("instalado", None))

        threading.Thread(target=instalar, daemon=True).start()

    def fim_instalacao(self):
        self.rodando = False
        if termo_aceito():
            for b in self.botoes_trava():
                b.state(["!disabled"])
        self.lbl_status.configure(text="Pronto para começar.", foreground="")
        self.checar_nuvem()

    def aplicar_versao(self, acao):
        if self.rodando:
            messagebox.showinfo("Atualização", "Espere terminar o que está baixando e tente de novo.")
            return
        try:
            self.root.configure(cursor="watch")
            self.root.update()
            versao = acao()
        except Exception as e:
            self.root.configure(cursor="")
            messagebox.showerror("Atualização", f"Não deu para atualizar:\n\n{e}")
            return
        messagebox.showinfo("Atualização", f"Programa atualizado para a versão {versao}. Ele vai abrir de novo.")
        atualizador.reiniciar()

    def janela_atualizar(self):
        janela = self.dialogo_base("Atualizar programa")
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both")
        ttk.Label(quadro, text=f"Versão instalada: {prog.VERSAO}", style="Passo.TLabel").pack(anchor="w")
        cfg = atualizador.ler_config()
        estado = (f"Busca versões novas em {cfg['repo']} (GitHub)." if atualizador.configurado()
                  else "Ainda não está ligado ao GitHub. Clique em Configurar GitHub.")
        ttk.Label(quadro, text=estado, wraplength=420).pack(anchor="w", pady=(6, 12))

        def procurar():
            if not atualizador.configurado():
                messagebox.showinfo("Atualização", "Primeiro clique em Configurar GitHub.", parent=janela)
                return
            try:
                manifesto = atualizador.procurar()
            except Exception as e:
                messagebox.showerror("Atualização", str(e), parent=janela)
                return
            if not manifesto:
                messagebox.showinfo("Atualização", "Você já está na versão mais nova.", parent=janela)
                return
            janela.destroy()
            self.oferecer_versao(manifesto)

        def configurar():
            janela.destroy()
            self.configurar_github()

        def por_arquivo():
            from tkinter import filedialog
            caminho = filedialog.askopenfilename(
                parent=janela, title="Escolha o arquivo da atualização",
                initialdir=str(Path.home() / "Downloads"), filetypes=[("Atualização", "*.zip")])
            if caminho:
                janela.destroy()
                self.aplicar_versao(lambda: atualizador.aplicar_arquivo(caminho))

        linha = ttk.Frame(quadro)
        linha.pack(fill="x")
        ttk.Button(linha, text="Procurar versão nova", style="Principal.TButton", command=procurar).pack(side="left")
        ttk.Button(linha, text="Configurar GitHub", command=configurar).pack(side="left", padx=8)
        ttk.Button(linha, text="Usar arquivo .zip", command=por_arquivo).pack(side="left")

    def configurar_github(self):
        janela = self.dialogo_base("Configurar GitHub")
        quadro = ttk.Frame(janela, padding=18)
        quadro.pack(fill="both")
        ttk.Label(quadro, text="Onde o programa busca as versões novas", style="Passo.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
        cfg = atualizador.ler_config() or {}
        ttk.Label(quadro, text="Repositório").grid(row=1, column=0, sticky="w")
        repo = ttk.Entry(quadro, width=40)
        repo.insert(0, cfg.get("repo", ""))
        repo.grid(row=1, column=1, pady=3)
        ttk.Label(quadro, text="Chave de leitura").grid(row=2, column=0, sticky="w")
        chave = ttk.Entry(quadro, width=40, show="•")
        chave.grid(row=2, column=1, pady=3)
        ttk.Label(quadro, text="Ex.: seu-usuario/programa-enfermaria. A chave fica no cofre de senhas do Windows.",
                  foreground="#5B6670", wraplength=440).grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))

        def salvar(_=None):
            try:
                atualizador.configurar(repo.get(), chave.get())
                atualizador.procurar()  # testa a chave e o repositório na hora
            except Exception as e:
                messagebox.showerror("Configurar GitHub", str(e), parent=janela)
                return
            janela.destroy()
            messagebox.showinfo("Configurar GitHub", "Pronto. O programa vai procurar versões novas sempre que abrir.")

        ttk.Button(quadro, text="Salvar e testar", style="Principal.TButton", command=salvar).grid(
            row=4, column=0, columnspan=2, sticky="e", pady=(14, 0))
        janela.bind("<Return>", salvar)
        repo.focus_set()

    # ------------------------------------------------------------ outros
    def mudar_horario(self):
        ligar = self.var_auto.get()
        ok, erro = agendar(ligar)
        if not ok:
            self.var_auto.set(not ligar)
            messagebox.showerror("Horário automático", f"Não consegui mudar o horário automático.\n\n{erro[:400]}")
        elif ligar:
            messagebox.showinfo("Horário automático",
                                f"Pronto. Todo dia às {HORA_AUTOMATICA} o programa abre sozinho, minimizado, "
                                "e baixa tudo.\n\nO computador precisa estar ligado e com o seu usuário "
                                "do Windows aberto. As senhas precisam estar guardadas.")

    def abrir_pasta(self):
        prog.PASTA_BASE.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(prog.PASTA_BASE))
        except Exception:
            messagebox.showinfo("Pasta", str(prog.PASTA_BASE))

    def fechar(self):
        if self.rodando and not messagebox.askyesno(
                "Sair", "O programa ainda está baixando. Quer parar e fechar mesmo assim?"):
            return
        if self.rodando:
            prog.soltar_trava()  # parou no meio: não deixa a marca de "rodando" para trás
        self.root.destroy()
        os._exit(0)


def main():
    if "--agendar" in sys.argv or "--desagendar" in sys.argv:  # usado pelo instalar.bat
        ligar = "--agendar" in sys.argv
        ok, erro = agendar(ligar)
        print(("Horário automático " + ("criado" if ligar else "removido")) if ok
              else f"Não consegui mudar o horário automático: {erro}")
        return
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", root.winfo_fpixels("1i") / 72)
    except tk.TclError:
        pass
    automatico = "--automatico" in sys.argv
    if automatico and not termo_aceito():  # a rodada do meio-dia não roda sem o aceite
        avisar_windows("Enfermaria UPA", "A rodada automática não rodou: abra o programa e aceite o termo de uso.")
        root.destroy()
        return
    App(root, automatico=automatico)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception as erro:  # sem console (pyw): mostra o erro numa janela
        try:
            messagebox.showerror("Enfermaria UPA", f"O programa não abriu:\n\n{erro}")
        except Exception:
            raise
