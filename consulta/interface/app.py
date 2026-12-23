"""Janela do programa: Consulta, Opções, Versões e Ajuda."""
from __future__ import annotations

import glob
import os
import platform
import re
import queue
import shutil
import subprocess
import sys
import threading
import time
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Callable
from tkinter import filedialog, messagebox

import customtkinter as ctk

from .. import NOME_APP, RAIZ, __version__, atualizador as A, chrome, config, pasta_dados
from ..config import SITUACOES
from ..documentos import ErroPlanilha
from ..execucao import Avisos, Execucao

glob_escape = glob.escape
from ..pcd import ExecucaoPCD
from ..responsavel import ExecucaoResponsavel

# ---------------------------------------------------------------------------
# Cores (claro, escuro)
# ---------------------------------------------------------------------------
AZUL = ("#1a5fb4", "#3584e4")
AZUL_ESCURO = ("#144a8c", "#2a6bc0")
FUNDO = ("#f2f4f8", "#15171c")
CARTAO = ("#ffffff", "#20232a")
BORDA = ("#dde3ec", "#2e323a")
TEXTO = ("#1c2430", "#e8eaed")
SUAVE = ("#667085", "#9aa1ad")
LATERAL = "#0f2847"
VERDE = ("#1e8e3e", "#34a853")
VERMELHO = ("#c5221f", "#ea4335")
LARANJA = ("#b06000", "#f29900")
CINZA = ("#8a94a6", "#5f6673")



@dataclass
class Automacao:
    """O que muda entre as telas de execução (consulta, PCD...)."""
    titulo: str
    classe: type
    contadores: tuple
    dica_planilha: str
    modelo_arquivo: str
    chave_cfg: str
    descrever_info: Callable[[dict], str]


CONSULTA = Automacao(
    titulo="Consulta de situação cadastral",
    classe=Execucao,
    contadores=(("baixada", "Baixadas", VERMELHO), ("suspensa", "Suspensas", LARANJA),
                ("acessado", "Acessados", VERDE), ("nao_encontrado", "Não encontrados", AZUL),
                ("erro", "Com erro", CINZA)),
    dica_planilha="Colunas CPF e/ou CNPJ (.xlsx ou .csv)",
    modelo_arquivo="Base Modelo.xlsx",
    chave_cfg="ultima_planilha",
    descrever_info=lambda i: (f"{i['linhas']} linhas · {i['cpfs']} CPF · {i['cnpjs']} CNPJ"
                              + (f" · {i['invalidos']} inválidos" if i["invalidos"] else "")
                              + f"\nColunas: {', '.join(i['colunas'])}"),
)

RESPONSAVEL = Automacao(
    titulo="Cadastrar responsável (Representante) no CNPJ",
    classe=ExecucaoResponsavel,
    contadores=(("criado", "Relacionados", VERDE), ("ja_existia", "Já existiam", AZUL),
                ("bloqueado", "Baixada/Suspensa/Óbito", LARANJA), ("nao_encontrado", "Não encontrados", CINZA),
                ("erro", "Com erro", VERMELHO)),
    dica_planilha="Colunas CPF (responsável) e CNPJ (empresa) na mesma linha; Telefone opcional",
    modelo_arquivo="Modelo Responsavel.xlsx",
    chave_cfg="ultima_planilha_resp",
    descrever_info=lambda i: (f"{i['pares']} pares CPF/CNPJ"
                              + (f" · {i['invalidos']} com problema" if i["invalidos"] else "")
                              + ("" if i["telefone"] else "\nSem coluna Telefone (só usada em cadastro novo)")),
)

PCD = Automacao(
    titulo="Atualizar Pessoa com deficiência (PCD)",
    classe=ExecucaoPCD,
    contadores=(("atualizado", "Atualizados", VERDE), ("ja_correto", "Já corretos", AZUL),
                ("nao_encontrado", "Não encontrados", LARANJA), ("invalido", "Problema na planilha", CINZA),
                ("erro", "Com erro", VERMELHO)),
    dica_planilha="Colunas CPF, PCD (Sim, Não, Não Informado ou Prefiro não informar) e Tipo (.xlsx ou .csv)",
    modelo_arquivo="Modelo PCD.xlsx",
    chave_cfg="ultima_planilha_pcd",
    descrever_info=lambda i: (f"{i['linhas']} linhas · {i['sim']} SIM · {i['nao']} NÃO"
                              + (f" · {i['invalidos']} com problema" if i["invalidos"] else "")),
)


def fonte(tam=13, negrito=False):
    return ctk.CTkFont(family="Segoe UI", size=tam, weight="bold" if negrito else "normal")


def abrir_no_sistema(caminho):
    if platform.system() == "Windows":
        os.startfile(caminho)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", str(caminho)])


def tempo_legivel(seg):
    seg = int(seg)
    if seg < 60:
        return "menos de 1 min"
    h, m = divmod(seg // 60, 60)
    return f"{h} h {m:02d} min" if h else f"{m} min"


class Cartao(ctk.CTkFrame):
    def __init__(self, mestre, titulo="", numero=""):
        super().__init__(mestre, fg_color=CARTAO, corner_radius=12, border_width=1, border_color=BORDA)
        if titulo:
            topo = ctk.CTkFrame(self, fg_color="transparent")
            topo.pack(fill="x", padx=16, pady=(14, 4))
            if numero:
                ctk.CTkLabel(topo, text=numero, width=28, height=28, corner_radius=14, fg_color=AZUL,
                             text_color="white", font=fonte(12, True)).pack(side="left", padx=(0, 8))
            ctk.CTkLabel(topo, text=titulo, font=fonte(15, True), text_color=TEXTO).pack(side="left")


def botao(mestre, texto, comando, estilo="azul", **kw):
    cores = {
        "azul": dict(fg_color=AZUL, hover_color=AZUL_ESCURO, text_color="white"),
        "vermelho": dict(fg_color=VERMELHO, hover_color=("#a51c19", "#c5221f"), text_color="white"),
        "neutro": dict(fg_color=("#e8ecf2", "#2c3038"), hover_color=("#dbe1ea", "#363b45"), text_color=TEXTO),
    }[estilo]
    kw.setdefault("height", 36)
    return ctk.CTkButton(mestre, text=texto, command=comando, font=fonte(13, True), corner_radius=8, **cores, **kw)


# ===========================================================================
class App(ctk.CTk):

    def __init__(self):
        self.cfg = config.ler()
        ctk.set_appearance_mode({"Claro": "light", "Escuro": "dark"}.get(self.cfg["tema"], "system"))
        super().__init__(fg_color=FUNDO)
        self.title(f"{NOME_APP}  ·  v{__version__}")
        larg, alt = 1180, 760
        self.geometry(f"{larg}x{alt}+{max(0, (self.winfo_screenwidth() - larg) // 2)}+"
                      f"{max(0, (self.winfo_screenheight() - alt) // 2 - 20)}")
        self.minsize(1000, 640)
        try:
            if platform.system() == "Windows":
                self.iconbitmap(str(RAIZ / "consulta" / "icone.ico"))
        except Exception:  # noqa: BLE001
            pass

        self.fila: queue.Queue = queue.Queue()
        self.planilha = ""
        self.fechando = False

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._lateral()
        self.area = ctk.CTkFrame(self, fg_color="transparent")
        self.area.grid(row=0, column=1, sticky="nsew")
        self.area.grid_rowconfigure(0, weight=1)
        self.area.grid_columnconfigure(0, weight=1)
        self.telas = {
            "Consulta": TelaConsulta(self, CONSULTA),
            "Atualizar PCD": TelaConsulta(self, PCD),
            "Cadastrar responsável": TelaConsulta(self, RESPONSAVEL),
            "Gravar passos": TelaGravar(self),
            "Opções": TelaOpcoes(self),
            "Versões": TelaVersoes(self),
            "Ajuda": TelaAjuda(self),
        }
        self.mostrar("Consulta")

        self.protocol("WM_DELETE_WINDOW", self.fechar)
        self.after(80, self._ler_fila)
        self.after(500, self._vigiar_chrome)
        self.after(1500, self._procurar_versao_em_silencio)
        for nome in ("Consulta", "Atualizar PCD", "Cadastrar responsável"):
            tela = self.telas[nome]
            ultima = self.cfg.get(tela.auto.chave_cfg) or []
            ultima = [ultima] if isinstance(ultima, str) else ultima
            ultima = [p for p in ultima if os.path.exists(p)]
            if ultima:
                self.after(300, lambda tela=tela, ultima=ultima: tela.usar_planilhas(ultima))

    # ------------------------------------------------------------------
    def _lateral(self):
        lado = ctk.CTkFrame(self, fg_color=LATERAL, corner_radius=0, width=220)
        lado.grid(row=0, column=0, sticky="nsw")
        lado.grid_propagate(False)
        ctk.CTkLabel(lado, text="Consulta\nCPF / CNPJ", font=fonte(20, True), text_color="white",
                     justify="left").pack(anchor="w", padx=22, pady=(26, 0))
        ctk.CTkLabel(lado, text=f"FOCO · Salesforce · v{__version__}", font=fonte(11),
                     text_color="#9fb3cf").pack(anchor="w", padx=22, pady=(2, 24))
        self.botoes_menu = {}
        for nome in ("Consulta", "Cadastrar responsável", "Atualizar PCD", "Gravar passos", "Opções", "Versões",
                     "Ajuda"):
            b = ctk.CTkButton(lado, text=f"   {nome}", anchor="w", height=42, corner_radius=8,
                              font=fonte(14, True), fg_color="transparent", hover_color="#1d3d66",
                              text_color="#dce6f5", command=lambda n=nome: self.mostrar(n))
            b.pack(fill="x", padx=12, pady=2)
            self.botoes_menu[nome] = b
        self.lbl_nova = ctk.CTkButton(lado, text="", height=34, corner_radius=8, font=fonte(12, True),
                                      fg_color="#2b8a3e", hover_color="#237032", command=lambda: self.mostrar("Versões"))
        rodape = ctk.CTkFrame(lado, fg_color="transparent")
        rodape.pack(side="bottom", fill="x", padx=18, pady=18)
        self.lbl_chrome = ctk.CTkLabel(rodape, text="●  Chrome fechado", font=fonte(12), text_color="#f2a7a7")
        self.lbl_chrome.pack(anchor="w")

    def mostrar(self, nome):
        for n, b in self.botoes_menu.items():
            b.configure(fg_color="#24508a" if n == nome else "transparent")
        tela = self.telas[nome]
        for outra in self.telas.values():
            if outra is not tela:
                outra.grid_forget()
        tela.grid(row=0, column=0, sticky="nsew")
        if hasattr(tela, "ao_mostrar"):
            tela.ao_mostrar()

    # ------------------------------------------------------------------
    # Comunicação com as tarefas em segundo plano
    # ------------------------------------------------------------------
    def na_tela(self, fn, *args):
        self.fila.put((fn, args))

    def _ler_fila(self):
        try:
            for _ in range(200):
                fn, args = self.fila.get_nowait()
                fn(*args)
        except queue.Empty:
            pass
        self.after(80, self._ler_fila)

    def tarefa(self, trabalho, pronto=None, erro=None):
        """Roda trabalho() em segundo plano e chama pronto(resultado) ou erro(exceção) na tela."""
        def rodar():
            try:
                r = trabalho()
            except Exception as e:  # noqa: BLE001
                if erro:
                    self.na_tela(erro, e)
                else:
                    self.na_tela(self.avisar, f"{type(e).__name__}: {e}", "Erro")
                return
            if pronto:
                self.na_tela(pronto, r)
        threading.Thread(target=rodar, daemon=True).start()

    def avisar(self, texto, titulo=None):
        messagebox.showinfo(titulo or NOME_APP, texto, parent=self)

    def execucoes(self):
        """(nome da tela, execução) de cada automação rodando agora."""
        return [(n, e) for n, t in self.telas.items() for e in list(getattr(t, "rodando", {}).values())]

    @property
    def executando(self):
        return bool(self.execucoes())

    def atualizar_menu(self):
        rodando = {n for n, t in self.telas.items() if getattr(t, "ocupada", False)}
        if self.gravando:
            rodando.add("Gravar passos")
        for n, b in self.botoes_menu.items():
            b.configure(text=f" ●  {n}" if n in rodando else f"   {n}",
                        text_color="#8fe0a4" if n in rodando else "#dce6f5")

    @property
    def gravando(self):
        return self.telas["Gravar passos"].gravacao is not None

    # ------------------------------------------------------------------
    def _vigiar_chrome(self):
        def ver():
            ok = chrome.aberto()
            self.na_tela(lambda: (
                self.lbl_chrome.configure(text="●  Chrome do bot aberto" if ok else "●  Chrome fechado",
                                          text_color="#8fe0a4" if ok else "#f2a7a7"),
                self.telas["Consulta"].estado_chrome(ok)))
        threading.Thread(target=ver, daemon=True).start()
        self.after(3000, self._vigiar_chrome)

    def _procurar_versao_em_silencio(self):
        def achou(v):
            if v:
                self.telas["Versões"].nova = v
                self.lbl_nova.configure(text=f"Nova versão {v.nome}")
                self.lbl_nova.pack(fill="x", padx=12, pady=(18, 0))
        self.tarefa(lambda: A.procurar(8), achou, lambda e: None)

    def fechar(self):
        if self.gravando:
            if not messagebox.askyesno(NOME_APP, "A gravação está ligada.\n\nParar, salvar a gravação e fechar?",
                                       parent=self):
                return
            self.fechando = True
            self.telas["Gravar passos"].parar()
            return
        if self.executando:
            nomes = ", ".join(sorted({n for n, _ in self.execucoes()}))
            if not messagebox.askyesno(NOME_APP, f"Rodando agora: {nomes}.\n\n"
                                       "Parar, salvar o que já foi feito e fechar?", parent=self):
                return
            self.fechando = True
            for t in self.telas.values():
                if getattr(t, "_fila", None):
                    t._fila = []
            for nome, ex in self.execucoes():
                ex.parar.set()
                self.telas[nome].log("Fechando: terminando o registro atual e salvando...", "aviso")
            return
        self.destroy()


# ===========================================================================
class AvisosTela(Avisos):
    """Liga uma execução à tela. Com várias planilhas, cada uma tem um número no registro."""

    _pergunta = threading.Lock()       # uma pergunta de cada vez, mesmo com várias abas rodando

    def __init__(self, app: App, tela, ident=0, nome=""):
        self.app = app
        self.tela = tela
        self.ident = ident
        self.nome = nome

    def _p(self, texto):
        return f"[{self.ident}] {texto}" if self.nome else texto

    def log(self, texto, tipo=""):
        self.app.na_tela(self.tela.log, self._p(texto), tipo)

    def progresso(self, feitos, total, contagem, restante):
        self.app.na_tela(self.tela.progresso, self.ident, feitos, total, contagem, restante)

    def perguntar(self, titulo, texto):
        with self._pergunta:
            resp, ok = {}, threading.Event()
            if self.nome:
                titulo, texto = f"{titulo} — planilha {self.ident}", f"Planilha {self.ident}: {self.nome}\n\n{texto}"

            def abrir():
                try:
                    resp["sim"] = messagebox.askyesno(titulo, texto, parent=self.app)
                finally:
                    ok.set()
            self.app.na_tela(abrir)
            ok.wait()
            return resp.get("sim", False)


def sufixos(planilhas):
    """Planilhas da mesma pasta rodando juntas: cada uma ganha o próprio resultado."""
    pastas = {}
    for p in planilhas:
        pastas[Path(p).parent] = pastas.get(Path(p).parent, 0) + 1
    out = []
    for p in planilhas:
        if pastas[Path(p).parent] > 1:
            out.append(re.sub(r"[^\w .()-]", "_", Path(p).stem)[:60])
        else:
            out.append("")
    return out


# ===========================================================================
class TelaConsulta(ctk.CTkFrame):

    def __init__(self, app: App, auto: Automacao):
        super().__init__(app.area, fg_color=FUNDO, corner_radius=0)
        self.app = app
        self.auto = auto
        self.planilhas: list[str] = []
        self.num: dict[str, int] = {}              # planilha -> número no registro e na aba
        self.suf: dict[str, str] = {}              # planilha -> sufixo do resultado (quando divide pasta)
        self._previa: dict = {}
        self._erro_previa: dict = {}
        self._info: dict = {}
        self._estado: dict = {}                    # planilha -> fila / rodando / parando
        self._retirar: set = set()
        self.rodando: dict[int, Execucao] = {}     # número -> execução
        self._fila: list = []
        self._prog: dict = {}
        self._resumos: list = []
        self._inicio = 0.0
        self._parando = False
        self.grid_columnconfigure((0, 1, 2), weight=1, uniform="passos")
        self.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(self, text=auto.titulo, font=fonte(22, True), text_color=TEXTO
                     ).grid(row=0, column=0, columnspan=3, sticky="w", padx=24, pady=(20, 10))

        # 1 Chrome -------------------------------------------------------
        c1 = Cartao(self, "Chrome do bot", "1")
        c1.grid(row=1, column=0, sticky="nsew", padx=(20, 8), pady=4)
        self.lbl_c1 = ctk.CTkLabel(c1, text="Abra o Chrome e faça o login no FOCO.", font=fonte(12),
                                   text_color=SUAVE, wraplength=260, justify="left")
        self.lbl_c1.pack(anchor="w", padx=16, pady=(2, 10))
        self.b_chrome = botao(c1, "Abrir Chrome", self.abrir_chrome)
        self.b_chrome.pack(anchor="w", padx=16, pady=(0, 16))

        # 2 Planilhas ----------------------------------------------------
        c2 = Cartao(self, "Planilhas", "2")
        c2.grid(row=1, column=1, sticky="nsew", padx=8, pady=4)
        self.lista = ctk.CTkScrollableFrame(c2, height=84, fg_color=("#f6f8fb", "#262a31"), corner_radius=8)
        self.lista.pack(fill="x", padx=12, pady=(0, 4))
        self.lista.grid_columnconfigure(0, weight=1)
        self._sit: dict[str, ctk.CTkLabel] = {}
        self.lbl_info = ctk.CTkLabel(c2, text=auto.dica_planilha + "\nPode escolher várias: cada uma roda numa aba.",
                                     font=fonte(12), text_color=SUAVE, wraplength=260, justify="left")
        self.lbl_info.pack(anchor="w", padx=16, pady=(0, 8))
        l2 = ctk.CTkFrame(c2, fg_color="transparent")
        l2.pack(anchor="w", padx=16, pady=(0, 16))
        self.b_escolher = botao(l2, "Escolher", self.escolher, width=100)
        self.b_escolher.pack(side="left")
        self.b_mais = botao(l2, "+ Adicionar", lambda: self.escolher(somar=True), "neutro", width=100)
        self.b_mais.pack(side="left", padx=6)
        botao(l2, "Modelo", self.salvar_modelo, "neutro", width=70).pack(side="left")
        self._desenhar_lista()

        # 3 Executar -----------------------------------------------------
        c3 = Cartao(self, "Executar", "3")
        c3.grid(row=1, column=2, sticky="nsew", padx=(8, 20), pady=4)
        self.lbl_c3 = ctk.CTkLabel(c3, text="Escolha a planilha para começar.", font=fonte(12),
                                   text_color=SUAVE, wraplength=260, justify="left")
        self.lbl_c3.pack(anchor="w", padx=16, pady=(2, 10))
        l3 = ctk.CTkFrame(c3, fg_color="transparent")
        l3.pack(fill="x", padx=16, pady=(0, 16))
        l3.grid_columnconfigure((0, 1), weight=1, uniform="b")
        self.b_iniciar = botao(l3, "Iniciar", self.iniciar, state="disabled", width=60)
        self.b_iniciar.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.b_parar = botao(l3, "Parar e salvar", self.parar, "vermelho", state="disabled", width=60)
        self.b_parar.grid(row=0, column=1, sticky="ew", padx=(4, 0))

        # Progresso e registro ------------------------------------------
        c4 = Cartao(self)
        c4.grid(row=2, column=0, columnspan=3, sticky="nsew", padx=20, pady=(12, 20))
        c4.grid_columnconfigure(0, weight=1)
        c4.grid_rowconfigure(3, weight=1)

        topo = ctk.CTkFrame(c4, fg_color="transparent")
        topo.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 4))
        self.lbl_prog = ctk.CTkLabel(topo, text="Progresso", font=fonte(14, True), text_color=TEXTO)
        self.lbl_prog.pack(side="left")
        self.lbl_tempo = ctk.CTkLabel(topo, text="", font=fonte(12), text_color=SUAVE)
        self.lbl_tempo.pack(side="right")
        self.barra = ctk.CTkProgressBar(c4, height=10, corner_radius=5, progress_color=AZUL)
        self.barra.set(0)
        self.barra.grid(row=1, column=0, sticky="ew", padx=16)

        chips = ctk.CTkFrame(c4, fg_color="transparent")
        chips.grid(row=2, column=0, sticky="ew", padx=12, pady=(12, 6))
        self.chips = {}
        for chave, nome, cor in auto.contadores:
            f = ctk.CTkFrame(chips, fg_color=("#f6f8fb", "#262a31"), corner_radius=8)
            f.pack(side="left", padx=4, fill="x", expand=True)
            n = ctk.CTkLabel(f, text="0", font=fonte(20, True), text_color=cor)
            n.pack(anchor="w", padx=12, pady=(6, 0))
            ctk.CTkLabel(f, text=nome, font=fonte(11), text_color=SUAVE).pack(anchor="w", padx=12, pady=(0, 6))
            self.chips[chave] = n

        self.txt = ctk.CTkTextbox(c4, font=ctk.CTkFont(family="Consolas", size=12), wrap="word",
                                  fg_color=("#fbfcfe", "#1a1d22"), border_width=1, border_color=BORDA)
        self.txt.grid(row=3, column=0, sticky="nsew", padx=16, pady=(6, 6))
        for tag, cor in (("titulo", AZUL), ("erro", VERMELHO), ("baixada", VERMELHO), ("suspensa", LARANJA),
                         ("ok", VERDE), ("aviso", LARANJA), ("passo", SUAVE), ("info", TEXTO)):
            self.txt.tag_config(tag, foreground=cor[0] if ctk.get_appearance_mode() == "Light" else cor[1])
        self.txt.configure(state="disabled")

        baixo = ctk.CTkFrame(c4, fg_color="transparent")
        baixo.grid(row=4, column=0, sticky="ew", padx=16, pady=(0, 14))
        self.b_resultado = botao(baixo, "Abrir resultado", self.abrir_resultado, "neutro", state="disabled")
        self.b_resultado.pack(side="left")
        botao(baixo, "Abrir pasta", self.abrir_pasta, "neutro").pack(side="left", padx=8)
        self.ver_passos = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(baixo, text="Mostrar cada passo no registro", variable=self.ver_passos, font=fonte(12),
                        text_color=SUAVE).pack(side="right")
        botao(baixo, "Limpar", self.limpar, "neutro", width=80).pack(side="right", padx=12)

        self.log(f"{NOME_APP} v{__version__} pronto.", "info")

    # ------------------------------------------------------------------
    @property
    def planilha(self):
        return self.planilhas[0] if self.planilhas else ""

    @property
    def ocupada(self):
        return bool(self.rodando or self._fila)

    def log(self, texto, tipo=""):
        if tipo == "passo" and not self.ver_passos.get():
            return
        self.txt.configure(state="normal")
        if tipo == "titulo":
            self.txt.insert("end", "\n")
        self.txt.insert("end", f"{time.strftime('%H:%M:%S')}  {texto.strip()}\n", tipo or "info")
        linhas = int(self.txt.index("end-1c").split(".")[0])
        if linhas > 4000:
            self.txt.delete("1.0", f"{linhas - 3000}.0")
        self.txt.see("end")
        self.txt.configure(state="disabled")
        try:
            with open(pasta_dados() / "registro_ultima_execucao.txt", "a", encoding="utf-8") as f:
                f.write(f"{time.strftime('%d/%m %H:%M:%S')} {texto.strip()}\n")
        except OSError:
            pass

    def limpar(self):
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.configure(state="disabled")

    def progresso(self, ident, feitos, total, contagem, restante):
        self._prog[ident] = (feitos, total, contagem, restante)
        p = next((x for x, n in self.num.items() if n == ident), None)
        if p:
            self._atualizar_linha(p)
        self._prog_texto()

    def _prog_texto(self):
        f = sum(v[0] for v in self._prog.values())
        t = sum(v[1] for v in self._prog.values())
        soma = {}
        for v in self._prog.values():
            for k, n in v[2].items():
                soma[k] = soma.get(k, 0) + n
        abertas = [v[3] for i, v in self._prog.items() if i in self.rodando and v[3]]
        self.barra.set(f / t if t else 0)
        texto = f"{f} de {t} ({f * 100 // max(t, 1)}%)"
        if len(self.planilhas) > 1 and self.ocupada:
            texto += f" · {len(self.rodando)} aba(s) rodando" + (f", {len(self._fila)} na fila" if self._fila else "")
        self.lbl_prog.configure(text=texto)
        self.lbl_tempo.configure(text=f"Faltam cerca de {tempo_legivel(max(abertas))}" if abertas else "")
        for chave, lbl in self.chips.items():
            lbl.configure(text=str(soma.get(chave, 0)))
        if any(Path(e.caminho_log).exists() for e in self.rodando.values()):
            self.b_resultado.configure(state="normal")

    def estado_chrome(self, aberto):
        self.lbl_c1.configure(text="Aberto. Confira se o login no FOCO está feito." if aberto
                              else "Abra o Chrome e faça o login no FOCO.",
                              text_color=VERDE if aberto else SUAVE)
        self.b_chrome.configure(text="Mostrar Chrome" if aberto else "Abrir Chrome")

    # ------------------------------------------------------------------
    def abrir_chrome(self):
        self.b_chrome.configure(state="disabled")

        def fim(ok):
            self.b_chrome.configure(state="normal")
            if ok:
                self.estado_chrome(True)
            else:
                self.app.avisar("O Chrome não abriu a tempo. Feche todas as janelas do Chrome do bot e tente de novo.")

        def erro(e):
            self.b_chrome.configure(state="normal")
            self.app.avisar(str(e))
        self.app.tarefa(chrome.abrir, fim, erro)

    # ------------------------------------------------------------------ lista de planilhas
    def _situacao(self, p):
        """(texto, cor) do que está acontecendo com a planilha p."""
        if p in self._erro_previa:
            e = self._erro_previa[p]
            return (e if len(e) <= 34 else e[:32].rstrip() + "…"), VERMELHO
        est = self._estado.get(p)
        if est == "rodando":
            pr = self._prog.get(self.num.get(p))
            return (f"rodando: {pr[0]} de {pr[1]}" if pr else "rodando..."), AZUL
        if est == "parando":
            return "parando e salvando...", LARANJA
        if est == "fila":
            return "na fila (começa quando uma aba liberar)", SUAVE
        prev = self._previa.get(p)
        if not prev:
            return "lendo...", SUAVE
        feitos, total = prev
        if not total:
            return "nada para processar com as opções atuais", LARANJA
        if feitos >= total:
            return f"concluída ({total} registros)", VERDE
        if feitos:
            return f"{feitos} de {total} feitos, faltam {total - feitos}", AZUL
        return f"{total} registros", SUAVE

    def _desenhar_lista(self):
        for w in self.lista.winfo_children():
            w.destroy()
        self._sit = {}
        if not self.planilhas:
            ctk.CTkLabel(self.lista, text="Nenhuma planilha escolhida", font=fonte(12), text_color=SUAVE
                         ).grid(row=0, column=0, sticky="w", padx=8, pady=6)
            return
        for r, p in enumerate(self.planilhas):
            ctk.CTkLabel(self.lista, text=f"{self.num.get(p, r + 1)}. {Path(p).name}", font=fonte(12, True),
                         text_color=TEXTO, anchor="w", justify="left", wraplength=200, height=18
                         ).grid(row=2 * r, column=0, sticky="w", padx=(8, 2), pady=(3, 0))
            texto, cor = self._situacao(p)
            lbl = ctk.CTkLabel(self.lista, text=texto, font=fonte(11), text_color=cor, anchor="w", justify="left",
                               wraplength=200, height=16)
            lbl.grid(row=2 * r + 1, column=0, sticky="w", padx=(8, 2), pady=(0, 3))
            self._sit[p] = lbl
            ctk.CTkButton(self.lista, text="×", width=26, height=24, corner_radius=6, fg_color="transparent",
                          hover_color=("#fde2e1", "#4a2323"), text_color=VERMELHO, font=fonte(16, True),
                          command=lambda p=p: self.retirar(p)
                          ).grid(row=2 * r, column=1, rowspan=2, padx=(0, 4))

    def _atualizar_linha(self, p):
        lbl = self._sit.get(p)
        if lbl is not None:
            texto, cor = self._situacao(p)
            try:
                lbl.configure(text=texto, text_color=cor)
            except Exception:  # noqa: BLE001 - a lista foi redesenhada
                pass

    def _salvar_lista(self):
        if self.planilhas:
            self.app.planilha = self.planilhas[0]
        self.app.cfg = config.gravar(**{self.auto.chave_cfg: list(self.planilhas)})

    @staticmethod
    def _mesma(a, b):
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))

    def _sem_repetidas(self, lista, ja=()):
        out = []
        for p in lista:
            if p and os.path.exists(p) and not any(self._mesma(p, x) for x in list(ja) + out):
                out.append(p)
        return out

    def escolher(self, somar=False):
        inicial = os.path.dirname(self.planilha) or str(Path.home())
        arqs = filedialog.askopenfilenames(parent=self, title="Escolha uma ou mais planilhas", initialdir=inicial,
                                           filetypes=[("Planilhas", "*.xlsx *.xlsm *.csv"), ("Todos", "*.*")])
        if not arqs:
            return
        if somar or self.ocupada:
            self.adicionar(list(arqs))
        else:
            self.usar_planilhas(list(arqs))

    def usar_planilha(self, arq):
        self.usar_planilhas([arq] if isinstance(arq, str) else list(arq))

    def usar_planilhas(self, lista):
        """Troca a lista inteira. Rodando, nunca tira nem mexe nas que estão em andamento: só acrescenta."""
        if self.ocupada:
            self.adicionar(lista)
            return
        lista = self._sem_repetidas(lista)
        self.planilhas = lista
        self.num = {p: i for i, p in enumerate(lista, 1)}
        self.suf = dict(zip(lista, sufixos(lista)))
        self._previa, self._erro_previa, self._info, self._estado = {}, {}, {}, {}
        self._salvar_lista()
        self._desenhar_lista()
        self.b_iniciar.configure(state="disabled")
        if lista:
            self.lbl_info.configure(text="Lendo...", text_color=SUAVE)
            self._ler_previas(lista)
        else:
            self.lbl_info.configure(text=self.auto.dica_planilha, text_color=SUAVE)
            self.lbl_c3.configure(text="Escolha a planilha para começar.", text_color=SUAVE)

    def adicionar(self, novas):
        """Acrescenta planilhas sem mexer nas que já estão na lista (nem no que está rodando)."""
        novas = self._sem_repetidas(novas, self.planilhas)
        if not novas:
            return
        if not self.ocupada:
            self.usar_planilhas(self.planilhas + novas)
            return
        prox = max(self.num.values(), default=0) + 1
        todas = self.planilhas + novas
        suf = dict(zip(todas, sufixos(todas)))
        for k, p in enumerate(novas):
            self.num[p] = prox + k
            self.suf[p] = suf[p]        # as que já estão rodando mantêm o nome do resultado
        self.planilhas = todas
        self._salvar_lista()
        self._desenhar_lista()
        self.log("Adicionada(s): " + ", ".join(f"[{self.num[p]}] {Path(p).name}" for p in novas)
                 + ". As que estão rodando continuam normalmente.", "info")
        self._ler_previas(novas)

    def _ler_previas(self, ps):
        cfg = self.app.cfg
        itens = [(p, self.suf.get(p, "")) for p in ps]

        def ler():
            out = []
            for p, s in itens:
                try:
                    out.append((p, self.auto.classe(p, cfg, sufixo=s).previa(), None))
                except Exception as e:  # noqa: BLE001
                    out.append((p, None, e))
            return out

        def pronto(res):
            for p, r, e in res:
                if p not in self.planilhas:
                    continue                        # tirada da lista enquanto lia
                if e:
                    self._erro_previa[p] = str(e) if isinstance(e, ErroPlanilha) else f"Erro ao ler: {e}"
                    self.log(f"{Path(p).name}: {self._erro_previa[p]}", "erro")
                else:
                    self._erro_previa.pop(p, None)
                    self._info[p] = r[0]
                    self._previa[p] = (r[1], r[2])
                self._atualizar_linha(p)
            if self.ocupada and not self._parando:
                self._entrar_na_fila([p for p, _, e in res if not e and p in self.planilhas])
            elif not self.ocupada:
                self._mostrar_resumo()
        self.app.tarefa(ler, pronto)

    def _entrar_na_fila(self, ps):
        """Planilhas adicionadas com a automação rodando: entram na fila e começam numa aba nova."""
        em_uso = [str(e.planilha) for _, e in self.app.execucoes()]
        entrou = False
        for p in ps:
            if self._estado.get(p):
                continue
            feitos, total = self._previa.get(p, (0, 0))
            if not total:
                continue
            if feitos >= total:
                self.log(f"[{self.num[p]}] {Path(p).name}: já concluída, fica como está.", "info")
                continue
            if any(self._mesma(p, x) for x in em_uso):
                self._erro_previa[p] = "já está rodando em outra automação"
                self._atualizar_linha(p)
                continue
            self._fila.append((self.num[p], p, self.suf.get(p, "")))
            self._estado[p] = "fila"
            self._atualizar_linha(p)
            entrou = True
        if entrou:
            self._proximas()
            self._prog_texto()

    def _mostrar_resumo(self):
        """Card 3 com o que vai acontecer ao clicar em Iniciar (só com nada rodando)."""
        prontas = [p for p in self.planilhas if p in self._previa]
        if len(prontas) + len(self._erro_previa) < len(self.planilhas):
            return                                   # ainda lendo
        n_erro = sum(1 for p in self.planilhas if p in self._erro_previa)
        if len(self.planilhas) == 1 and not n_erro:
            self.lbl_info.configure(text=self.auto.descrever_info(self._info[prontas[0]]), text_color=SUAVE)
        elif n_erro:
            self.lbl_info.configure(text=f"{n_erro} planilha(s) com problema (em vermelho) ficam de fora. "
                                         "Corrija ou tire da lista com o ×.", text_color=VERMELHO)
        else:
            self.lbl_info.configure(text=self.auto.dica_planilha, text_color=SUAVE)
        feitos = sum(self._previa[p][0] for p in prontas)
        total = sum(self._previa[p][1] for p in prontas)
        self.b_resultado.configure(state="normal" if self._logs_existentes() else "disabled")
        if not total:
            self.lbl_c3.configure(text="Nenhum registro para processar." if not n_erro else
                                  "Nenhuma planilha pronta para rodar.", text_color=VERMELHO)
            self.b_iniciar.configure(state="disabled", text="Iniciar")
            return
        abas = min(len(prontas), int(self.app.cfg.get("max_abas", 3)))
        extra = f" Vão rodar {abas} aba(s) ao mesmo tempo." if len(prontas) > 1 else ""
        if 0 < feitos < total:
            self.lbl_c3.configure(text=f"Já existe resultado: {feitos} de {total} feitos. "
                                       f"Vai continuar do que falta ({total - feitos}).{extra}", text_color=AZUL)
            self.b_iniciar.configure(text=f"Continuar ({total - feitos})")
        elif feitos and feitos == total:
            self.lbl_c3.configure(text=f"Já concluído ({total} registros).{extra}", text_color=VERDE)
            self.b_iniciar.configure(text="Iniciar")
        else:
            self.lbl_c3.configure(text=f"{total} registros para processar.{extra}", text_color=SUAVE)
            self.b_iniciar.configure(text="Iniciar")
        self.b_iniciar.configure(state="normal")

    def retirar(self, p):
        nome = Path(p).name
        est = self._estado.get(p)
        if est in ("rodando", "parando"):
            if not messagebox.askyesno(NOME_APP, f"{nome} está rodando.\n\nParar esta planilha e tirar da lista?\n"
                                       "O que já foi feito fica salvo no resultado, e as outras continuam.",
                                       parent=self):
                return
            self._retirar.add(p)
            ex = self.rodando.get(self.num.get(p))
            if ex:
                ex.parar.set()
            self._estado[p] = "parando"
            self._atualizar_linha(p)
            self.log(f"[{self.num.get(p)}] {nome}: parando para tirar da lista (termina o registro atual e salva).",
                     "aviso")
            return
        if est == "fila":
            self._fila = [x for x in self._fila if x[1] != p]
        self._tirar(p)
        self.log(f"{nome} saiu da lista.", "info")

    def _tirar(self, p):
        if p in self.planilhas:
            self.planilhas.remove(p)
        for d in (self._previa, self._erro_previa, self._info, self._estado):
            d.pop(p, None)
        self._retirar.discard(p)
        self._salvar_lista()
        self._desenhar_lista()
        if not self.ocupada:
            if self.planilhas:
                self._mostrar_resumo()
            else:
                self.usar_planilhas([])
        else:
            self._prog_texto()

    def salvar_modelo(self):
        destino = filedialog.asksaveasfilename(parent=self, title="Salvar planilha modelo",
                                               initialfile=self.auto.modelo_arquivo, defaultextension=".xlsx",
                                               filetypes=[("Excel", "*.xlsx")])
        if destino:
            shutil.copyfile(RAIZ / self.auto.modelo_arquivo, destino)
            abrir_no_sistema(destino)

    # ------------------------------------------------------------------
    def iniciar(self):
        if not self.planilhas or self.ocupada:
            return
        validas = [p for p in self.planilhas if p in self._previa and p not in self._erro_previa
                   and self._previa[p][1]]
        if not validas:
            return
        em_uso = [str(e.planilha) for _, e in self.app.execucoes()]
        repetida = next((p for p in validas if any(self._mesma(p, x) for x in em_uso)), None)
        if repetida:
            self.app.avisar(f"A planilha {Path(repetida).name} já está rodando em outra automação. "
                            "Tire-a da lista (×) ou espere terminar.")
            return
        if self.app.gravando:
            self.app.avisar("Pare a gravação de passos antes de iniciar.")
            return
        if not chrome.aberto():
            if not messagebox.askyesno(NOME_APP, "O Chrome do bot não está aberto.\n\nAbrir agora e começar? "
                                       "Se o FOCO pedir login, faça o login: o bot espera.", parent=self):
                return
        self.app.cfg = config.ler()
        varias = len(validas) > 1
        self._fila = [(self.num[p], p, self.suf.get(p, "")) for p in validas]
        concluidas = [(i, p) for i, p, _ in self._fila if self._previa[p][0] >= self._previa[p][1] > 0]
        if varias and len(concluidas) < len(self._fila):
            # Continuando várias: as que já terminaram ficam como estão, sem perguntar
            self._fila = [x for x in self._fila if (x[0], x[1]) not in concluidas]
        else:
            concluidas = []
        self._prog, self._resumos, self._parando = {}, [], False
        self._estado = {p: "fila" for _, p, _ in self._fila}
        self._inicio = time.time()
        self.log("Iniciando..." + (f" {len(self._fila)} planilhas, até {self.app.cfg.get('max_abas', 3)} "
                                   "abas ao mesmo tempo" if varias else ""), "titulo")
        self._ja_concluidas = concluidas
        for i, p in concluidas:
            self.log(f"[{i}] {Path(p).name}: já concluída, fica como está", "info")
        for p in self._erro_previa:
            self.log(f"[{self.num.get(p)}] {Path(p).name}: fica de fora ({self._erro_previa[p]})", "aviso")
        self._travar(True)
        self._desenhar_lista()
        self._proximas()

    def _proximas(self):
        """Começa as planilhas da fila até o limite de abas."""
        limite = max(1, int(self.app.cfg.get("max_abas", 3)))
        while self._fila and len(self.rodando) < limite and not self._parando and not self.app.fechando:
            i, p, s = self._fila.pop(0)
            varias = len(self.planilhas) > 1
            ex = self.auto.classe(p, self.app.cfg, AvisosTela(self.app, self, i, Path(p).name if varias else ""), s)
            if varias:
                ex.ROTULO = f"{ex.ROTULO} {i}"
                self.log(f"[{i}] {Path(p).name} → aba “[{ex.ROTULO}]”", "titulo")
            self.rodando[i] = ex
            self._estado[p] = "rodando"
            self._atualizar_linha(p)
            self.app.tarefa(ex.rodar, lambda r, i=i, p=p: self._uma_terminou(i, p, r, ""),
                            lambda e, i=i, p=p: self._uma_terminou(i, p, None, e))
        self.app.atualizar_menu()

    def parar(self):
        if not self.ocupada:
            return
        self._parando = True
        for _, p, _ in self._fila:
            self._estado.pop(p, None)
            self._atualizar_linha(p)
        self._fila = []
        for i, ex in self.rodando.items():
            ex.parar.set()
            p = next((x for x, n in self.num.items() if n == i), None)
            if p:
                self._estado[p] = "parando"
                self._atualizar_linha(p)
        self.b_parar.configure(state="disabled", text="Parando...")
        self.log("Parando: termino o registro atual de cada aba e salvo.", "aviso")

    def _travar(self, rodando):
        # "+ Adicionar" fica livre: a planilha nova entra na fila sem mexer nas que estão rodando
        for b in (self.b_iniciar, self.b_escolher):
            b.configure(state="disabled" if rodando else "normal")
        self.b_parar.configure(state="normal" if rodando else "disabled", text="Parar e salvar")
        self.app.telas["Opções"].travar(self.app.executando)
        self.app.atualizar_menu()

    def _uma_terminou(self, ident, planilha, resumo, erro):
        ex = self.rodando.pop(ident, None)
        self._estado.pop(planilha, None)
        retirada = planilha in self._retirar
        if erro:
            self.log(f"{'[' + str(ident) + '] ' if len(self.planilhas) > 1 else ''}Erro: {erro}", "erro")
            try:
                with open(pasta_dados() / "erro_execucao.txt", "w", encoding="utf-8") as f:
                    f.write("".join(traceback.format_exception(erro)))
            except OSError:
                pass
        self._resumos.append((ident, planilha, resumo, str(erro) if erro else "", ex, retirada))
        if retirada:
            self.log(f"[{ident}] {Path(planilha).name}: parada e retirada da lista"
                     + (f" ({resumo['feitos']} de {resumo['total']} salvos)" if resumo else ""), "aviso")
            self._tirar(planilha)
        else:
            self._atualizar_linha(planilha)
        if self._fila and not self._parando and not self.app.fechando:
            self._proximas()
            self._prog_texto()
            return
        if not self.rodando:
            self._terminou()
        else:
            self.app.atualizar_menu()
            self._prog_texto()

    def _terminou(self):
        self._fila = []
        self._travar(False)
        if self.app.fechando:
            if not self.app.executando:
                self.app.destroy()
            return
        if self.app.cfg.get("som_ao_terminar"):
            try:
                if platform.system() == "Windows":
                    import winsound
                    winsound.MessageBeep(winsound.MB_ICONASTERISK)
                else:
                    self.bell()
            except Exception:  # noqa: BLE001
                pass
        resumos = sorted(self._resumos, key=lambda r: r[0])
        duracao = time.time() - self._inicio
        soma = {}
        linhas, arquivos, completo = [], [], True
        feitas = {r[1] for r in resumos}
        ja = getattr(self, "_ja_concluidas", [])
        for i, p in ja:
            linhas.append(f"{i}. {Path(p).name}: já estava concluída")
        for p in self.planilhas:
            i = self.num.get(p, 0)
            if p in self._erro_previa:
                linhas.append(f"{i}. {Path(p).name}: ficou de fora ({self._erro_previa[p]})")
            elif p not in feitas and (i, p) not in ja:
                completo = False
                linhas.append(f"{i}. {Path(p).name}: não começou")
        so_retiradas = bool(resumos) and all(r[5] for r in resumos)
        for ident, p, r, erro, _, retirada in resumos:
            nome = Path(p).name
            if retirada:
                for k, n in (r["contagem"] if r else {}).items():
                    soma[k] = soma.get(k, 0) + n
                if r and r["arquivo"]:
                    arquivos.append(r["arquivo"])
                linhas.append(f"{ident}. {nome}: retirada da lista" + (f" ({r['feitos']} de {r['total']} salvos)"
                                                                         if r else ""))
                continue
            if not r:
                completo = False
                linhas.append(f"{ident}. {nome}: parou com erro: {erro}")
                continue
            for k, n in r["contagem"].items():
                soma[k] = soma.get(k, 0) + n
            if r["arquivo"]:
                arquivos.append(r["arquivo"])
            if r["motivo"]:
                completo = False
                linhas.append(f"{ident}. {nome}: parou ({r['motivo']}), {r['feitos']} de {r['total']}")
            else:
                linhas.append(f"{ident}. {nome}: concluída ({r['total']} registros)")
        linhas.sort(key=lambda x: int(x.split(".")[0]))
        texto = self.auto.classe.MODELO.texto_resumo(soma)
        self.usar_planilhas(self.planilhas)
        if so_retiradas:
            return                                   # a pessoa tirou da lista: o registro já conta o que houve
        if len(resumos) == 1 and len(self.planilhas) == 1 and not ja:
            _, _, r, erro, _, _ = resumos[0]
            if not r:
                messagebox.showerror(NOME_APP, f"Parou.\n\n{erro}", parent=self)
                return
            cab = (f"Parou antes do fim: {r['motivo']}.\nFeitos {r['feitos']} de {r['total']}. "
                   "Para continuar, clique em Continuar.\n\n" if r["motivo"]
                   else f"Concluído em {tempo_legivel(duracao)}.\n\n")
        else:
            cab = (f"{'Concluído' if completo else 'Terminou'} em {tempo_legivel(duracao)}.\n\n"
                   + "\n".join(linhas) + ("\n\nPara continuar o que parou, clique em Continuar." if not completo else "")
                   + "\n\nTotal:\n")
        self.log(cab.strip() + "\n" + texto, "ok" if completo else "aviso")
        for a in arquivos:
            self.log(f"Resultado: {a}", "info")
        messagebox.showinfo(NOME_APP, cab + texto, parent=self)
        if arquivos and completo and self.app.cfg.get("abrir_ao_terminar"):
            for a in arquivos[:4]:
                abrir_no_sistema(a)
            if len(arquivos) > 4:
                abrir_no_sistema(Path(arquivos[0]).parent)

    def _logs_existentes(self):
        prefixo = self.auto.classe.MODELO.prefixo
        out = []
        for p in self.planilhas:
            s = self.suf.get(p, "")
            alvo = prefixo + (f" - {s}" if s else "")
            logs = [x for x in Path(p).parent.glob(f"{glob_escape(alvo)}*.xlsx")
                    if s or not x.stem[len(alvo):].startswith(" - ")]
            logs = [x for x in logs if "(cópia para consulta)" not in x.name]
            if logs:
                out.append(max(logs, key=lambda x: x.stat().st_mtime))
        return out

    def abrir_resultado(self):
        alvos = []
        if self.rodando:
            # Abrir o próprio arquivo travaria a gravação: abre uma cópia
            for ex in self.rodando.values():
                a = Path(ex.caminho_log)
                if a.exists():
                    copia = a.with_name(f"{a.stem} (cópia para consulta).xlsx")
                    shutil.copyfile(a, copia)
                    alvos.append(copia)
        else:
            alvos = self._logs_existentes()
        for a in alvos[:5]:
            abrir_no_sistema(a)

    def abrir_pasta(self):
        abrir_no_sistema(Path(self.planilha).parent if self.planilha else Path.home())


# ===========================================================================
class TelaGravar(ctk.CTkFrame):
    """Grava o que você faz no Chrome do bot, para montar o próximo script."""

    def __init__(self, app: App):
        super().__init__(app.area, fg_color=FUNDO, corner_radius=0)
        self.app = app
        self.gravacao = None
        self.ultimo_zip = None
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        ctk.CTkLabel(self, text="Gravar passos para um novo script", font=fonte(22, True), text_color=TEXTO
                     ).grid(row=0, column=0, sticky="w", padx=24, pady=(20, 4))

        c = Cartao(self)
        c.grid(row=1, column=0, sticky="ew", padx=20, pady=6)
        ctk.CTkLabel(c, text="Faça a tarefa uma vez no Chrome do bot, com um registro de exemplo. O programa anota cada "
                     "clique, o que você digita ou escolhe, as teclas Enter/Tab/Esc e as páginas abertas, e guarda os "
                     "campos, botões e a foto de cada tela. Senhas nunca são gravadas. Nada é clicado ou alterado pelo "
                     "programa.", font=fonte(12), text_color=SUAVE, wraplength=860, justify="left"
                     ).pack(anchor="w", padx=16, pady=(14, 8))
        linha = ctk.CTkFrame(c, fg_color="transparent")
        linha.pack(fill="x", padx=16, pady=4)
        ctk.CTkLabel(linha, text="Nome da gravação", font=fonte(13), text_color=TEXTO).pack(side="left")
        self.nome = ctk.CTkEntry(linha, width=320, font=fonte(13), placeholder_text="ex.: atualizar porte da empresa")
        self.nome.pack(side="left", padx=10)
        self.esconder = ctk.BooleanVar(value=True)
        self.fotos = ctk.BooleanVar(value=True)
        self.sw1 = ctk.CTkSwitch(linha, text="Esconder CPF, CNPJ, telefone e e-mail", variable=self.esconder,
                                 font=fonte(13), progress_color=AZUL)
        self.sw1.pack(side="left", padx=14)
        self.sw2 = ctk.CTkSwitch(linha, text="Guardar fotos das telas", variable=self.fotos, font=fonte(13),
                                 progress_color=AZUL)
        self.sw2.pack(side="left")

        botoes = ctk.CTkFrame(c, fg_color="transparent")
        botoes.pack(fill="x", padx=16, pady=(10, 14))
        self.b_iniciar = botao(botoes, "Começar a gravar", self.iniciar, "vermelho", width=170)
        self.b_iniciar.pack(side="left")
        self.b_pausar = botao(botoes, "Pausar", self.pausar, "neutro", width=110, state="disabled")
        self.b_pausar.pack(side="left", padx=8)
        self.b_tela = botao(botoes, "Guardar esta tela", self.capturar, "neutro", width=160, state="disabled")
        self.b_tela.pack(side="left")
        self.b_parar = botao(botoes, "Parar e salvar", self.parar, "azul", width=150, state="disabled")
        self.b_parar.pack(side="left", padx=8)
        self.lbl_estado = ctk.CTkLabel(botoes, text="", font=fonte(13, True), text_color=VERMELHO)
        self.lbl_estado.pack(side="left", padx=10)

        c2 = Cartao(self)
        c2.grid(row=2, column=0, sticky="nsew", padx=20, pady=(6, 20))
        c2.grid_columnconfigure(0, weight=1)
        c2.grid_rowconfigure(1, weight=1)
        nota = ctk.CTkFrame(c2, fg_color="transparent")
        nota.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 6))
        self.txt_nota = ctk.CTkEntry(nota, font=fonte(13), placeholder_text="Anotação para explicar o passo "
                                     "(ex.: aqui escolho a linha do CNPJ da planilha) e Enter")
        self.txt_nota.pack(side="left", fill="x", expand=True)
        self.txt_nota.bind("<Return>", lambda e: self.anotar())
        self.b_nota = botao(nota, "Anotar", self.anotar, "neutro", width=90, state="disabled")
        self.b_nota.pack(side="left", padx=(8, 0))
        self.lista = ctk.CTkTextbox(c2, font=ctk.CTkFont(family="Consolas", size=12), wrap="word",
                                    fg_color=("#fbfcfe", "#1a1d22"), border_width=1, border_color=BORDA)
        self.lista.grid(row=1, column=0, sticky="nsew", padx=16, pady=6)
        self.lista.configure(state="disabled")
        baixo = ctk.CTkFrame(c2, fg_color="transparent")
        baixo.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 14))
        self.b_abrir = botao(baixo, "Abrir a gravação", self.abrir_gravacao, "neutro", state="disabled")
        self.b_abrir.pack(side="left")
        botao(baixo, "Pasta das gravações", lambda: abrir_no_sistema(self.pasta()), "neutro").pack(side="left", padx=8)
        self.lbl_saida = ctk.CTkLabel(baixo, text="", font=fonte(12), text_color=SUAVE, wraplength=560, justify="left")
        self.lbl_saida.pack(side="left", padx=8)

    @staticmethod
    def pasta():
        p = pasta_dados() / "gravacoes"
        p.mkdir(exist_ok=True)
        return p

    def escrever(self, texto):
        self.lista.configure(state="normal")
        self.lista.insert("end", f"{texto}\n")
        self.lista.see("end")
        self.lista.configure(state="disabled")

    def _botoes(self, gravando):
        self.b_iniciar.configure(state="disabled" if gravando else "normal")
        for b in (self.b_pausar, self.b_tela, self.b_parar, self.b_nota):
            b.configure(state="normal" if gravando else "disabled")
        for w in (self.sw1, self.sw2, self.nome):
            w.configure(state="disabled" if gravando else "normal")
        self.b_pausar.configure(text="Pausar")
        self.b_parar.configure(text="Parar e salvar")
        self.lbl_estado.configure(text="● Gravando" if gravando else "")
        self.after(50, self.app.atualizar_menu)

    def iniciar(self):
        if self.app.executando:
            self.app.avisar("Pare a consulta antes de gravar passos: os dois usam o Chrome do bot.")
            return
        if not chrome.aberto():
            if not messagebox.askyesno(NOME_APP, "O Chrome do bot não está aberto. Abrir agora?\n\n"
                                       "Faça o login antes de começar a gravar.", parent=self):
                return
            if not chrome.abrir():
                self.app.avisar("O Chrome não abriu a tempo. Tente de novo.")
                return
        from ..gravador import Gravacao
        self.lista.configure(state="normal")
        self.lista.delete("1.0", "end")
        self.lista.configure(state="disabled")
        g = Gravacao(self.nome.get(), self.pasta(), chrome.PORTA, self.esconder.get(), self.fotos.get(),
                     ao_passo=lambda t: self.app.na_tela(self.escrever, t))
        self.gravacao = g
        self._botoes(True)
        self.lbl_saida.configure(text="")

        def fim(arquivo):
            self.gravacao = None
            self._botoes(False)
            self.ultimo_zip = arquivo
            self.b_abrir.configure(state="normal")
            self.escrever(f"\nGravação salva: {arquivo}")
            self.lbl_saida.configure(text=f"Envie o arquivo {Path(arquivo).name} para montar o script.")
            if self.app.fechando:
                self.app.destroy()
                return
            if not self.esconder.get() or self.fotos.get():
                self.app.avisar("Gravação salva. Antes de enviar, confira o arquivo: as fotos e os nomes nas telas "
                                "podem ter dados de clientes.")
            abrir_no_sistema(Path(arquivo).parent)

        def erro(e):
            self.gravacao = None
            self._botoes(False)
            self.escrever(f"Erro: {e}")
            if self.app.fechando:
                self.app.destroy()
                return
            self.app.avisar(f"A gravação parou: {e}")
        self.app.tarefa(g.rodar, fim, erro)

    def pausar(self):
        if not self.gravacao:
            return
        pausado = self.b_pausar.cget("text") == "Pausar"
        self.gravacao.pausar(pausado)
        self.b_pausar.configure(text="Continuar" if pausado else "Pausar")
        self.lbl_estado.configure(text="❚❚ Pausado" if pausado else "● Gravando",
                                  text_color=LARANJA if pausado else VERMELHO)

    def capturar(self):
        if self.gravacao:
            self.gravacao.capturar()

    def anotar(self):
        texto = self.txt_nota.get().strip()
        if self.gravacao and texto:
            self.gravacao.anotar(texto)
            self.txt_nota.delete(0, "end")

    def parar(self):
        if self.gravacao:
            self.gravacao.parar()
            self.b_parar.configure(state="disabled", text="Salvando...")

    def abrir_gravacao(self):
        if self.ultimo_zip:
            md = Path(self.ultimo_zip).with_suffix("") / "passos.md"
            abrir_no_sistema(md if md.exists() else Path(self.ultimo_zip).parent)


# ===========================================================================
class TelaOpcoes(ctk.CTkScrollableFrame):

    def __init__(self, app: App):
        super().__init__(app.area, fg_color=FUNDO, corner_radius=0)
        self.app = app
        self.controles = []
        cfg = app.cfg
        ctk.CTkLabel(self, text="Opções", font=fonte(22, True), text_color=TEXTO).pack(anchor="w", padx=24, pady=(20, 4))
        ctk.CTkLabel(self, text="Valem para a próxima consulta. São gravadas neste computador.", font=fonte(12),
                     text_color=SUAVE).pack(anchor="w", padx=24, pady=(0, 10))

        c = self._cartao("Situações que NÃO entram no cadastro",
                         "O bot só anota no resultado. As demais situações ele acessa. No cadastro de responsável, "
                         "vale para CPF e CNPJ, e CPF com Óbito também não entra.")
        self.sit = {}
        linha = ctk.CTkFrame(c, fg_color="transparent")
        linha.pack(anchor="w", padx=16, pady=(0, 14))
        for s in SITUACOES:
            v = ctk.BooleanVar(value=s in cfg["nao_acessar"])
            cb = ctk.CTkCheckBox(linha, text=s, variable=v, font=fonte(13), command=self._salvar_sit)
            cb.pack(side="left", padx=(0, 18))
            self.sit[s] = v
            self.controles.append(cb)

        c = self._cartao("O que pesquisar", "Em cada linha, o CPF vem antes do CNPJ.")
        self.pesq = ctk.StringVar(value=cfg["pesquisar"])
        seg = ctk.CTkSegmentedButton(c, values=["CPF e CNPJ", "Só CNPJ", "Só CPF"], font=fonte(13),
                                     selected_color=AZUL, command=self._salvar_pesq)
        seg.set({"ambos": "CPF e CNPJ", "cnpj": "Só CNPJ", "cpf": "Só CPF"}[cfg["pesquisar"]])
        seg.pack(anchor="w", padx=16, pady=(0, 14))
        self.controles.append(seg)

        c = self._cartao("Execução")
        self._chave(c, "refazer_erros", "Ao continuar uma planilha, refazer os registros que deram erro")
        self._chave(c, "refazer_nao_encontrados", "Ao continuar uma planilha, pesquisar de novo os “Não encontrado”")
        self._chave(c, "rede_lenta", "Rede lenta: esperar o dobro do tempo pelas telas do FOCO")
        self._chave(c, "fechar_abas", "Fechar as abas do FOCO depois de cada pesquisa")
        f = ctk.CTkFrame(c, fg_color="transparent")
        f.pack(anchor="w", padx=16, pady=(4, 14))
        ctk.CTkLabel(f, text="Parar depois de", font=fonte(13), text_color=TEXTO).pack(side="left")
        om = ctk.CTkOptionMenu(f, values=["2", "3", "5", "10"], width=70, font=fonte(13), fg_color=AZUL,
                               command=lambda v: self._gravar(falhas_seguidas=int(v)))
        om.set(str(cfg["falhas_seguidas"]))
        om.pack(side="left", padx=8)
        ctk.CTkLabel(f, text="falhas iguais seguidas", font=fonte(13), text_color=TEXTO).pack(side="left")
        self.controles.append(om)
        f = ctk.CTkFrame(c, fg_color="transparent")
        f.pack(anchor="w", padx=16, pady=(0, 14))
        ctk.CTkLabel(f, text="Com várias planilhas na mesma automação, rodar até", font=fonte(13),
                     text_color=TEXTO).pack(side="left")
        om = ctk.CTkOptionMenu(f, values=["1", "2", "3", "4", "5", "6"], width=60, font=fonte(13), fg_color=AZUL,
                               command=lambda v: self._gravar(max_abas=int(v)))
        om.set(str(cfg.get("max_abas", 3)))
        om.pack(side="left", padx=8)
        ctk.CTkLabel(f, text="abas ao mesmo tempo (as outras esperam na fila)", font=fonte(13),
                     text_color=TEXTO).pack(side="left")
        self.controles.append(om)

        c = self._cartao("Cadastro de responsável")
        self._chave(c, "resp_autorizar_contato", "No cadastro novo (formulário CPE), marcar como Sim as "
                    "autorizações de WhatsApp, ligação e mensagem que estiverem vazias")
        f = ctk.CTkFrame(c, fg_color="transparent")
        f.pack(anchor="w", padx=16, pady=(4, 2))
        ctk.CTkLabel(f, text="Se o relacionamento falhar, tentar", font=fonte(13), text_color=TEXTO).pack(side="left")
        om = ctk.CTkOptionMenu(f, values=["1", "2", "3", "4"], width=60, font=fonte(13), fg_color=AZUL,
                               command=lambda v: self._gravar(resp_tentativas=int(v)))
        om.set(str(app.cfg["resp_tentativas"]))
        om.pack(side="left", padx=6)
        ctk.CTkLabel(f, text="vezes, esperando", font=fonte(13), text_color=TEXTO).pack(side="left")
        om2 = ctk.CTkOptionMenu(f, values=["5", "10", "15", "30", "60"], width=60, font=fonte(13), fg_color=AZUL,
                                command=lambda v: self._gravar(resp_espera=int(v)))
        om2.set(str(app.cfg["resp_espera"]))
        om2.pack(side="left", padx=6)
        ctk.CTkLabel(f, text="segundos entre elas", font=fonte(13), text_color=TEXTO).pack(side="left")
        ctk.CTkLabel(c, text="Entre as tentativas a página do CNPJ é recarregada. Se o CPF acabou de ser cadastrado, "
                     "a espera é o dobro.", font=fonte(12), text_color=SUAVE).pack(anchor="w", padx=16, pady=(0, 14))
        self.controles += [om, om2]

        c = self._cartao("Atualização de PCD")
        self._chave(c, "pcd_remover_outros", "Deixar os tipos iguais aos da planilha (tira do FOCO os tipos que não "
                    "estão na planilha)", ultimo=True)

        c = self._cartao("Ao terminar")
        self._chave(c, "abrir_ao_terminar", "Abrir o resultado no Excel")
        self._chave(c, "som_ao_terminar", "Tocar um aviso sonoro", ultimo=True)

        c = self._cartao("Aparência")
        tema = ctk.CTkSegmentedButton(c, values=["Claro", "Escuro", "Sistema"], font=fonte(13), selected_color=AZUL,
                                      command=self._tema)
        tema.set(cfg["tema"])
        tema.pack(anchor="w", padx=16, pady=(0, 14))

    def _cartao(self, titulo, sub=""):
        c = Cartao(self, titulo)
        c.pack(fill="x", padx=20, pady=6)
        if sub:
            ctk.CTkLabel(c, text=sub, font=fonte(12), text_color=SUAVE).pack(anchor="w", padx=16, pady=(0, 8))
        return c

    def _chave(self, c, chave, texto, ultimo=False):
        v = ctk.BooleanVar(value=bool(self.app.cfg[chave]))
        sw = ctk.CTkSwitch(c, text=texto, variable=v, font=fonte(13), progress_color=AZUL,
                           command=lambda: self._mudou(chave, v.get()))
        sw.pack(anchor="w", padx=16, pady=(2, 14 if ultimo else 6))
        self.controles.append(sw)

    def _gravar(self, **kw):
        self.app.cfg = config.gravar(**kw)

    def _mudou(self, chave, valor):
        self._gravar(**{chave: valor})
        if chave in ("refazer_erros", "refazer_nao_encontrados"):
            # O botão Continuar (N) depende disso
            for nome in ("Consulta", "Atualizar PCD", "Cadastrar responsável"):
                tela = self.app.telas[nome]
                if tela.planilhas and not tela.ocupada:
                    tela.usar_planilhas(tela.planilhas)

    def _salvar_sit(self):
        self._gravar(nao_acessar=[s for s, v in self.sit.items() if v.get()])

    def _salvar_pesq(self, valor):
        self._gravar(pesquisar={"CPF e CNPJ": "ambos", "Só CNPJ": "cnpj", "Só CPF": "cpf"}[valor])
        tela = self.app.telas["Consulta"]
        if tela.planilhas and not tela.ocupada:
            tela.usar_planilhas(tela.planilhas)

    def _tema(self, valor):
        self._gravar(tema=valor)
        ctk.set_appearance_mode({"Claro": "light", "Escuro": "dark"}.get(valor, "system"))

    def travar(self, rodando):
        for w in self.controles:
            w.configure(state="disabled" if rodando else "normal")


# ===========================================================================
class TelaVersoes(ctk.CTkScrollableFrame):

    def __init__(self, app: App):
        super().__init__(app.area, fg_color=FUNDO, corner_radius=0)
        self.app = app
        self.nova = None
        ctk.CTkLabel(self, text="Versões", font=fonte(22, True), text_color=TEXTO).pack(anchor="w", padx=24, pady=(20, 10))
        c = Cartao(self, f"Versão instalada: {A.versao_local()}")
        c.pack(fill="x", padx=20, pady=6)
        self.lbl = ctk.CTkLabel(c, text=f"O programa se atualiza pelo GitHub: {A.REPOSITORIO}", font=fonte(12),
                                text_color=SUAVE, wraplength=820, justify="left")
        self.lbl.pack(anchor="w", padx=16)
        linha = ctk.CTkFrame(c, fg_color="transparent")
        linha.pack(fill="x", padx=16, pady=14)
        self.b = botao(linha, "Procurar atualização", self.procurar, width=220)
        self.b.pack(side="left")
        self.auto = ctk.BooleanVar(value=app.cfg["atualizar_sozinho"])
        ctk.CTkSwitch(linha, text="Atualizar sozinho ao abrir o programa", variable=self.auto, font=fonte(13),
                      progress_color=AZUL, command=lambda: config.gravar(atualizar_sozinho=self.auto.get())
                      ).pack(side="left", padx=20)

        c = Cartao(self, "Voltar para outra versão")
        c.pack(fill="x", padx=20, pady=6)
        ctk.CTkLabel(c, text="Planilhas, resultados e opções não mudam. Cada atualização guarda a versão anterior aqui.",
                     font=fonte(12), text_color=SUAVE).pack(anchor="w", padx=16)
        self.lista = ctk.CTkFrame(c, fg_color="transparent")
        self.lista.pack(fill="x", padx=12, pady=(6, 14))

        c = Cartao(self, "O que mudou")
        c.pack(fill="x", padx=20, pady=(6, 20))
        t = ctk.CTkTextbox(c, font=fonte(13), wrap="word", height=260, fg_color=("#fbfcfe", "#1a1d22"))
        t.insert("1.0", A.novidades() or "Sem anotações.")
        t.configure(state="disabled")
        t.pack(fill="x", padx=16, pady=(0, 16))

    def ao_mostrar(self):
        if self.nova:
            self.b.configure(text=f"Instalar a versão {self.nova.nome}")
            self.lbl.configure(text=f"Há uma versão nova: {self.nova.nome}.", text_color=VERDE)
        self._listar(A.backups())

        def publicadas():
            try:
                return A.versoes_publicadas()
            except A.ErroAtualizacao:
                return []
        self.app.tarefa(publicadas, lambda vs: self._listar(
            A.backups() + [v for v in vs if v.numero != A.tupla(A.versao_local())]), lambda e: None)

    def _listar(self, vs):
        for w in self.lista.winfo_children():
            w.destroy()
        for v in vs[:15]:
            f = ctk.CTkFrame(self.lista, fg_color=("#f6f8fb", "#262a31"), corner_radius=8)
            f.pack(fill="x", pady=2)
            ctk.CTkLabel(f, text=f"Versão {v.nome}", font=fonte(13, True), text_color=TEXTO).pack(side="left", padx=12, pady=6)
            ctk.CTkLabel(f, text=v.notas if v.arquivo else "publicada no GitHub", font=fonte(12),
                         text_color=SUAVE).pack(side="left", padx=8)
            botao(f, "Usar esta", lambda v=v: self.instalar(v), "neutro", width=100, height=28).pack(side="right", padx=8)
        if not vs:
            ctk.CTkLabel(self.lista, text="Ainda não há outra versão.", font=fonte(12), text_color=SUAVE
                         ).pack(anchor="w", padx=6, pady=6)

    def procurar(self):
        if self.nova:
            return self.instalar(self.nova)
        self.b.configure(state="disabled", text="Procurando...")

        def pronto(v):
            self.nova = v
            self.b.configure(state="normal", text=f"Instalar a versão {v.nome}" if v else "Procurar atualização")
            self.lbl.configure(text=f"Há uma versão nova: {v.nome}." if v else "Você já está na versão mais nova.",
                               text_color=VERDE)

        def erro(e):
            self.b.configure(state="normal", text="Procurar atualização")
            self.lbl.configure(text=str(e), text_color=VERMELHO)
        self.app.tarefa(lambda: A.procurar(15), pronto, erro)

    def instalar(self, v):
        if self.app.executando:
            self.app.avisar("Pare a consulta antes de trocar de versão.")
            return
        if not messagebox.askyesno(NOME_APP, f"Usar a versão {v.nome}?\n\nO programa vai fechar e abrir de novo.",
                                   parent=self):
            return
        self.b.configure(state="disabled", text="Instalando...")

        def pronto(_):
            if A.tupla(v.nome) < A.tupla(__version__):
                # Voltou de propósito: não reinstala a nova sozinho ao abrir
                config.gravar(atualizar_sozinho=False)
                messagebox.showinfo(NOME_APP, "A atualização automática foi desligada para manter esta versão. "
                                    "Religue em Versões quando quiser.", parent=self)
            else:
                config.gravar(pular_versao="")
            A.reiniciar()
            self.app.destroy()

        def erro(e):
            self.b.configure(state="normal", text="Procurar atualização")
            messagebox.showerror(NOME_APP, str(e), parent=self)
        self.app.tarefa(lambda: A.instalar(v), pronto, erro)


# ===========================================================================
class TelaAjuda(ctk.CTkScrollableFrame):

    PASSOS = (
        "Clique em “Abrir Chrome” e faça o login no FOCO na janela que abrir.",
        "Escolha a planilha. Ela precisa de uma coluna CPF e/ou CNPJ na primeira linha "
        "(as outras colunas, como Mensagem e E-Mail, são ignoradas). Zeros à esquerda são completados.",
        "Clique em Iniciar. Em cada linha o bot pesquisa o CPF e depois o CNPJ, lê a Situação Cadastral e entra "
        "no cadastro, menos nas situações marcadas em Opções (Baixada e Suspensa).",
        "O resultado (Log_Final.xlsx) fica na pasta da planilha, com as abas Resultado, Baixadas e Suspensas, e Resumo. "
        "Ele é salvo a cada registro.",
        "Para interromper, clique em “Parar e salvar”. Para continuar outro dia, escolha a mesma planilha "
        "(sem mudar a ordem das linhas) e clique em Continuar.",
    )

    def __init__(self, app: App):
        super().__init__(app.area, fg_color=FUNDO, corner_radius=0)
        self.app = app
        ctk.CTkLabel(self, text="Ajuda", font=fonte(22, True), text_color=TEXTO).pack(anchor="w", padx=24, pady=(20, 10))
        c = Cartao(self, "Como usar")
        c.pack(fill="x", padx=20, pady=6)
        for i, p in enumerate(self.PASSOS, 1):
            f = ctk.CTkFrame(c, fg_color="transparent")
            f.pack(fill="x", padx=16, pady=4)
            ctk.CTkLabel(f, text=str(i), width=24, height=24, corner_radius=12, fg_color=AZUL, text_color="white",
                         font=fonte(12, True)).pack(side="left", anchor="n", padx=(0, 10))
            ctk.CTkLabel(f, text=p, font=fonte(13), text_color=TEXTO, wraplength=780, justify="left").pack(side="left")
        ctk.CTkFrame(c, height=10, fg_color="transparent").pack()

        c = Cartao(self, "Ferramentas")
        c.pack(fill="x", padx=20, pady=6)
        for texto, sub, cmd in (
            ("Mapear a tela do FOCO", "Se o bot não achar algum campo: abra a tela no Chrome do bot e clique aqui. "
             "Gera o arquivo mapa_tela.txt para enviar ao suporte.", self.mapear),
            ("Criar atalho na Área de Trabalho", "Abre o programa com dois cliques.", self.atalho),
            ("Abrir a pasta de erros", "Fotos e listas de campos de cada erro da última planilha.", self.pasta_erros),
            ("Gravar passos para um novo script", "Anota tudo o que você faz no Chrome do bot e as telas visitadas.",
             lambda: self.app.mostrar("Gravar passos")),
            ("Abrir a pasta de configuração", "Opções, registros e versões anteriores deste computador.",
             lambda: abrir_no_sistema(pasta_dados())),
        ):
            f = ctk.CTkFrame(c, fg_color="transparent")
            f.pack(fill="x", padx=16, pady=6)
            botao(f, texto, cmd, "neutro", width=260).pack(side="left")
            ctk.CTkLabel(f, text=sub, font=fonte(12), text_color=SUAVE, wraplength=520, justify="left"
                         ).pack(side="left", padx=14)
        ctk.CTkFrame(c, height=8, fg_color="transparent").pack()

    def mapear(self):
        if self.app.executando:
            self.app.avisar("Pare a consulta antes de mapear a tela.")
            return
        if not chrome.aberto():
            self.app.avisar("Abra o Chrome do bot e deixe a tela do FOCO que quer mapear aberta.")
            return
        from ..mapear import mapear
        saida = (Path(self.app.planilha).parent if self.app.planilha else pasta_dados()) / "mapa_tela.txt"

        def pronto(total):
            if total is None:
                self.app.avisar("Nenhuma aba do FOCO aberta no Chrome do bot.")
                return
            self.app.avisar(f"Mapa gravado ({total} pontos encontrados na tela):\n{saida}\n\n"
                            "Ele esconde CPF, CNPJ, telefone e e-mail, mas pode ter nomes de clientes. "
                            "Confira antes de enviar.")
            abrir_no_sistema(saida.parent)
        self.app.tarefa(lambda: mapear(saida, chrome.PORTA), pronto)

    def atalho(self):
        vbs = RAIZ / "Criar atalho na Area de Trabalho.vbs"
        if platform.system() != "Windows":
            self.app.avisar("O atalho só pode ser criado no Windows.")
            return
        subprocess.Popen(["wscript.exe", str(vbs)])

    def pasta_erros(self):
        if self.app.planilha:
            p = Path(self.app.planilha).parent / "erros_consulta"
            if p.exists():
                abrir_no_sistema(p)
                return
        self.app.avisar("Ainda não há erros registrados para a planilha escolhida.")


def rodar():
    App().mainloop()


if __name__ == "__main__":
    sys.exit(rodar())
