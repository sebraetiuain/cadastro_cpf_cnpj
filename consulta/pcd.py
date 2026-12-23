"""Atualização de Pessoa com deficiência (PCD) no cadastro de pessoa física do FOCO.

Planilha: CPF | PCD (Sim, Não, Não Informado ou Prefiro não informar) | Tipo (um ou mais, separados por ; ).
Pesquisar o CPF > Continuar > lápis "Editar Pessoa com deficiência" > escolher a opção de PCD >
no grupo "Deficiência" passar os tipos de "Disponíveis" para "Escolhidos" > Salvar.
"""
from __future__ import annotations

import re
import time
from dataclasses import dataclass, field

from playwright.sync_api import Error as ErroPlaywright

from . import relatorio
from .documentos import _linhas, cpf_valido, texto_celula
from .execucao import Execucao
from .foco import TEMPO_CADASTRO, TEMPO_ELEMENTO, Falha, Foco, PrecisaLogin, exato, normalizar

# Exatamente como no FOCO
TIPOS = ("Física/Motora", "Visual", "Auditiva", "Transtorno do Espectro Autista (TEA)", "Intelectual")
CAMPO_PCD = "Pessoa com deficiência"
GRUPO_TIPOS = "Deficiência"
SIM, NAO, NAO_INFORMADO, PREFIRO_NAO_INFORMAR = "Sim", "Não", "Não Informado", "Prefiro não informar"

_RECONHECER = (
    (re.compile(r"fisic|motor"), "Física/Motora"),
    (re.compile(r"visual"), "Visual"),
    (re.compile(r"auditiv"), "Auditiva"),
    (re.compile(r"autis|\btea\b|espectro"), "Transtorno do Espectro Autista (TEA)"),
    (re.compile(r"intelect"), "Intelectual"),
)


def ler_tipos(texto) -> tuple[list[str], str]:
    """(tipos na ordem do FOCO, parte não reconhecida). Vários tipos: separe por ; , | ou " e "."""
    n = normalizar(texto)
    if not n:
        return [], ""
    achados, sobra = set(), []
    for parte in re.split(r"[;,|+\n]|\s+e\s+", n):
        parte = parte.strip(" .-")
        if not parte:
            continue
        deste = {tipo for regra, tipo in _RECONHECER if regra.search(parte)}
        if deste:
            achados |= deste
        else:
            sobra.append(parte)
    return [t for t in TIPOS if t in achados], ", ".join(sobra)


def ler_sim_nao(texto) -> str:
    n = normalizar(texto)
    if n in ("sim", "s", "1", "x", "true", "verdadeiro", "yes", "pcd"):
        return SIM
    if n in ("nao", "n", "0", "false", "falso", "no", "nao pcd"):
        return NAO
    if n == normalizar(NAO_INFORMADO):
        return NAO_INFORMADO
    if n == normalizar(PREFIRO_NAO_INFORMAR):
        return PREFIRO_NAO_INFORMAR
    return ""


@dataclass
class RegistroPCD:
    linha: int
    original: str
    cpf: str
    pcd: str
    tipos: list[str] = field(default_factory=list)
    texto_tipo: str = ""
    texto_pcd: str = ""
    problema: str = ""

    @property
    def chave(self):
        return (str(self.linha), self.cpf or self.original)


_COL_CPF = {"CPF", "CPFCNPJ", "DOCUMENTO"}
_COL_PCD = {"PCD", "PESSOACOMDEFICIENCIA", "EPCD", "DEFICIENTE", "POSSUIDEFICIENCIA"}
_COL_TIPO = {"TIPO", "TIPODEFICIENCIA", "TIPODEDEFICIENCIA", "TIPOPCD", "DEFICIENCIA", "TIPOS", "DEFICIENCIAS"}


def ler_planilha_pcd(caminho):
    from pathlib import Path
    from .documentos import ErroPlanilha
    linhas = _linhas(Path(caminho))
    cab = [re.sub(r"[^A-Z]", "", normalizar(texto_celula(c)).upper()) for c in (next(linhas, None) or [])]

    def coluna(nomes):
        return next((i for i, c in enumerate(cab) if c in nomes), None)
    icpf, ipcd, itipo = coluna(_COL_CPF), coluna(_COL_PCD), coluna(_COL_TIPO)
    if icpf is None or ipcd is None:
        raise ErroPlanilha("A planilha precisa das colunas CPF e PCD na primeira linha (e Tipo para quem é PCD).")

    regs, vazias = [], 0
    for n, v in enumerate(linhas, start=2):
        v = list(v or [])
        if not any(texto_celula(x) for x in v):
            continue
        pega = lambda i: texto_celula(v[i]) if i is not None and i < len(v) else ""  # noqa: E731
        original, texto_pcd, texto_tipo = pega(icpf), pega(ipcd), pega(itipo)
        if not original:
            vazias += 1
            continue
        cpf = re.sub(r"\D", "", original).zfill(11)
        pcd = ler_sim_nao(texto_pcd)
        tipos, sobra = ler_tipos(texto_tipo)
        problema = ""
        if not cpf_valido(cpf):
            problema, cpf = "CPF inválido", ""
        elif not pcd:
            problema = (f"PCD vazio ou inválido ({texto_pcd or 'vazio'}): "
                        f"use {SIM}, {NAO}, {NAO_INFORMADO} ou {PREFIRO_NAO_INFORMAR}")
        elif pcd == SIM and not tipos:
            problema = f"PCD SIM sem tipo reconhecido ({texto_tipo or 'vazio'})"
        elif pcd == SIM and sobra:
            problema = f"Tipo não reconhecido: “{sobra}”. Use exatamente como no FOCO"
        regs.append(RegistroPCD(n, original, cpf, pcd, tipos if pcd == SIM else [], texto_tipo, texto_pcd, problema))
    info = {"linhas": len(regs) + vazias, "linhas_vazias": vazias, "sim": sum(r.pcd == SIM for r in regs),
            "nao": sum(r.pcd == NAO for r in regs),
            "nao_informado": sum(r.pcd == NAO_INFORMADO for r in regs),
            "prefiro_nao_informar": sum(r.pcd == PREFIRO_NAO_INFORMAR for r in regs),
            "invalidos": sum(bool(r.problema) for r in regs)}
    return regs, info


def formatar(pcd, tipos) -> str:
    if not pcd:
        return ""
    return f"{pcd}: {'; '.join(tipos)}" if tipos else pcd


# ---------------------------------------------------------------------------
# Resultado (Log_PCD.xlsx)
# ---------------------------------------------------------------------------
def _categoria(r) -> str:
    st = r.get("Status", "")
    for prefixo, cat in (("Atualizado", "atualizado"), ("Já estava", "ja_correto"),
                         ("Não encontrado", "nao_encontrado"), ("Sem cadastro", "sem_cadastro"),
                         ("Não atualizado", "invalido"), ("Erro", "erro")):
        if st.startswith(prefixo):
            return cat
    return "outros"


MODELO_PCD = relatorio.Modelo(
    nome_arquivo="Log_PCD.xlsx",
    colunas=["Linha", "CPF", "PCD (planilha)", "Tipo (planilha)", "Origem", "Antes no FOCO", "Depois no FOCO", "Status"],
    larguras=[8, 15, 25, 40, 16, 45, 45, 60],
    chave="CPF",
    categoria=_categoria,
    categorias={
        "atualizado": ("Atualizados", "verde"),
        "ja_correto": ("Já estavam corretos", "azul"),
        "nao_encontrado": ("Não encontrados", "amarelo"),
        "sem_cadastro": ("Sem cadastro no FOCO (só CPE)", "amarelo"),
        "invalido": ("Linhas com problema na planilha", "cinza"),
        "erro": ("Com erro", "erro"),
    },
    aba_extra=("Para conferir", lambda r: _categoria(r) in ("erro", "invalido", "nao_encontrado", "sem_cadastro")
               or "conferir" in r.get("Status", "")),
    texto_coluna=["CPF"],
)


# ---------------------------------------------------------------------------
# Passos no FOCO
# ---------------------------------------------------------------------------
class FocoPCD(Foco):

    def __init__(self, *a, remover_outros=True, **kw):
        kw.pop("nao_acessar", None)
        super().__init__(*a, **kw)
        self.remover_outros = remover_outros

    # ----------------------------------------------------------- localizar
    def _combo(self, tempo=None):
        return self._esperar(f"o campo “{CAMPO_PCD}”", tempo or self._t(TEMPO_ELEMENTO),
                             lambda q: q.get_by_role("combobox", name=exato(CAMPO_PCD)))

    def _valor_combo(self):
        c = self._combo()
        texto = (c.inner_text() or "").strip()
        valor = ler_sim_nao(texto)
        if valor:
            return valor
        v = (c.get_attribute("data-value") or texto).strip()
        return "" if v.startswith("-") else v

    def _grupo(self):
        return self._visivel(lambda q: q.get_by_role("group", name=exato(GRUPO_TIPOS)))

    def _opcoes(self, grupo, lista):
        try:
            return [" ".join(o.inner_text().split())
                    for o in grupo.get_by_role("listbox", name=lista, exact=True).get_by_role("option").all()]
        except ErroPlaywright:
            return []

    def _lapis(self):
        """Lápis do campo: rola a página e abre Detalhes se ele ainda não apareceu."""
        nome = f"Editar {CAMPO_PCD}"
        inicio, abriu, rolagem = time.time(), False, 3.0
        while True:
            b = self._visivel(lambda q: q.get_by_role("button", name=exato(nome)))
            if b:
                return b
            passou = time.time() - inicio
            if self._pediu_login():
                raise PrecisaLogin()
            if passou > self._t(TEMPO_CADASTRO):
                raise Falha(f"não achei o lápis “{nome}” no cadastro")
            if passou > 2 and not abriu:
                abriu = True
                aba = self._visivel(lambda q: q.get_by_role("tab", name=re.compile(r"^\s*Detalhes\b", re.I)))
                if aba and aba.get_attribute("aria-selected") != "true":
                    self._clicar(aba)
                    self.log("   aba Detalhes aberta")
            elif passou > rolagem:
                rolagem += 0.8
                self.pagina.mouse.wheel(0, 450)
            self.pagina.wait_for_timeout(200)

    def _esperar_registro(self):
        """'conta' quando abriu o cadastro existente; 'cpe' quando abriu o formulário de criação."""
        fim = time.time() + self._t(TEMPO_CADASTRO)
        while time.time() < fim:
            if "/lightning/r/Account/" in self.pagina.url:
                return "conta"
            if self._formulario_cpe():
                return "cpe"
            if self._pediu_login():
                raise PrecisaLogin()
            self.pagina.wait_for_timeout(200)
        raise Falha("o cadastro não abriu depois de Continuar")

    # ----------------------------------------------------------- editar
    def _escolher_pcd(self, valor):
        if self._valor_combo() == valor:
            return
        for _ in range(3):
            self._clicar(self._combo())
            try:
                opcao = self._esperar(f"a opção “{valor}”", 6,
                                      lambda q: q.locator(f'lightning-base-combobox-item[data-value="{valor}"]'),
                                      lambda q: q.get_by_role("option", name=exato(valor)))
            except Falha:
                continue
            self._clicar(opcao)
            fim = time.time() + 4
            while time.time() < fim:
                if self._valor_combo() == valor:
                    return
                self.pagina.wait_for_timeout(150)
        raise Falha(f"não consegui escolher “{valor}” em {CAMPO_PCD}")

    def _mover(self, tipo, de):
        """Passa um tipo de uma lista para a outra e confere."""
        para = "Escolhidos" if de == "Disponíveis" else "Disponíveis"
        grupo = self._grupo()
        if not grupo:
            raise Falha(f"o grupo “{GRUPO_TIPOS}” não apareceu")
        opcao = grupo.get_by_role("listbox", name=de, exact=True).get_by_role("option", name=tipo, exact=True)
        if not opcao.count():
            raise Falha(f"a opção “{tipo}” não está em {de}")
        for _ in range(3):
            opcao.first.click(timeout=5000)
            self.pagina.wait_for_timeout(150)
            self._clicar(grupo.get_by_role("button", name=f"Mover a seleção para {para}", exact=True))
            fim = time.time() + 3
            while time.time() < fim:
                if tipo in self._opcoes(grupo, para):
                    return
                self.pagina.wait_for_timeout(150)
        raise Falha(f"não consegui passar “{tipo}” para {para}")

    def _ajustar_tipos(self, desejados):
        fim = time.time() + self._t(TEMPO_ELEMENTO)
        while not self._grupo():
            if time.time() > fim:
                raise Falha(f"o grupo “{GRUPO_TIPOS}” não apareceu depois de escolher Sim")
            self.pagina.wait_for_timeout(200)
        grupo = self._grupo()
        escolhidos = self._opcoes(grupo, "Escolhidos")
        if self.remover_outros:
            for t in escolhidos:
                if t not in desejados:
                    self.log(f" • Tirar “{t}”")
                    self._mover(t, "Escolhidos")
        for t in desejados:
            if t not in escolhidos:
                self.log(f" • Escolher “{t}”")
                self._mover(t, "Disponíveis")
        return self._opcoes(self._grupo(), "Escolhidos")

    def _erros_na_tela(self):
        textos = []
        for quadro in self.pagina.frames:
            try:
                for e in quadro.locator(
                        ".slds-form-element__help, records-record-edit-error, .pageLevelErrors, "
                        "force-record-edit-error-header, .slds-popover_error, .forcePageError").all():
                    if e.is_visible():
                        t = " ".join(e.inner_text().split())
                        if t and t not in textos:
                            textos.append(t)
            except ErroPlaywright:
                continue
        return "; ".join(textos)[:300]

    def _salvar(self):
        self._clicar(self._botao("Salvar", exato("Salvar")))
        inicio = time.time()
        while time.time() - inicio < self._t(30):
            self.pagina.wait_for_timeout(300)
            if not self._visivel(lambda q: q.locator("button[name='SaveEdit']")):
                return ""
            if time.time() - inicio > 2:
                erro = self._erros_na_tela()
                if erro:
                    return erro
        return "o Salesforce não confirmou o salvamento"

    def _cancelar(self):
        try:
            self._sair_sem_salvar()
            self.pagina.wait_for_timeout(400)
            self._descartar_se_perguntar()
        except ErroPlaywright:
            pass

    def _exibido(self, rotulo):
        """Valor do campo na tela de leitura (depois de salvar)."""
        for quadro in self.pagina.frames:
            try:
                blocos = quadro.locator(".slds-form-element").filter(
                    has=quadro.locator("span, label, dt").filter(has_text=exato(rotulo)))
                for b in reversed(blocos.all()):
                    if not b.is_visible():
                        continue
                    linhas = [x.strip() for x in b.inner_text().splitlines()]
                    linhas = [x for x in linhas if re.search(r"\w", x) and normalizar(x) != normalizar(rotulo)
                              and not x.startswith(("Editar", "Ajuda", "Informações"))]
                    return " ".join(linhas)
            except ErroPlaywright:
                continue
        return None

    # ----------------------------------------------------------- tudo
    @staticmethod
    def resultado(status, origem="", antes="", depois="", falhou=""):
        return {"Origem": origem, "Antes no FOCO": antes, "Depois no FOCO": depois, "Status": status,
                "_falhou": falhou}

    def atualizar_pcd(self, cpf, pcd, tipos):
        origem = antes = ""
        editando = False
        etapa = "abrir a tela Buscar Cliente"
        try:
            self.voltar_para_pesquisa()
            campo = self._escolher_tipo("CPF")
            etapa = "preencher o CPF"
            self.log(f" • Preencher CPF: {cpf}")
            self._preencher(campo, "CPF", cpf)
            etapa = "clicar em Buscar"
            avisos = self._avisos_sem_resultado()
            self._clicar(self._botao("Buscar", exato("Buscar")))
            etapa = "ler o resultado da pesquisa"
            achado = self._achar_linha("CPF", cpf, avisos)
            if not achado:
                return self.resultado("Não encontrado na pesquisa")
            linha, texto, obs = achado
            origem = self._celula(linha, "Origem") or self._origem(texto)
            self.log(f" • Resultado encontrado (origem: {origem})")

            etapa = "acessar o cadastro"
            self._marcar_linha(linha)
            self._clicar(self._botao("Continuar", re.compile("Continuar", re.I)))
            if self._esperar_registro() == "cpe":
                self._cancelar()
                return self.resultado("Sem cadastro no FOCO (só na base CPE) - não atualizado", origem)
            self.log(" • Cadastro aberto")

            etapa = "abrir a edição de Pessoa com deficiência"
            self._clicar(self._lapis())
            editando = True
            self._combo(self._t(TEMPO_ELEMENTO))
            grupo = self._grupo()
            antes_pcd = self._valor_combo()
            antes_tipos = self._opcoes(grupo, "Escolhidos") if grupo else []
            antes = formatar(antes_pcd, antes_tipos)
            self.log(f" • No FOCO: {antes or '(vazio)'} → planilha: {formatar(pcd, tipos)}")

            if pcd == SIM:
                ok = antes_pcd == SIM and (set(antes_tipos) == set(tipos) if self.remover_outros
                                           else set(tipos) <= set(antes_tipos))
            else:
                ok = antes_pcd == pcd and not antes_tipos
            if ok:
                self._cancelar()
                return self.resultado("Já estava correto" + obs, origem, antes, antes)

            etapa = "preencher Pessoa com deficiência"
            if pcd == SIM:
                self._escolher_pcd(SIM)
                etapa = "escolher os tipos de deficiência"
                escolhidos = self._ajustar_tipos(tipos)
            else:
                grupo = self._grupo()
                if grupo:
                    for t in self._opcoes(grupo, "Escolhidos"):
                        self.log(f" • Tirar “{t}”")
                        self._mover(t, "Escolhidos")
                self._escolher_pcd(pcd)
                escolhidos = []
            esperado = formatar(self._valor_combo(), escolhidos)

            etapa = "salvar"
            self.log(" • Salvar")
            erro = self._salvar()
            if erro:
                self.log(f" ✖ O FOCO não salvou: {erro}")
                self._registrar_erro(cpf)
                self._cancelar()
                return self.resultado(f"Erro ao salvar: {erro}", origem, antes, falhou="salvar")
            editando = False

            exibido_pcd = self._exibido(CAMPO_PCD)
            exibido_tipos = self._exibido(GRUPO_TIPOS) if pcd == SIM else ""
            depois = esperado
            status = "Atualizado" + obs
            if exibido_pcd is not None:
                tipos_tela = sorted(t for t in TIPOS if t in (exibido_tipos or ""))
                if normalizar(exibido_pcd) != normalizar(pcd) or (pcd == SIM and tipos_tela != sorted(tipos)):
                    status = "Atualizado - conferir: a tela mostra outro valor"
                depois = formatar(exibido_pcd, [t for t in TIPOS if t in tipos_tela])
            return self.resultado(status, origem, antes, depois)

        except (Falha, ErroPlaywright) as e:
            if self.pagina.is_closed():
                raise
            if self._pediu_login():
                raise PrecisaLogin() from e
            motivo = (str(e).strip().splitlines() or [""])[0]
            self.log(f" ✖ Falha ao {etapa}: {motivo}")
            self._registrar_erro(cpf)
            if editando:
                self._cancelar()
            return self.resultado(f"Erro ao {etapa}: {motivo}", origem, antes, falhou=etapa)


# ---------------------------------------------------------------------------
class ExecucaoPCD(Execucao):

    MODELO = MODELO_PCD
    ROTULO = "PCD"
    COR = "#7b3fb5"

    def ler_documentos(self):
        return ler_planilha_pcd(self.planilha)

    def descrever_planilha(self, info, total):
        return (f"Planilha: {self.planilha.name} — {total} CPF ({info['sim']} PCD SIM, {info['nao']} NÃO, "
                f"{info['nao_informado']} {NAO_INFORMADO}, {info['prefiro_nao_informar']} {PREFIRO_NAO_INFORMAR}, "
                f"{info['invalidos']} com problema)")

    def titulo_registro(self, d):
        return f"linha {d.linha}: CPF {d.cpf or d.original} → {formatar(d.pcd, d.tipos) or '?'}"

    def criar_foco(self, **kw):
        return FocoPCD(**kw, remover_outros=self.cfg.get("pcd_remover_outros", True))

    def precisa_navegador(self, d):
        return not d.problema

    def processar(self, foco, d):
        base = {"Linha": d.linha, "CPF": d.cpf or d.original, "PCD (planilha)": d.texto_pcd,
                "Tipo (planilha)": d.texto_tipo}
        if d.problema:
            return {**base, **FocoPCD.resultado(f"Não atualizado - {d.problema}")}
        return {**base, **foco.atualizar_pcd(d.cpf, d.pcd, d.tipos)}

    def linha_resultado(self, r):
        return f"→ {r['Status']}" + (f" | antes: {r['Antes no FOCO']}" if r.get("Antes no FOCO") else "") + \
            (f" | depois: {r['Depois no FOCO']}" if r.get("Depois no FOCO") else "")
