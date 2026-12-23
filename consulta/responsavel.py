"""Cadastro do responsável (CPF) e da empresa (CNPJ) e relacionamento como Representante.

Planilha: uma linha por par CPF (responsável) + CNPJ (empresa); Telefone é opcional.
Passos (do mapeamento do Robô de Cadastros v10):
  1. CPF: pesquisar > Continuar > se abrir o formulário CPE, completar e salvar (cadastra).
  2. CNPJ: o mesmo; depois de cadastrar, pesquisa de novo para abrir a conta.
  3. Na conta do CNPJ: Contatos Relacionados > Adicionar Relacionamento > Contato = CPF >
     Contato Principal = Não > papel Representante > Salvar.
Baixada e Suspensa (CPF ou CNPJ) e CPF com "Óbito" na situação: não entra, não relaciona.
"""
from __future__ import annotations

import re
import time
from dataclasses import dataclass
from pathlib import Path

from playwright.sync_api import Error as ErroPlaywright

from . import cep, relatorio
from .documentos import ErroPlanilha, _linhas, cnpj_valido, cpf_valido, texto_celula
from .execucao import Execucao
from .foco import (TEMPO_CADASTRO, TEMPO_ELEMENTO, TEMPO_RESULTADO, Falha, Foco, PrecisaLogin, exato,
                   nao_precisa_acessar, normalizar)

TEXTOS_JA_EXISTE = ("já tem um relacionamento", "já possui um relacionamento", "já tem relacionamento",
                    "relacionamento já existe", "valor duplicado", "registro duplicado")
PAPEL = "Representante"


def pontuar_cpf(c):
    return f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}"


def pontuar_cnpj(c):
    return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"


# ---------------------------------------------------------------------------
# Planilha
# ---------------------------------------------------------------------------
@dataclass
class Par:
    linha: int
    cpf_original: str
    cnpj_original: str
    cpf: str
    cnpj: str
    telefone: str
    problema: str = ""

    @property
    def chave(self):
        return (str(self.linha), f"{self.cpf or self.cpf_original} / {self.cnpj or self.cnpj_original}")


def ler_planilha_resp(caminho):
    linhas = _linhas(Path(caminho))
    cab = [re.sub(r"[^A-Z]", "", normalizar(texto_celula(c)).upper()) for c in (next(linhas, None) or [])]

    def coluna(teste):
        return next((i for i, c in enumerate(cab) if teste(c)), None)
    icpf = coluna(lambda c: "CPF" in c and "CNPJ" not in c)
    icnpj = coluna(lambda c: "CNPJ" in c and "CPF" not in c)
    itel = coluna(lambda c: any(x in c for x in ("TELEFONE", "CELULAR", "WHATSAPP", "FONE")))
    if icpf is None or icnpj is None:
        raise ErroPlanilha("A planilha precisa das colunas CPF (responsável) e CNPJ (empresa) na primeira linha.")
    pares, vazias = [], 0
    for n, v in enumerate(linhas, start=2):
        v = list(v or [])
        if not any(texto_celula(x) for x in v):
            continue
        pega = lambda i: texto_celula(v[i]) if i is not None and i < len(v) else ""  # noqa: E731
        o_cpf, o_cnpj = pega(icpf), pega(icnpj)
        if not o_cpf and not o_cnpj:
            vazias += 1
            continue
        cpf = re.sub(r"\D", "", o_cpf).zfill(11) if o_cpf else ""
        cnpj = re.sub(r"[^0-9A-Z]", "", o_cnpj.upper()).zfill(14) if o_cnpj else ""
        problema = ""
        if not o_cpf:
            problema = "CPF vazio"
        elif not o_cnpj:
            problema = "CNPJ vazio"
        elif not cpf_valido(cpf):
            problema = "CPF inválido"
        elif not cnpj_valido(cnpj):
            problema = "CNPJ inválido"
        tel = re.sub(r"\D", "", pega(itel))
        if tel.startswith("55") and len(tel) in (12, 13):
            tel = tel[2:]
        pares.append(Par(n, o_cpf, o_cnpj, cpf if not problema else "", cnpj if not problema else "", tel, problema))
    info = {"linhas": len(pares) + vazias, "linhas_vazias": vazias, "pares": len(pares),
            "invalidos": sum(bool(p.problema) for p in pares), "telefone": itel is not None}
    return pares, info


# ---------------------------------------------------------------------------
# Resultado (Log_Responsavel.xlsx)
# ---------------------------------------------------------------------------
def _categoria(r) -> str:
    st = r.get("Status", "")
    if st.startswith("Concluído - relacionamento criado"):
        return "criado"
    if st.startswith("Concluído - relacionamento já existia"):
        return "ja_existia"
    if "óbito" in st.lower():
        return "obito"
    if st.startswith("Não feito - ") and ("Baixad" in st or "Suspens" in st):
        return "bloqueado"
    if st.startswith("Não encontrado"):
        return "nao_encontrado"
    if st.startswith("Não feito - problema"):
        return "invalido"
    if st.startswith("Erro"):
        return "erro"
    return "outros"


MODELO_RESP = relatorio.Modelo(
    nome_arquivo="Log_Responsavel.xlsx",
    colunas=["Linha", "CPF / CNPJ", "Situação CPF", "CPF no FOCO", "Situação CNPJ", "CNPJ no FOCO",
             "Relacionamento", "Status", "Etapa com problema", "Mensagem do FOCO", "Observações"],
    larguras=[7, 34, 16, 26, 16, 26, 24, 48, 30, 50, 40],
    chave="CPF / CNPJ",
    categoria=_categoria,
    categorias={
        "criado": ("Relacionamentos criados", "verde"),
        "ja_existia": ("Relacionamentos que já existiam", "azul"),
        "obito": ("CPF com óbito (não feito)", "cinza"),
        "bloqueado": ("Baixada ou Suspensa (não feito)", "amarelo"),
        "nao_encontrado": ("CPF ou CNPJ não encontrado", "amarelo"),
        "invalido": ("Problema na planilha", "cinza"),
        "erro": ("Com erro", "erro"),
    },
    aba_extra=("Para conferir", lambda r: _categoria(r) in ("erro", "nao_encontrado", "invalido")
               or bool(r.get("Observações"))),
    texto_coluna=["CPF / CNPJ"],
)


class Parar(Exception):
    """A linha termina aqui, sem ser erro (óbito, baixada, não encontrado...)."""

    def __init__(self, status):
        super().__init__(status)
        self.status = status


class ErroEtapa(Exception):
    def __init__(self, etapa, mensagem, do_foco=""):
        super().__init__(mensagem)
        self.etapa, self.mensagem, self.do_foco = etapa, mensagem, do_foco


# ---------------------------------------------------------------------------
# Passos no FOCO
# ---------------------------------------------------------------------------
class FocoResponsavel(Foco):

    def __init__(self, *a, autorizar_contato=True, tentativas=2, espera=15, **kw):
        super().__init__(*a, **kw)
        self.autorizar_contato = autorizar_contato
        self.tentativas = max(1, int(tentativas))
        self.espera = float(espera)
        self.obs: list[str] = []
        self.tipo_atual = self.ultima_situacao = ""

    # ----------------------------------------------------------- apoio
    def _texto_na_tela(self, textos):
        regra = re.compile("|".join(re.escape(t) for t in textos), re.I)
        for q in self.pagina.frames:
            try:
                for e in q.get_by_text(regra).all():
                    if e.is_visible():
                        return " ".join(e.inner_text().split())[:200]
            except ErroPlaywright:
                continue
        return ""

    def _dialogo(self):
        try:
            caixas = [d for d in self.pagina.get_by_role("dialog").all() if d.is_visible()]
        except ErroPlaywright:
            caixas = []
        return caixas[-1] if caixas else None

    def _no(self, escopo, *buscas):
        """Primeiro visível dentro do escopo (uma janela) ou na página toda."""
        if escopo is None:
            return self._visivel(*buscas)
        for b in buscas:
            try:
                for e in b(escopo).all():
                    if e.is_visible():
                        return e
            except ErroPlaywright:
                continue
        return None

    def _esperar_no(self, nome, tempo, escopo, *buscas):
        fim = time.time() + tempo
        while True:
            e = self._no(escopo, *buscas)
            if e:
                return e
            if self._pediu_login():
                raise PrecisaLogin()
            if time.time() > fim:
                raise Falha(f"não achei {nome} na tela em {tempo:.0f}s")
            self.pagina.wait_for_timeout(150)

    def _toast(self):
        """(texto, é_erro) do aviso que o Salesforce mostra no alto da tela depois de salvar."""
        for q in self.pagina.frames:
            try:
                for e in q.locator(".forceToastMessage, .slds-notify_toast, .toastMessage").all():
                    if not e.is_visible():
                        continue
                    classes = e.evaluate("e => { let n = e, c = ''; for (let i = 0; i < 4 && n; i++) "
                                         "{ c += ' ' + (n.className || ''); n = n.parentElement } return c }")
                    texto = " ".join(e.inner_text().split())[:250]
                    erro = "error" in str(classes) or re.search(r"\berro|não foi possível|falh", texto, re.I)
                    return texto, bool(erro)
            except ErroPlaywright:
                continue
        return "", False

    def _erros_formulario(self, escopo=None):
        textos = []
        alvo = escopo if escopo is not None else self.pagina
        try:
            for e in alvo.locator(".slds-form-element__help, records-record-edit-error, .pageLevelErrors, "
                                  "force-record-edit-error-header, .slds-popover_error, .forcePageError, "
                                  ".genericNotification, .errorsList").all():
                if e.is_visible():
                    t = " ".join(e.inner_text().split())
                    if t and t not in textos:
                        textos.append(t)
        except ErroPlaywright:
            pass
        return "; ".join(textos)[:300]

    def _salvar(self, botao, escopo=None, ok_textos=()):
        """('ok' | 'ja_existe' | 'erro', mensagem)."""
        self._clicar(botao)
        inicio, sumiu, com_erro = time.time(), 0, 0
        while time.time() - inicio < self._t(40):
            self.pagina.wait_for_timeout(250)
            if ok_textos:
                t = self._texto_na_tela(ok_textos)
                if t:
                    return "ja_existe", t
            texto, erro = self._toast()
            if texto:
                return ("erro" if erro else "ok"), texto
            if time.time() - inicio < 0.8:
                continue
            try:
                visivel = botao.is_visible()
            except ErroPlaywright:
                visivel = False
            sumiu = 0 if visivel else sumiu + 1
            if sumiu >= 3:
                return "ok", "o formulário fechou"
            erros = self._erros_formulario(escopo) if visivel else ""
            com_erro = com_erro + 1 if erros else 0
            if com_erro >= 5:
                return "erro", erros
        return "erro", "cliquei em Salvar, mas o FOCO não confirmou"

    def _valor(self, campo):
        try:
            v = campo.get_attribute("data-value")
            if v is None:
                v = campo.input_value() if campo.evaluate("e => 'value' in e && e.tagName !== 'BUTTON'") \
                    else campo.inner_text()
        except ErroPlaywright:
            return ""
        v = " ".join((v or "").split())
        return "" if not v or v.startswith("-") or normalizar(v) in ("nenhum", "selecione uma opcao") else v

    def _escolher(self, rotulo, valor, escopo=None, so_se_vazio=False, opcional=False):
        busca = lambda q: q.get_by_role("combobox", name=exato(rotulo))  # noqa: E731
        try:
            campo = self._esperar_no(f"a lista “{rotulo}”", 1.5 if opcional else self._t(TEMPO_ELEMENTO), escopo, busca)
        except Falha:
            if opcional:
                return None
            raise
        atual = self._valor(campo)
        if (so_se_vazio and atual) or normalizar(atual) == normalizar(valor):
            return atual
        vistos = []
        for _ in range(3):
            self._clicar(campo)
            try:
                op = self._esperar_no(f"a opção “{valor}”", 4, None,
                                      lambda q: q.locator(f'lightning-base-combobox-item[data-value="{valor}"]'),
                                      lambda q: q.get_by_role("option", name=exato(valor)))
            except Falha:
                try:
                    vistos = [" ".join(o.inner_text().split()) for o in
                              self.pagina.locator("lightning-base-combobox-item").all() if o.is_visible()][:12]
                except ErroPlaywright:
                    pass
                self.pagina.keyboard.press("Escape")
                continue
            self._clicar(op)
            fim = time.time() + 3
            while time.time() < fim:
                if normalizar(self._valor(campo)) == normalizar(valor):
                    return valor
                self.pagina.wait_for_timeout(120)
        if opcional:
            self.obs.append(f"{getattr(self, 'tipo_atual', '')}: não escolhi “{valor}” em {rotulo}")
            return None
        raise Falha(f"não consegui escolher “{valor}” em “{rotulo}”" + (f" (opções: {', '.join(vistos)})" if vistos else ""))

    def _campo_texto(self, rotulo=None, name=None, escopo=None, tempo=1.5):
        buscas = []
        if name:
            buscas.append(lambda q: q.locator(f"input[name='{name}']"))
        if rotulo:
            buscas.append(lambda q: q.get_by_role("textbox", name=exato(rotulo)))
            buscas.append(lambda q: q.get_by_label(exato(rotulo)))
        try:
            return self._esperar_no(f"o campo “{rotulo or name}”", tempo, escopo, *buscas)
        except Falha:
            return None

    def _digitar(self, campo, valor):
        campo.click(timeout=5000)
        campo.fill(valor, timeout=5000)
        self.pagina.wait_for_timeout(200)
        if re.sub(r"\D", "", self._valor(campo)) != re.sub(r"\D", "", valor):
            campo.fill("", timeout=5000)
            campo.press_sequentially(valor, delay=40)

    # ----------------------------------------------------------- pesquisar
    def _abrir(self, tipo, numero, telefone, bloquear_obito):
        """Pesquisa e abre o cadastro (cadastrando, se for só CPE). Devolve (situação, como_ficou)."""
        etapa = f"pesquisar o {tipo}"
        self.tipo_atual, self.ultima_situacao = tipo, ""
        try:
            self.voltar_para_pesquisa()
            campo = self._escolher_tipo(tipo)
            self.log(f" • Pesquisar {tipo} {numero}")
            self._preencher(campo, tipo, numero)
            avisos = self._avisos_sem_resultado()
            self._clicar(self._botao("Buscar", exato("Buscar")))
            achado = self._achar_linha(tipo, numero, avisos)
            if not achado:
                raise Parar(f"Não encontrado - {tipo} {numero} não aparece na pesquisa")
            linha, texto, obs = achado
            if obs:
                self.obs.append(f"{tipo}: {obs.strip(' -')}")
            situacao = self._celula(linha, "Situação Cadastral") or ""
            self.ultima_situacao = situacao
            origem = self._celula(linha, "Origem") or self._origem(texto)
            self.log(f" • {tipo}: {situacao or 'sem situação'} (origem: {origem})")
            if bloquear_obito and re.search(r"obito", normalizar(situacao)):
                raise Parar(f"Não feito - CPF com óbito ({situacao}): não dá para cadastrar")
            if nao_precisa_acessar(situacao, self.nao_acessar):
                raise Parar(f"Não feito - {tipo} {situacao}: não acessado")

            etapa = f"abrir o cadastro do {tipo}"
            self._marcar_linha(linha)
            self._clicar(self._botao("Continuar", re.compile("Continuar", re.I)))
            if self._esperar_tela() == "conta":
                return situacao, "Já cadastrado"

            etapa = f"cadastrar o {tipo} (formulário CPE)"
            self.log(f" • {tipo} só na base CPE: cadastrando")
            for volta in range(2):
                self._preencher_cpe(telefone)
                estado, msg = self._salvar(self._botao("Salvar", exato("Salvar")))
                if estado != "ok":
                    raise ErroEtapa(etapa, "o FOCO não salvou", msg)
                self.log(f" • Salvo ({msg[:80]})")
                # 2ª passagem (como no Robô): confere se agora abre o cadastro
                etapa = f"conferir o cadastro do {tipo}"
                self.voltar_para_pesquisa()
                campo = self._escolher_tipo(tipo)
                self._preencher(campo, tipo, numero)
                avisos = self._avisos_sem_resultado()
                self._clicar(self._botao("Buscar", exato("Buscar")))
                achado = self._achar_linha(tipo, numero, avisos)
                if not achado:
                    raise ErroEtapa(etapa, "depois de salvar, o cadastro não aparece na pesquisa")
                self._marcar_linha(achado[0])
                self._clicar(self._botao("Continuar", re.compile("Continuar", re.I)))
                if self._esperar_tela() == "conta":
                    return situacao, "Cadastrado agora"
                self.log("   ainda abriu o formulário CPE: salvando de novo")
                etapa = f"cadastrar o {tipo} (2ª vez)"
            raise ErroEtapa(etapa, "salvei duas vezes e o FOCO ainda abre o formulário CPE")
        except (Falha, ErroPlaywright) as e:
            if self.pagina.is_closed():
                raise
            if self._pediu_login():
                raise PrecisaLogin() from e
            raise ErroEtapa(etapa, (str(e).strip().splitlines() or [""])[0]) from e

    def _esperar_tela(self):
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

    def _preencher_cpe(self, telefone):
        """Mesmos passos do Robô: Raça/Cor, telefone, autorizações e endereço pelo CEP. Só o que está vazio."""
        self._escolher("Raça/Cor", "Não informado", so_se_vazio=True, opcional=True)
        fone = self._campo_texto(name="Phone", tempo=3)
        if fone and not re.sub(r"\D", "", self._valor(fone)):
            if telefone:
                self._digitar(fone, telefone)
                self.log(" • Telefone preenchido")
            else:
                self.obs.append(f"{self.tipo_atual}: telefone vazio no formulário e na planilha")
        if self.autorizar_contato:
            for rotulo in ("Autoriza Receber Whatsapp?", "Autoriza Receber Ligação", "Autoriza Receber Mensagem"):
                self._escolher(rotulo, "Sim", so_se_vazio=True, opcional=True)
        self._completar_endereco()

    def _completar_endereco(self):
        campo = self._campo_texto("CEP", tempo=1)
        if not campo:
            return
        valor = self._valor(campo)
        if not cep.digitos(valor):
            self.obs.append(f"{self.tipo_atual}: CEP vazio no cadastro")
            return
        end = cep.consultar(valor)
        if not end:
            self.obs.append(f"{self.tipo_atual}: CEP {valor} não localizado (endereço não completado)")
            return
        feitos = []
        for r in ("Cidade", "Logradouro", "Bairro"):
            c = self._campo_texto(r, tempo=0.5)
            if c and not self._valor(c) and end[r]:
                self._digitar(c, end[r])
                feitos.append(r)
        for r, v in (("Estado", end["Estado"]), ("País", "Brasil")):
            if v and self._escolher(r, v, so_se_vazio=True, opcional=True) == v:
                feitos.append(r)
        if feitos:
            self.log(f" • Completei pelo CEP: {', '.join(feitos)}")

    # ----------------------------------------------------------- relacionamento
    def _relacionar(self, cpf):
        etapa = "abrir Contatos Relacionados"
        try:
            fechar = self._visivel(lambda q: q.get_by_role("dialog").get_by_role("button", name=re.compile(r"^(Close|Fechar)$")))
            if fechar:
                self._clicar(fechar)
            acoes = self._achar_rolando("Mostrar ações para Contatos Relacionados",
                                        lambda q: q.get_by_role("button", name=re.compile(
                                            r"Mostrar ações para Contatos Relacionados", re.I)))
            self._clicar(acoes)
            etapa = "clicar em Adicionar Relacionamento"
            self._clicar(self._esperar("Adicionar Relacionamento", self._t(TEMPO_ELEMENTO),
                                       lambda q: q.get_by_role("menuitem", name=re.compile("Adicionar Relacionamento", re.I))))
            etapa = "escolher o contato (CPF)"
            janela = self._esperar("a janela de relacionamento", self._t(TEMPO_ELEMENTO),
                                   lambda q: q.get_by_role("dialog").filter(
                                       has=q.get_by_role("combobox", name=exato("Contato"))))
            contato = self._esperar_no("o campo Contato", self._t(TEMPO_ELEMENTO), janela,
                                       lambda q: q.get_by_role("combobox", name=exato("Contato")))
            contato.click(timeout=5000)
            contato.fill("", timeout=5000)
            contato.press_sequentially(pontuar_cpf(cpf), delay=30)
            mais = self._esperar_no("a opção “Exibir mais resultados”", self._t(TEMPO_ELEMENTO), None,
                                    lambda q: q.get_by_role("option", name=re.compile("Exibir mais resultados", re.I)))
            self.pagina.wait_for_timeout(400)
            self._clicar(mais)
            link = self._link_do_cpf(cpf)
            self._clicar(link)
            self.pagina.wait_for_timeout(800)
            if self._texto_na_tela(TEXTOS_JA_EXISTE):
                self._cancelar_janela()
                return "Já existia"

            etapa = "preencher Contato Principal"
            janela = self._dialogo()
            self._escolher("Contato Principal", "Não", escopo=janela)
            self.pagina.wait_for_timeout(500)
            if self._texto_na_tela(TEXTOS_JA_EXISTE):
                self._cancelar_janela()
                return "Já existia"

            etapa = f"escolher o papel {PAPEL}"
            self._escolher_papel(janela)

            etapa = "salvar o relacionamento"
            estado, msg = self._salvar(self._esperar_no("o botão Salvar", 5, janela,
                                                        lambda q: q.get_by_role("button", name=exato("Salvar"))),
                                       janela, TEXTOS_JA_EXISTE)
            if estado == "ja_existe":
                self._cancelar_janela()
                return "Já existia"
            if estado == "erro":
                self._registrar_erro(f"relacionamento_{cpf}")
                self._cancelar_janela()
                raise ErroEtapa(etapa, "o FOCO não salvou o relacionamento", msg)
            return "Criado"
        except (Falha, ErroPlaywright) as e:
            if self.pagina.is_closed():
                raise
            if self._pediu_login():
                raise PrecisaLogin() from e
            self._cancelar_janela()
            raise ErroEtapa(etapa, (str(e).strip().splitlines() or [""])[0]) from e

    def _achar_rolando(self, nome, busca):
        inicio, abriu, rolagem = time.time(), False, 3.0
        while True:
            e = self._visivel(busca)
            if e:
                return e
            passou = time.time() - inicio
            if passou > self._t(30):
                raise Falha(f"não achei “{nome}” na conta do CNPJ")
            if passou > 2 and not abriu:
                abriu = True
                aba = self._visivel(lambda q: q.get_by_role("tab", name=re.compile(r"^\s*Relacionado", re.I)))
                if aba and aba.get_attribute("aria-selected") != "true":
                    self._clicar(aba)
            elif passou > rolagem:
                rolagem += 0.8
                self.pagina.mouse.wheel(0, 450)
            self.pagina.wait_for_timeout(200)

    def _link_do_cpf(self, cpf):
        """Na lista de resultados, o link da linha que mostra o CPF."""
        fim = time.time() + self._t(TEMPO_RESULTADO)
        alvo = cpf.lstrip("0")
        while time.time() < fim:
            if self._texto_na_tela(("Nenhum resultado para",)):
                raise Falha("o CPF não aparece na busca de contatos (Nenhum resultado)")
            for q in self.pagina.frames:
                try:
                    for linha in q.locator("tr, [role=row]").filter(has=q.get_by_role("link")).all():
                        if not linha.is_visible():
                            continue
                        numeros = re.sub(r"\D", " ", linha.inner_text()).split()
                        if any(n.lstrip("0") == alvo for n in numeros) or \
                                re.sub(r"\D", "", linha.inner_text()).find(cpf) >= 0:
                            return linha.get_by_role("link").first
                except ErroPlaywright:
                    continue
            self.pagina.wait_for_timeout(250)
        raise Falha("o CPF não apareceu na lista de contatos")

    def _escolher_papel(self, janela):
        def lista(nome):
            return janela.get_by_role("listbox", name=re.compile(rf"^\s*{nome}", re.I)).first

        def tem(nome):
            try:
                return lista(nome).get_by_role("option", name=exato(PAPEL)).count() > 0
            except ErroPlaywright:
                return False
        if tem("Escolhid"):
            return
        for _ in range(3):
            op = lista("Dispon").get_by_role("option", name=exato(PAPEL))
            if not op.count():
                raise Falha(f"o papel “{PAPEL}” não está na lista Disponível")
            op.first.click(timeout=5000)
            self.pagina.wait_for_timeout(800)          # a tela é lenta para marcar
            self._clicar(janela.get_by_role("button", name=re.compile(r"Mover a seleção para Escolhid", re.I)).first)
            fim = time.time() + 8
            while time.time() < fim:
                if tem("Escolhid"):
                    return
                self.pagina.wait_for_timeout(200)
        raise Falha(f"o papel “{PAPEL}” não foi para Escolhido")

    def _cancelar_janela(self):
        try:
            j = self._dialogo()
            if j:
                b = j.get_by_role("button", name=exato("Cancelar"))
                if b.count():
                    b.first.click(timeout=3000)
                    self.pagina.wait_for_timeout(400)
                    self._descartar_se_perguntar()
        except ErroPlaywright:
            pass

    def _relacionar_tentando(self, cpf, cpf_novo):
        """Um CPF recém-cadastrado demora a aparecer na busca de contatos: espera, recarrega e tenta de novo."""
        for n in range(1, self.tentativas + 1):
            self.log(" • Relacionar o CPF como Representante" + (f" (tentativa {n} de {self.tentativas})" if n > 1 else ""))
            try:
                rel = self._relacionar(cpf)
                if n > 1:
                    self.obs.append(f"relacionamento feito na {n}ª tentativa")
                return rel
            except ErroEtapa as e:
                # Recusa do FOCO ao salvar (campo obrigatório etc.) não muda tentando de novo
                if n == self.tentativas or (e.etapa == "salvar o relacionamento" and e.do_foco):
                    if n > 1:
                        e.mensagem += f" (tentei {n} vezes)"
                    raise
                espera = self.espera * (2 if cpf_novo else 1)
                self.log(f"   não deu ({e.mensagem}). Esperando {espera:.0f}s, recarregando a página e tentando de novo")
                self._cancelar_janela()
                fim = time.time() + espera
                while time.time() < fim:
                    if self.parar and self.parar.is_set():
                        raise
                    self.pagina.wait_for_timeout(500)
                try:
                    self.pagina.reload(wait_until="domcontentloaded", timeout=60000)
                except ErroPlaywright as erro:
                    raise ErroEtapa("recarregar a conta do CNPJ", (str(erro).splitlines() or [""])[0]) from erro
        raise ErroEtapa("relacionar", "sem tentativas")

    # ----------------------------------------------------------- tudo
    def processar_par(self, cpf, cnpj, telefone):
        self.obs = []
        r = {"Situação CPF": "", "CPF no FOCO": "", "Situação CNPJ": "", "CNPJ no FOCO": "", "Relacionamento": "",
             "Etapa com problema": "", "Mensagem do FOCO": "", "_falhou": ""}

        def fim(status):
            r["Status"] = status
            r["Observações"] = "; ".join(self.obs)
            return r
        try:
            try:
                r["Situação CPF"], r["CPF no FOCO"] = self._abrir("CPF", cpf, telefone, True)
            except Parar as p:
                r["Situação CPF"], r["CPF no FOCO"] = self.ultima_situacao, "Não acessado"
                return fim(p.status)
            try:
                r["Situação CNPJ"], r["CNPJ no FOCO"] = self._abrir("CNPJ", cnpj, telefone, False)
            except Parar as p:
                r["Situação CNPJ"], r["CNPJ no FOCO"] = self.ultima_situacao, "Não acessado"
                return fim(p.status)
            rel = self._relacionar_tentando(cpf, r["CPF no FOCO"] == "Cadastrado agora")
            r["Relacionamento"] = rel
            return fim("Concluído - relacionamento criado" if rel == "Criado"
                       else "Concluído - relacionamento já existia")
        except ErroEtapa as e:
            self.log(f" ✖ Falha ao {e.etapa}: {e.mensagem}" + (f" — FOCO: {e.do_foco}" if e.do_foco else ""))
            self._registrar_erro(cpf)
            r["Etapa com problema"] = e.etapa
            r["Mensagem do FOCO"] = e.do_foco or e.mensagem
            r["_falhou"] = re.sub(r"\b(CPF|CNPJ)\b", "", e.etapa)
            if not r["Relacionamento"] and r["CNPJ no FOCO"]:
                r["Relacionamento"] = "Não feito"
            return fim(f"Erro ao {e.etapa}: {e.mensagem}")


# ---------------------------------------------------------------------------
class ExecucaoResponsavel(Execucao):

    MODELO = MODELO_RESP
    ROTULO = "Responsável"
    COR = "#1e8e3e"

    def ler_documentos(self):
        return ler_planilha_resp(self.planilha)

    def descrever_planilha(self, info, total):
        return (f"Planilha: {self.planilha.name} — {total} pares CPF/CNPJ"
                + (f", {info['invalidos']} com problema" if info["invalidos"] else "")
                + ("" if info["telefone"] else " (sem coluna Telefone)"))

    def titulo_registro(self, d):
        return (f"linha {d.linha}: CPF {pontuar_cpf(d.cpf) if d.cpf else d.cpf_original} → "
                f"CNPJ {pontuar_cnpj(d.cnpj) if d.cnpj else d.cnpj_original}")

    def criar_foco(self, **kw):
        return FocoResponsavel(**kw, nao_acessar=self.cfg.get("nao_acessar", ["Baixada", "Suspensa"]),
                               autorizar_contato=self.cfg.get("resp_autorizar_contato", True),
                               tentativas=self.cfg.get("resp_tentativas", 2), espera=self.cfg.get("resp_espera", 15))

    def precisa_navegador(self, d):
        return not d.problema

    def processar(self, foco, d):
        base = {"Linha": d.linha, "CPF / CNPJ": d.chave[1]}
        if d.problema:
            return {**base, "Status": f"Não feito - problema na planilha: {d.problema}"}
        return {**base, **foco.processar_par(d.cpf, d.cnpj, d.telefone)}

    def linha_resultado(self, r):
        partes = [f"→ {r['Status']}"]
        if r.get("Mensagem do FOCO"):
            partes.append(f"FOCO: {r['Mensagem do FOCO']}")
        if r.get("Observações"):
            partes.append(f"obs.: {r['Observações']}")
        return " | ".join(partes)
