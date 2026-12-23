"""
Pesquisa CPF/CNPJ no FOCO com Playwright e lê a Situação Cadastral RFB.

Os passos vêm do mapeamento do Robô de Cadastros (mapas/padrao.json,
etapas "Buscar o CPF" e "Buscar o CNPJ"). Nada é preenchido no cadastro
e nada é salvo.
"""

import os
import re
import time
import unicodedata
import urllib.request
from urllib.parse import urlparse

from playwright.sync_api import Error as ErroPlaywright
from playwright.sync_api import sync_playwright

# A conexão com o Chrome é local: não pode passar pelo proxy da rede
for _var in ("NO_PROXY", "no_proxy"):
    os.environ[_var] = ",".join(
        filter(None, [os.environ.get(_var), "127.0.0.1", "localhost"])
    )


# ============================================================
# CONFIGURAÇÕES
# ============================================================

URL_BUSCAR_CLIENTE = (
    "https://sebraecrm.lightning.force.com/lightning/o/Account/new"
    "?inContextOfRef=1.eyJ0eXBlIjoic3RhbmRhcmRfX29iamVjdFBhZ2UiLCJhdHRyaWJ1dGVzIjp7"
    "Im9iamVjdEFwaU5hbWUiOiJBY2NvdW50IiwiYWN0aW9uTmFtZSI6Imxpc3QifSwic3RhdGUi"
    "OnsiZmlsdGVyTmFtZSI6Il9fUmVjZW50In19&count=3"
)

# Tempos em segundos (os mesmos do Robô de Cadastros)
TEMPO_BUSCA = 45        # tela Buscar Cliente abrir
TEMPO_ELEMENTO = 15     # campo ou botão aparecer
TEMPO_RESULTADO = 20    # resultado da pesquisa
TEMPO_CADASTRO = 40     # cadastro abrir
TEMPO_RFB_CNPJ = 15     # Situação Cadastral RFB aparecer
TEMPO_LOGIN = 600       # espera você fazer o login

CAMPO_RFB = "Situação Cadastral RFB"

# Coluna da tabela de resultado da pesquisa (veio do mapa_rfb.txt)
COLUNA_SITUACAO = "Situação Cadastral"

# Nestas situações o bot anota o resultado e NÃO entra no cadastro.
# Todas as outras (Ativa, Inapta...) ele acessa.
NAO_ACESSAR = ("Baixada", "Suspensa")

# input que aceita digitação
INPUT_TEXTO = (
    "input:not([type=radio]):not([type=checkbox])"
    ":not([type=hidden]):not([type=button]):not([type=submit])"
)

# Marca a aba do Chrome de cada automação: título, ícone, borda e selo com a cor dela.
# Tudo com pointer-events:none, para não atrapalhar cliques (do bot ou de quem olha).
_SELO_JS = r"""
(() => {
  if (window.top !== window) return;
  const R = __ROTULO__, C = __COR__, P = "[" + R + "] ";
  const titulo = () => {
    const t = document.title || "";
    if (!t.startsWith(P)) document.title = P + t.replace(/^\[[^\]]*\]\s*/, "");
  };
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"><circle cx="16" cy="16" r="15" fill="' + C +
    '"/><text x="16" y="22" font-size="17" text-anchor="middle" fill="white" font-family="Arial" font-weight="bold">' +
    R.charAt(0) + '</text></svg>';
  const href = "data:image/svg+xml," + encodeURIComponent(svg);
  const icone = () => {
    document.querySelectorAll("link[rel~='icon']").forEach(l => { if (!l.dataset.robo) l.remove(); });
    let l = document.querySelector("link[data-robo]");
    if (!l) { l = document.createElement("link"); l.rel = "icon"; l.dataset.robo = "1"; (document.head || document.documentElement).appendChild(l); }
    if (l.getAttribute("href") !== href) l.setAttribute("href", href);
  };
  const selo = () => {
    if (!document.body || document.getElementById("__selo_robo")) return;
    const borda = document.createElement("div");
    borda.id = "__borda_robo";
    borda.style.cssText = "position:fixed;inset:0;border:4px solid " + C + ";pointer-events:none;z-index:2147483646";
    const s = document.createElement("div");
    s.id = "__selo_robo";
    s.textContent = "\u{1F916} " + R + " · automação rodando nesta aba";
    s.style.cssText = "position:fixed;z-index:2147483647;bottom:12px;left:12px;background:" + C + ";color:#fff;" +
      "font:bold 13px 'Segoe UI',Arial,sans-serif;padding:6px 14px;border-radius:16px;" +
      "box-shadow:0 2px 8px rgba(0,0,0,.35);pointer-events:none;opacity:.93";
    document.body.appendChild(borda);
    document.body.appendChild(s);
  };
  const tudo = () => { try { titulo(); icone(); selo(); } catch (_) {} };
  tudo();
  document.addEventListener("DOMContentLoaded", tudo);
  setInterval(tudo, 1000);
})();
"""


class Falha(Exception):
    """O passo não deu certo. A mensagem vai para o log."""


class PrecisaLogin(Exception):
    pass


# ============================================================
# TEXTO
# ============================================================

def normalizar(texto):
    texto = unicodedata.normalize("NFD", str(texto or ""))
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return " ".join(texto.lower().split())


def so_documento(texto):
    return re.sub(r"[^0-9A-Z]", "", str(texto or "").upper())


def exato(rotulo):
    """Rótulo inteiro, aceitando o * de obrigatório e os dois-pontos."""
    return re.compile(
        rf"^\s*\*?\s*{re.escape(rotulo)}\s*\*?\s*:?\s*$", re.I
    )


def classificar_baixada(situacao):
    """
    Sim / Não / Não verificado.

    Só responde "Não" quando reconhece a situação. Texto vazio ou
    desconhecido vira "Não verificado", para nunca liberar por engano.
    """

    s = normalizar(situacao)

    if re.search(r"\bbaixad[ao]\b", s):
        return "Sim"

    if re.search(
        r"\b(ativ[ao]|suspens[ao]|inapt[ao]|nul[ao]|regular"
        r"|cancelad[ao]|pendente)\b", s
    ):
        return "Não"

    return "Não verificado"


def nao_precisa_acessar(situacao, lista=NAO_ACESSAR):

    # Compara sem o final: vale para Baixada/Baixado, Suspensa/Suspenso
    return any(
        re.search(rf"\b{normalizar(s)[:-1]}[ao]\b", normalizar(situacao))
        for s in lista
    )


# ============================================================
# FOCO
# ============================================================

class Foco:

    def __init__(self, porta=9222, log=print, pasta_erros="", parar=None,
                 nao_acessar=NAO_ACESSAR, fator_tempo=1.0, fechar_abas=True,
                 rotulo="Robô", cor="#1a5fb4"):
        self.porta = porta
        self.log = log
        self.pasta_erros = pasta_erros
        self.parar = parar      # threading.Event do botão Parar
        self.nao_acessar = tuple(nao_acessar)
        self.fator_tempo = fator_tempo     # rede lenta: espera mais
        self.fechar_abas = fechar_abas
        self.rotulo = rotulo
        self.cor = cor
        self.pw = None
        self.pagina = None
        self._trocar_janela = True
        self._trocou_com = None
        self._avisou_abas = False

    # --------------------------------------------------------
    # CONEXÃO
    # --------------------------------------------------------

    def conectar(self):
        """Liga no Chrome já aberto, aproveitando o login feito nele."""

        self.pw = sync_playwright().start()

        navegador = self.pw.chromium.connect_over_cdp(
            f"http://127.0.0.1:{self.porta}"
        )

        contexto = navegador.contexts[0]

        # Cada automação trabalha na sua própria aba: dá para rodar várias juntas
        self.pagina = self._nova_aba(contexto)

        self.pagina.bring_to_front()

    def _nova_aba(self, contexto):
        import json

        pagina = contexto.new_page()
        pagina.on("dialog", self._tratar_dialogo)
        js = _SELO_JS.replace("__ROTULO__", json.dumps(self.rotulo)).replace("__COR__", json.dumps(self.cor))
        pagina.add_init_script(js)
        return pagina

    def desconectar(self):
        """Fecha a aba desta automação e solta o Chrome (sem fechá-lo)."""

        if self.pagina and not self.pagina.is_closed():
            try:
                self.pagina.close(run_before_unload=False)
            except Exception:
                self._fechar_janela(self.pagina)

        if self.pw:
            try:
                self.pw.stop()
            except Exception:
                pass
            self.pw = None

    @staticmethod
    def _tratar_dialogo(dialogo):
        # "Deseja sair da página?" travaria a navegação
        try:
            if dialogo.type in ("beforeunload", "alert"):
                dialogo.accept()
            else:
                dialogo.dismiss()
        except ErroPlaywright:
            pass

    # --------------------------------------------------------
    # LOCALIZAR
    # --------------------------------------------------------

    def _t(self, segundos):
        return segundos * self.fator_tempo

    def _visivel(self, *buscas):
        """Primeiro elemento visível, em qualquer quadro da página."""

        for busca in buscas:
            for quadro in self.pagina.frames:
                try:
                    for elemento in busca(quadro).all():
                        if elemento.is_visible():
                            return elemento
                except ErroPlaywright:
                    continue      # o quadro trocou no meio da procura

        return None

    def _esperar(self, nome, tempo, *buscas):

        fim = time.time() + tempo

        while True:

            elemento = self._visivel(*buscas)

            if elemento:
                return elemento

            if self._pediu_login():
                raise PrecisaLogin()

            if time.time() > fim:
                raise Falha(f"não achei {nome} na tela em {tempo}s")

            self.pagina.wait_for_timeout(150)

    def _pediu_login(self):

        endereco = urlparse(self.pagina.url).hostname or ""

        if endereco in ("login.salesforce.com", "test.salesforce.com"):
            return True

        return self._visivel(
            lambda q: q.locator("input[type=password]")
        ) is not None

    def esperar_login(self):

        self.log(
            "🔑 O Salesforce pediu login. Faça o login no Chrome; "
            "o bot continua sozinho do mesmo registro."
        )

        fim = time.time() + TEMPO_LOGIN

        while time.time() < fim:

            if self.parar and self.parar.is_set():
                return False

            self.pagina.wait_for_timeout(1500)

            endereco = urlparse(self.pagina.url).hostname or ""

            if (
                endereco.endswith(".lightning.force.com")
                and not self._pediu_login()
            ):
                self.log("[OK] Login feito. Continuando...")
                return True

        return False

    # --------------------------------------------------------
    # ABAS INTERNAS DO FOCO
    # --------------------------------------------------------

    def _botoes_fechar_aba(self):
        """X das abas internas. Não pega o X de avisos nem de janelas."""

        try:
            return self.pagina.locator("li:has([role=tab]) button").filter(
                has_text=re.compile(r"^\s*(Fechar|Close)\b", re.I)
            ).or_(
                self.pagina.locator(
                    "li:has([role=tab]) button[title^='Fechar' i], "
                    "li:has([role=tab]) button[title^='Close' i]"
                )
            ).all()
        except ErroPlaywright:
            return []

    def _descartar_se_perguntar(self):
        """Se o FOCO avisar de alteração não salva, sai sem salvar."""

        botao = self._visivel(
            lambda q: q.get_by_role("dialog").get_by_role(
                "button",
                name=re.compile(r"^\s*(Descartar|Discard|Não salvar)", re.I)
            )
        )

        if botao:
            self._clicar(botao)

    def _fechar_abas(self):
        """Fecha as abas internas; devolve quantas fechou."""

        fechadas = 0

        for _ in range(100):

            botoes = self._botoes_fechar_aba()

            if not botoes:
                break

            try:
                # Direto no elemento: o X pode só aparecer com o mouse em cima
                botoes[0].dispatch_event("click", timeout=2000)
            except ErroPlaywright:
                continue

            fim = time.time() + 3

            while time.time() < fim:

                self.pagina.wait_for_timeout(100)

                if len(self._botoes_fechar_aba()) < len(botoes):
                    fechadas += 1
                    break

                self._descartar_se_perguntar()

            else:
                break       # o X não respondeu: não insiste

        return fechadas

    def _contar_abas_cadastro(self):

        try:
            return self.pagina.get_by_role(
                "tab", name=re.compile(r"^\s*Account\b", re.I)
            ).count()
        except ErroPlaywright:
            return 0

    def _fechar_janela(self, pagina):
        """
        Fecha uma aba do Chrome pela porta de depuração.
        O page.close() do Playwright trava em aba aberta antes da conexão.
        """

        try:

            sessao = pagina.context.new_cdp_session(pagina)
            alvo = sessao.send("Target.getTargetInfo")
            ident = alvo["targetInfo"]["targetId"]

            # Conexão com o próprio computador: sem proxy
            urllib.request.build_opener(
                urllib.request.ProxyHandler({})
            ).open(
                f"http://127.0.0.1:{self.porta}/json/close/{ident}",
                timeout=5
            ).close()

        except (OSError, KeyError, ErroPlaywright) as e:

            self.log(f"   a aba antiga não fechou: {e}")

    def voltar_para_pesquisa(self):
        """Fecha as abas internas e abre a tela Buscar Cliente."""

        if self.fechar_abas and "force.com" in self.pagina.url:

            fechadas = self._fechar_abas()

            if fechadas:
                self.log(f" • Abas do FOCO fechadas: {fechadas}")
                # Tempo para o FOCO gravar que elas foram fechadas
                self.pagina.wait_for_timeout(400)

            sobraram = self._contar_abas_cadastro()

            if sobraram > 1 and self._trocou_com is not None:

                if sobraram >= self._trocou_com:
                    self._trocar_janela = False
                    self.log(
                        "[AVISO] Não consegui fechar as abas do FOCO. "
                        "Feche-as manualmente de vez em quando."
                    )

            self._trocou_com = None

            if sobraram > 1 and self._trocar_janela:

                self._trocou_com = sobraram

                # Não achou o X: recomeça em uma aba limpa do Chrome
                self.log(" • Recomeçando em uma aba limpa do Chrome")

                if not self._avisou_abas:
                    self._avisou_abas = True
                    self._registrar_erro("abas_abertas")

                antiga = self.pagina
                self.pagina = self._nova_aba(antiga.context)
                self._fechar_janela(antiga)

        self.pagina.goto(
            URL_BUSCAR_CLIENTE,
            wait_until="domcontentloaded",
            timeout=60000
        )

    # --------------------------------------------------------
    # PASSOS DO MAPEAMENTO
    # --------------------------------------------------------

    def _campo_documento(self, tipo):
        """As formas de achar o campo CPF/CNPJ, da mais segura à mais ampla."""

        nome = exato(tipo)

        return (
            lambda q: q.get_by_role("textbox", name=nome),
            lambda q: q.get_by_label(nome).and_(q.locator(INPUT_TEXTO)),
            lambda q: q.locator(".slds-form-element").filter(
                has=q.locator("label, .slds-form-element__label")
                .filter(has_text=nome)
            ).locator(INPUT_TEXTO),
            lambda q: q.locator("label").filter(has_text=nome).locator(
                "xpath=following::input[1]"
            ),
        )

    def _escolher_tipo(self, tipo):
        """Em 'Buscar por', escolhe CPF ou CNPJ e devolve o campo que abre."""

        nativa = (lambda q: q.locator("select[name='search']"),)
        lista = (
            lambda q: q.get_by_role("combobox", name=exato("Buscar por")),
            lambda q: q.locator("[role=combobox][name='search']"),
        )

        for tentativa in range(3):

            seletor = self._esperar(
                "a lista “Buscar por”",
                self._t(TEMPO_BUSCA) if tentativa == 0 else self._t(TEMPO_ELEMENTO),
                *nativa,
                *lista
            )

            if self._visivel(*nativa) or seletor.locator("option").count():

                # Limpa antes: repetir o mesmo valor não dispara a tela
                if tentativa:
                    seletor.select_option(index=0)

                seletor.select_option(label=tipo)

            else:

                seletor.click()

                self._esperar(
                    f"a opção {tipo}",
                    5,
                    lambda q: q.get_by_role("option", name=exato(tipo))
                ).click()

            # A tela às vezes ignora a primeira escolha, se ainda
            # estiver carregando. Só segue quando o campo aparecer.
            try:

                return self._esperar(
                    f"o campo {tipo}",
                    (3, 6, self._t(TEMPO_ELEMENTO))[tentativa],
                    *self._campo_documento(tipo)
                )

            except Falha:

                if tentativa == 2:
                    raise

                self.log("   a tela não respondeu; escolhendo de novo...")

    def _preencher(self, campo, tipo, documento):
        """Digita e confere se o valor ficou no campo."""

        lido = ""

        for tentativa in range(3):

            try:

                campo.scroll_into_view_if_needed(timeout=3000)
                campo.click(timeout=5000)

                if tentativa == 0:
                    campo.fill(documento, timeout=5000)
                else:
                    # tecla por tecla, como uma pessoa
                    campo.fill("", timeout=5000)
                    campo.press_sequentially(documento, delay=40)

                self.pagina.wait_for_timeout(250)

                lido = campo.input_value(timeout=3000)

                if so_documento(lido) == documento:
                    return

            except ErroPlaywright as e:

                self.log(
                    f"   tentativa {tentativa + 1}: "
                    f"{str(e).splitlines()[0]}"
                )

            # O Salesforce pode ter redesenhado o campo: procura de novo
            campo = self._esperar(
                f"o campo {tipo}",
                self._t(TEMPO_ELEMENTO),
                *self._campo_documento(tipo)
            )

        raise Falha(
            f"digitei no campo {tipo}, mas o valor não ficou "
            f"(está “{lido}”)"
        )

    def _botao(self, nome, regra):
        """Botão pelo nome; prefere o azul (principal) da tela."""

        return self._esperar(
            f"o botão {nome}",
            self._t(TEMPO_ELEMENTO),
            lambda q: q.get_by_role("button", name=regra).and_(
                q.locator(".slds-button_brand, .slds-button--brand")
            ),
            lambda q: q.get_by_role("button", name=regra),
        )

    def _clicar(self, elemento):

        try:
            elemento.click(timeout=6000)
        except ErroPlaywright:
            # Barra do Salesforce por cima: aciona direto no elemento
            elemento.dispatch_event("click")

    def _linhas_resultado(self):
        """[(linha, texto)] das linhas que têm a seleção (radio)."""

        for quadro in self.pagina.frames:

            try:

                linhas = quadro.locator("tr, [role=row]").filter(
                    has=quadro.locator("input[type=radio], [role=radio]")
                )

                achadas = [
                    (linha, linha.inner_text())
                    for linha in linhas.all()
                    if linha.is_visible()
                ]

                if achadas:
                    return achadas

            except ErroPlaywright:
                continue

        return []

    @staticmethod
    def _celula(linha, coluna):
        """Valor da coluna na linha; None se a tabela não tem a coluna."""

        celula = linha.locator(f'[role][data-label="{coluna}"]')

        if not celula.count():
            return None

        valor = celula.first.get_attribute("data-cell-value")

        if not valor:
            valor = celula.first.inner_text()

        return " ".join(valor.split())

    def _avisos_sem_resultado(self):

        aviso = re.compile(
            r"(nenhum|sem)\s+(registro|resultado|cliente|cadastro)"
            r"|não\s+(foi|foram)\s+(encontrad|localizad)"
            r"|não\s+(encontrad|localizad)", re.I
        )

        total = 0

        for quadro in self.pagina.frames:
            try:
                total += sum(
                    e.is_visible() for e in quadro.get_by_text(aviso).all()
                )
            except ErroPlaywright:
                continue

        return total

    def _achar_linha(self, tipo, documento, avisos_antes):
        """
        Linha do resultado que mostra o documento pesquisado.
        Devolve (linha, texto, observação) ou None se não houver resultado.

        A coluna CPF/CNPJ da tabela manda; sem ela, procura na linha toda.
        """

        inicio = time.time()

        while time.time() - inicio < self._t(TEMPO_RESULTADO):

            linhas = self._linhas_resultado()

            if linhas:

                iguais = [
                    (l, t) for l, t in linhas
                    if any(
                        so_documento(parte).lstrip("0")
                        == documento.lstrip("0")
                        for parte in (
                            [self._celula(l, tipo)]
                            if self._celula(l, tipo)
                            else re.split(r"[\t\n ]+", t)
                        )
                    )
                ]

                if iguais:

                    obs = ""

                    if len(iguais) > 1:

                        obs = (
                            f" - {len(iguais)} resultados na pesquisa, "
                            f"usado o primeiro"
                        )

                        situacoes = [
                            self._celula(l, COLUNA_SITUACAO) or "sem situação"
                            for l, _ in iguais
                        ]

                        if len(set(situacoes)) > 1:
                            obs += (
                                " (situações diferentes: "
                                + ", ".join(situacoes) + ")"
                            )

                    return (*iguais[0], obs)

                # Uma linha só, sem mostrar documento nenhum: serve
                outro = re.compile(
                    r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}"
                    r"|\d{3}\.\d{3}\.\d{3}-\d{2}"
                    r"|(?<!\d)\d{14}(?!\d)"
                )

                if (
                    len(linhas) == 1
                    and not self._celula(linhas[0][0], tipo)
                    and not outro.search(linhas[0][1])
                ):
                    return (*linhas[0], "")

                # Pode ainda estar desenhando a tabela
                if time.time() - inicio > 6:
                    raise Falha(
                        "a pesquisa trouxe resultado, mas nenhuma "
                        f"linha mostra o documento {documento}"
                    )

            elif (
                time.time() - inicio > 2.5
                and self._avisos_sem_resultado() > avisos_antes
            ):
                return None

            if self._pediu_login():
                raise PrecisaLogin()

            self.pagina.wait_for_timeout(200)

        return None

    def _marcar_linha(self, linha):

        radio = linha.locator("input[type=radio], [role=radio]").first

        # O radio do Salesforce tem 1 pixel: tenta nele, depois no rótulo
        for acao in (
            lambda: radio.check(timeout=1500),
            lambda: linha.locator(
                "label, .slds-radio_faux, .slds-radio--faux"
            ).first.click(timeout=1500),
            lambda: radio.dispatch_event("click"),
        ):

            try:
                acao()
                if radio.is_checked(timeout=1000):
                    return
            except ErroPlaywright:
                continue

        raise Falha("não consegui selecionar a linha do resultado")

    # --------------------------------------------------------
    # CADASTRO
    # --------------------------------------------------------

    def _formulario_cpe(self):
        return self._visivel(lambda q: q.locator("input[name='Phone']"))

    def _campo_rfb(self):
        """Bloco do campo Situação Cadastral RFB (o mais interno)."""

        nome = exato(CAMPO_RFB)

        for quadro in self.pagina.frames:

            try:

                blocos = quadro.locator(".slds-form-element").filter(
                    has=quadro.locator("span, label").filter(has_text=nome)
                )

                # De dentro para fora: não pega o valor do campo vizinho
                for bloco in reversed(blocos.all()):
                    if bloco.is_visible():
                        return bloco

            except ErroPlaywright:
                continue

        return None

    def _ler_rfb(self):
        """Texto da situação, ou "" se não apareceu ou está vazia."""

        bloco = self._campo_rfb()

        if not bloco:
            return ""

        try:

            for alvo in (
                "force-record-output-picklist",
                "lightning-formatted-text",
                "[role=combobox]",
                "input, select",
                ".slds-form-element__static, .slds-form-element__control",
            ):

                for elemento in bloco.locator(alvo).all():

                    if not elemento.is_visible():
                        continue

                    if alvo == "input, select":
                        texto = elemento.input_value()
                    else:
                        texto = elemento.inner_text()

                        if not texto.strip() and alvo == "[role=combobox]":
                            texto = (
                                elemento.get_attribute("data-value") or ""
                            )

                    texto = " ".join(texto.split())

                    # "--Nenhum--" é lista sem valor
                    if not texto or texto.startswith("-"):
                        continue

                    # No bloco inteiro pode vir texto de botão ou ajuda:
                    # só vale se for uma situação conhecida
                    if (
                        alvo.startswith(".slds")
                        and classificar_baixada(texto) == "Não verificado"
                    ):
                        continue

                    return texto

        except ErroPlaywright:
            pass

        return ""

    def _esperar_cadastro(self):

        self._esperar(
            "o cadastro aberto",
            self._t(TEMPO_CADASTRO),
            lambda q: q.locator("input[name='Phone']"),
            lambda q: q.get_by_role(
                "tab", name=re.compile(r"^\s*(Detalhes|Contato)\b", re.I)
            ),
            lambda q: q.get_by_role(
                "link", name=re.compile(r"Contatos relacionados", re.I)
            ),
            lambda q: q.locator(".slds-form-element").filter(
                has=q.locator("span, label").filter(
                    has_text=exato(CAMPO_RFB)
                )
            ),
        )

    def _verificar_rfb(self, tempo):
        """Espera a situação aparecer; abre Detalhes e rola se precisar."""

        inicio = time.time()
        abriu_detalhes = False
        proxima_rolagem = 3.5

        while True:

            situacao = self._ler_rfb()

            if situacao:
                return situacao

            passou = time.time() - inicio

            if passou > tempo:
                return ""

            if passou > 2 and not self._formulario_cpe():

                if not abriu_detalhes:

                    abriu_detalhes = True

                    # X do aviso de endereço, que cobre a tela
                    fechar = self._visivel(
                        lambda q: q.get_by_role("dialog").get_by_role(
                            "button", name=re.compile(r"^(Close|Fechar)$")
                        ),
                        lambda q: q.locator(
                            "[role=dialog] button[title='Close']"
                        ),
                    )

                    if fechar:
                        self._clicar(fechar)
                        self.log("   aviso de endereço fechado")

                    aba = self._visivel(
                        lambda q: q.get_by_role(
                            "tab", name=re.compile(r"^\s*Detalhes\b", re.I)
                        )
                    )

                    if (
                        aba
                        and aba.get_attribute("aria-selected") != "true"
                    ):
                        self._clicar(aba)
                        self.log("   aba Detalhes aberta")

                elif passou > proxima_rolagem:

                    # O Salesforce só desenha o que aparece na tela
                    proxima_rolagem += 0.8
                    self.pagina.mouse.wheel(0, 500)

            self.pagina.wait_for_timeout(200)

    def _sair_sem_salvar(self):

        botao = self._visivel(
            lambda q: q.locator("button[name='CancelEdit']"),
            lambda q: q.locator("button[title='Cancelar']"),
        )

        if botao:
            self._clicar(botao)

    # --------------------------------------------------------
    # CONSULTA COMPLETA
    # --------------------------------------------------------

    @staticmethod
    def montar_resultado(
        status, origem="", situacao="", falhou="", acessou="Não"
    ):

        return {
            "Origem": origem,
            "Situação Cadastral": situacao,
            "Baixada?": classificar_baixada(situacao),
            "Acessou?": acessou,
            "Status": status,
            "_falhou": falhou
        }

    def consultar(self, tipo, documento):
        """
        Pesquisa, lê a situação na tabela do resultado e acessa o
        cadastro, menos nas situações de self.nao_acessar.
        """

        origem = situacao = ""
        acessou = "Não"
        etapa = "abrir a tela Buscar Cliente"

        try:

            self.voltar_para_pesquisa()

            self.log(f" • Buscar por: {tipo}")
            campo = self._escolher_tipo(tipo)

            etapa = f"preencher o {tipo}"
            self.log(f" • Preencher {tipo}: {documento}")
            self._preencher(campo, tipo, documento)

            etapa = "clicar em Buscar"
            self.log(" • Clicar em Buscar")
            avisos_antes = self._avisos_sem_resultado()
            self._clicar(self._botao("Buscar", exato("Buscar")))

            etapa = "ler o resultado da pesquisa"
            achado = self._achar_linha(
                tipo, documento, avisos_antes
            )

            if not achado:
                return self.montar_resultado("Não encontrado na pesquisa")

            linha, texto, observacao = achado
            origem = self._celula(linha, "Origem") or self._origem(texto)

            etapa = "ler a situação cadastral"
            na_tabela = self._celula(linha, COLUNA_SITUACAO)
            situacao = na_tabela or ""

            self.log(
                f" • Resultado: {situacao or 'sem situação na tabela'} "
                f"(origem: {origem})"
            )

            if nao_precisa_acessar(situacao, self.nao_acessar):

                self.log(" • Não precisa entrar no cadastro")

                return self.montar_resultado(
                    f"{situacao} - não acessado{observacao}",
                    origem,
                    situacao
                )

            etapa = "selecionar o resultado"
            self._marcar_linha(linha)

            etapa = "acessar o cadastro"
            self.log(" • Clicar em Continuar")
            self._clicar(
                self._botao("Continuar", re.compile("Continuar", re.I))
            )
            self._esperar_cadastro()
            acessou = "Sim"
            self.log(" • Cadastro acessado")

            status = "Acessado" + observacao

            # A tabela não trouxe a situação da empresa: olha no cadastro
            if tipo == "CNPJ" and not situacao:

                etapa = "verificar a situação no cadastro"
                situacao = self._verificar_rfb(self._t(TEMPO_RFB_CNPJ))

                self.log(
                    f" • Situação no cadastro: "
                    f"{situacao or '(não apareceu)'}"
                )

                if not situacao:
                    status += " - situação não exibida"

            self._sair_sem_salvar()

            resultado = self.montar_resultado(
                status, origem, situacao, acessou=acessou
            )

            # Baixa é de empresa: a pesquisa de CPF não mostra situação
            if tipo == "CPF" and not situacao:
                resultado["Baixada?"] = "Não se aplica (CPF)"

            return resultado

        except (Falha, ErroPlaywright) as e:

            if self.pagina.is_closed():
                raise

            if self._pediu_login():
                raise PrecisaLogin() from e

            motivo = (str(e).strip().splitlines() or [""])[0]

            self.log(f" ✖ Falha ao {etapa}: {motivo}")
            self._registrar_erro(documento)

            return self.montar_resultado(
                f"Erro ao {etapa}: {motivo}",
                origem,
                situacao,
                acessou=acessou,
                falhou=etapa.replace("CPF", "").replace("CNPJ", "")
            )

    @staticmethod
    def _origem(texto):

        for parte in re.split(r"[\t\n]+", texto):

            parte = " ".join(parte.split())

            if len(parte) <= 40 and re.search(
                r"\b(CPE|SALESFORCE)\b", parte, re.I
            ):
                return parte

        return "Não identificada"

    def _registrar_erro(self, documento):
        """Foto e lista dos campos da tela, para descobrir o que mudou."""

        if not self.pasta_erros:
            return

        try:

            os.makedirs(self.pasta_erros, exist_ok=True)

            base = os.path.join(
                self.pasta_erros,
                f"{time.strftime('%Y%m%d_%H%M%S')}_{documento}"
            )

            self.pagina.screenshot(path=base + ".png", timeout=10000)

            with open(base + ".txt", "w", encoding="utf-8") as arquivo:
                for quadro in self.pagina.frames:
                    arquivo.write(f"### {quadro.url}\n")
                    arquivo.write(
                        quadro.locator("body").aria_snapshot(timeout=10000)
                    )
                    arquivo.write("\n\n")

            self.log(f"   Foto da tela salva em: {base}.png")

        except (OSError, ErroPlaywright):
            pass
