"""Grava o que a pessoa faz no Chrome do bot, para montar o próximo script.

Registra cliques, valores digitados ou escolhidos, teclas (Enter, Tab, Esc), páginas abertas e,
a cada tela nova, os campos e botões visíveis, a estrutura da página e uma foto.
Senhas nunca são gravadas. Com "esconder dados pessoais", CPF, CNPJ, telefone e e-mail viram marcadores.

Resultado: uma pasta (e um .zip) com passos.md (para ler), passos.json (completo) e paginas/.
"""
from __future__ import annotations

import json
import os
import queue
import re
import secrets
import time
import zipfile
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

for _var in ("NO_PROXY", "no_proxy"):
    os.environ[_var] = ",".join(filter(None, [os.environ.get(_var), "127.0.0.1", "localhost"]))

from .documentos import cnpj_valido, cpf_valido  # noqa: E402

MAX_TELAS = 300

# ---------------------------------------------------------------------------
# Script colocado em cada página. Ele só observa: não muda nada na tela.
# ---------------------------------------------------------------------------
_JS = r"""
(() => {
  const B = "__BINDING__";
  if (window["__g_" + B]) return;
  window["__g_" + B] = 1;
  const txt = s => (s || "").replace(/\s+/g, " ").trim().slice(0, 160);
  const porId = (el, id) => { const r = el.getRootNode(); return (r.getElementById && r.getElementById(id)) || document.getElementById(id); };
  const acima = n => n.parentElement || (n.getRootNode && n.getRootNode().host) || null;

  function papel(el) {
    const r = el.getAttribute && el.getAttribute("role"); if (r) return r;
    const t = el.tagName.toLowerCase(), ty = (el.type || "").toLowerCase();
    if (t === "input") return {checkbox: "checkbox", radio: "radio", button: "button", submit: "button", search: "searchbox"}[ty] || "textbox";
    return {a: "link", button: "button", select: "combobox", textarea: "textbox", option: "option", li: "listitem",
            td: "cell", th: "columnheader", tr: "row", img: "img", label: "label"}[t] || t;
  }
  function nome(el) {
    const a = el.getAttribute("aria-label"); if (a) return txt(a);
    const lb = el.getAttribute("aria-labelledby");
    if (lb) { const t = txt(lb.split(/\s+/).map(i => porId(el, i)).filter(Boolean).map(x => x.textContent).join(" ")); if (t) return t; }
    if (el.id) { const r = el.getRootNode(); const esc = window.CSS && window.CSS.escape ? window.CSS.escape(el.id) : el.id.replace(/["\\]/g, "\\$&");
      const l = r.querySelector && r.querySelector('label[for="' + esc + '"]'); if (l) return txt(l.textContent); }
    const lab = el.closest && el.closest("label"); if (lab) return txt(lab.textContent);
    if (/^(BUTTON|A|OPTION|LI|SPAN|TD|TH|LABEL)$/.test(el.tagName) || /button|link|option|tab|menuitem|cell/.test(el.getAttribute("role") || "")) {
      const t = txt(el.innerText || el.textContent); if (t) return t;
    }
    return txt(el.getAttribute("title") || el.getAttribute("placeholder") || el.getAttribute("alt") || "");
  }
  function rotulo(el) {
    let n = el;
    for (let i = 0; i < 14 && n; i++, n = acima(n)) {
      if (n.classList && n.classList.contains("slds-form-element")) {
        const l = n.querySelector("label, .slds-form-element__label, legend");
        if (l) return txt(l.textContent);
      }
    }
    return "";
  }
  function caminho(lista) {
    return lista.filter(n => n.nodeType === 1).slice(0, 12).map(n => {
      let s = n.tagName.toLowerCase();
      if (n.id && !/^\d|[0-9]{3,}/.test(n.id)) s += "#" + n.id;
      const c = [...(n.classList || [])].filter(x => !/^[a-z]+-[0-9a-z]{6,}$/.test(x)).slice(0, 2);
      if (c.length) s += "." + c.join(".");
      if (n.shadowRoot) s += "{shadow}";
      return s;
    }).reverse().join(" > ");
  }
  function descrever(el, lista) {
    const d = {tag: el.tagName.toLowerCase(), papel: papel(el), nome: nome(el), rotulo: rotulo(el),
               tipo: el.type || "", name: el.getAttribute("name") || "", id: el.id || "",
               classes: [...(el.classList || [])].slice(0, 4).join(" "), titulo: el.getAttribute("title") || "",
               placeholder: el.getAttribute("placeholder") || "", data: {}};
    for (const a of el.attributes || []) if (a.name.startsWith("data-") && a.value.length < 80) d.data[a.name] = a.value;
    const tr = el.closest && el.closest("tr, [role=row]");
    if (tr) d.linha = txt(tr.innerText).slice(0, 220);
    let n = el;
    for (let i = 0; i < 40 && n; i++, n = acima(n)) {
      if (n.getAttribute && (n.getAttribute("role") === "dialog" || (n.classList && n.classList.contains("modal-container")))) {
        const h = n.querySelector("h1, h2, h3"); d.dialogo = txt(h ? h.textContent : "janela"); break;
      }
    }
    if (lista) d.caminho = caminho(lista);
    return d;
  }
  function alvoDoClique(lista) {
    for (const n of lista) {
      if (n.nodeType !== 1) continue;
      const r = n.getAttribute("role") || "";
      if (/^(A|BUTTON|INPUT|SELECT|TEXTAREA|OPTION|LABEL)$/.test(n.tagName) ||
          /button|link|option|tab|menuitem|checkbox|radio|combobox|switch|gridcell|cell|row/.test(r)) return n;
    }
    return lista.find(n => n.nodeType === 1);
  }
  const enviar = o => { try { window[B](JSON.stringify(Object.assign(o, {url: location.href, titulo: document.title}))); } catch (_) {} };

  addEventListener("click", e => {
    const lista = e.composedPath(); const el = alvoDoClique(lista); if (!el) return;
    enviar({tipo: (el.type || "") === "password" ? "senha" : "clique", alvo: descrever(el, lista)});
  }, true);
  // "change" não sai de dentro dos componentes do Salesforce; "input" e "focusout" saem.
  const vistos = new WeakSet();
  const valorDe = e => {
    if (vistos.has(e)) return; vistos.add(e);
    const lista = e.composedPath(); const el = lista[0]; if (!el || !el.tagName) return;
    const campo = /^(INPUT|SELECT|TEXTAREA)$/.test(el.tagName);
    if (e.type === "focusout" && !(campo && !/^(checkbox|radio|button|submit)$/.test(el.type || ""))) return;
    if (e.type === "input" && !(el.tagName === "SELECT" || /^(checkbox|radio)$/.test(el.type || ""))) return;
    if ((el.type || "") === "password") { enviar({tipo: "senha", alvo: descrever(el, lista)}); return; }
    let v = "";
    if (el.tagName === "SELECT") v = txt(el.selectedOptions[0] && el.selectedOptions[0].text);
    else if (el.type === "checkbox" || el.type === "radio") v = el.checked ? "marcado" : "desmarcado";
    else v = String(el.value == null ? "" : el.value).slice(0, 300);
    enviar({tipo: "valor", alvo: descrever(el, lista), valor: v});
  };
  // Saídas de campo dentro do mesmo componente não chegam à página: escuta em cada componente
  const ouvir = raiz => {
    if (!raiz || raiz["__o_" + B]) return; raiz["__o_" + B] = 1;
    for (const ev of ["change", "input", "focusout"]) raiz.addEventListener(ev, valorDe, true);
  };
  ouvir(window);
  const original = Element.prototype.attachShadow;
  Element.prototype.attachShadow = function (op) { const r = original.call(this, op); try { ouvir(r); } catch (_) {} return r; };
  const varrer = raiz => raiz.querySelectorAll("*").forEach(el => { if (el.shadowRoot) { ouvir(el.shadowRoot); varrer(el.shadowRoot); } });
  try { varrer(document); } catch (_) {}
  addEventListener("keydown", e => {
    if (!["Enter", "Tab", "Escape"].includes(e.key)) return;
    const lista = e.composedPath(); const el = lista[0];
    enviar({tipo: "tecla", tecla: e.key, alvo: el && el.tagName ? descrever(el, lista) : null});
  }, true);

  // Para as fotos de tela: campos e botões visíveis, inclusive dentro de componentes
  window["__campos_" + B] = () => {
    const out = [], vistos = new Set();
    const sel = "input:not([type=hidden]), select, textarea, button, a[href], [role=button], [role=combobox], [role=tab], [role=link], [role=radio], [role=checkbox], [role=option], [role=gridcell], th";
    const visitar = raiz => {
      raiz.querySelectorAll(sel).forEach(el => {
        if (vistos.has(el) || out.length > 400) return; vistos.add(el);
        const r = el.getBoundingClientRect();
        if (r.width < 2 || r.height < 2 || getComputedStyle(el).visibility === "hidden") return;
        const d = descrever(el, null); delete d.data;
        if (el.value !== undefined && el.tagName !== "BUTTON" && (el.type || "") !== "password") d.valor = String(el.value).slice(0, 120);
        out.push(d);
      });
      raiz.querySelectorAll("*").forEach(el => { if (el.shadowRoot) visitar(el.shadowRoot); });
    };
    visitar(document);
    return out;
  };
  window["__assinatura_" + B] = () => {
    const dlg = [...document.querySelectorAll("[role=dialog], .modal-container")].map(d => txt((d.querySelector("h1,h2,h3") || {}).textContent)).join("|");
    let campos = 0, linhas = 0;
    const contar = raiz => {
      raiz.querySelectorAll("input:not([type=hidden]), select, textarea").forEach(el => { const r = el.getBoundingClientRect(); if (r.width > 1) campos++; });
      linhas += raiz.querySelectorAll("tr, [role=row]").length;
      raiz.querySelectorAll("*").forEach(el => { if (el.shadowRoot) contar(el.shadowRoot); });
    };
    contar(document);
    return [location.href.split("?")[0], document.title, dlg, campos, Math.min(linhas, 50)].join(" ~ ");
  };
})();
"""


# ---------------------------------------------------------------------------
# Dados pessoais
# ---------------------------------------------------------------------------
_EMAIL = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
_CNPJ_FMT = re.compile(r"\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b")
_CPF_FMT = re.compile(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b")
_FONE = re.compile(r"(?:\+?55\s?)?\(?\b\d{2}\)?\s?9?\d{4}[-\s]?\d{4}\b")
_NUMEROS = re.compile(r"\b\d{8,}\b")


def mascarar(texto: str) -> str:
    if not texto:
        return texto
    t = _EMAIL.sub("[e-mail]", str(texto))
    t = _CNPJ_FMT.sub("[CNPJ]", t)
    t = _CPF_FMT.sub("[CPF]", t)

    def numero(m):
        d = m.group(0)
        if len(d) == 14 and cnpj_valido(d):
            return "[CNPJ]"
        if len(d) == 11 and cpf_valido(d):
            return "[CPF]"
        return f"[número de {len(d)} dígitos]"
    t = _NUMEROS.sub(numero, t)
    return _FONE.sub("[telefone]", t)


def descrever_valor(valor: str) -> str:
    """O que foi digitado, sem o dado em si: o próximo script precisa saber o tipo e o formato."""
    v = (valor or "").strip()
    if not v:
        return "(vazio)"
    d = re.sub(r"\D", "", v)
    pontuado = bool(re.search(r"[.\-/()]", v))
    if d and not re.search(r"[A-Za-z]", v):
        forma = "com pontuação" if pontuado else "só números"
        if len(d) == 14 and cnpj_valido(d):
            return f"[CNPJ, {forma}]"
        if len(d) == 11 and cpf_valido(d):
            return f"[CPF, {forma}]"
        if len(d) in (10, 11, 12, 13):
            return f"[telefone? {len(d)} dígitos, {forma}]"
        if len(d) == 8:
            return f"[CEP ou data? 8 dígitos, {forma}]"
    if _EMAIL.fullmatch(v):
        return "[e-mail]"
    return mascarar(v)


def localizador(alvo: dict) -> str:
    """Sugestão de como achar o elemento com Playwright."""
    if not alvo:
        return ""
    papel, nome = alvo.get("papel", ""), (alvo.get("nome") or "").replace('"', "'")
    if nome and papel in ("button", "link", "tab", "option", "checkbox", "radio", "combobox", "menuitem",
                          "textbox", "searchbox", "columnheader", "cell", "gridcell"):
        return f'get_by_role("{papel}", name="{nome[:60]}")'
    if alvo.get("rotulo"):
        return f'get_by_label("{alvo["rotulo"][:60]}")'
    if alvo.get("name"):
        return f'locator("{alvo["tag"]}[name=\'{alvo["name"]}\']")'
    if alvo.get("placeholder"):
        return f'get_by_placeholder("{alvo["placeholder"][:60]}")'
    if nome:
        return f'get_by_text("{nome[:60]}")'
    return ""


# ---------------------------------------------------------------------------
class Gravacao:
    """Roda num segundo plano próprio: os comandos da tela chegam pela fila."""

    def __init__(self, nome, pasta_base, porta=9222, esconder=True, fotos=True, ao_passo=print):
        limpo = re.sub(r"[^\w -]", "", nome or "").strip()[:40] or "gravacao"
        self.pasta = Path(pasta_base) / f"{datetime.now():%Y%m%d_%H%M}_{limpo}"
        self.porta = porta
        self.esconder = esconder
        self.fotos = fotos
        self.ao_passo = ao_passo
        self.binding = "__gravar_" + secrets.token_hex(4)
        self.comandos: queue.Queue = queue.Queue()
        self.eventos: list[dict] = []
        self.telas = 0
        self.pausado = False
        self.inicio = datetime.now()
        self._pendentes: dict = {}          # página -> quando conferir se a tela mudou
        self._assinaturas: dict = {}
        self._ultimo = None
        self._recentes: list = []           # (quando, chave) para não repetir o mesmo evento
        self._ult_clique = (0.0, None)      # (quando, alvo) do último clique

    # comandos da tela ---------------------------------------------------
    def pausar(self, sim: bool):
        self.comandos.put(("pausar", sim))

    def capturar(self):
        self.comandos.put(("capturar", None))

    def anotar(self, texto: str):
        self.comandos.put(("anotar", texto))

    def parar(self):
        self.comandos.put(("parar", None))

    # ------------------------------------------------------------------
    def _m(self, t):
        return mascarar(t) if self.esconder else t

    def _url(self, url):
        if not self.esconder:
            return url
        p = urlsplit(url)
        return f"{p.scheme}://{p.netloc}{p.path}" + ("?…" if p.query else "")

    def _limpar_alvo(self, alvo):
        if not alvo:
            return alvo
        a = dict(alvo)
        for k in ("nome", "rotulo", "linha", "titulo", "placeholder", "dialogo", "id", "valor"):
            if a.get(k):
                a[k] = self._m(a[k])
        if a.get("data"):
            a["data"] = {k: self._m(v) for k, v in a["data"].items()}
        return a

    def _registrar(self, ev: dict, resumo: str):
        ev = {"n": len(self.eventos) + 1, "hora": datetime.now().strftime("%H:%M:%S"), **ev}
        self.eventos.append(ev)
        self.ao_passo(f"{ev['n']:>3}. {resumo}")
        return ev

    def _receber(self, fonte, carga):
        """Chamado pela página (dentro do segundo plano da gravação)."""
        if self.pausado:
            return
        try:
            d = json.loads(carga)
        except ValueError:
            return
        pagina = fonte["page"]
        alvo = self._limpar_alvo(d.get("alvo"))
        base = {"url": self._url(d.get("url", "")), "titulo_pagina": self._m(d.get("titulo", ""))}
        tipo = d.get("tipo")
        nome_alvo = ((alvo or {}).get("nome") or (alvo or {}).get("rotulo") or (alvo or {}).get("name")
                     or (alvo or {}).get("tag", ""))
        if tipo == "senha":
            if self._ultimo != "senha":
                self._registrar({"tipo": "senha", **base}, "Senha digitada (não foi gravada)")
            self._ultimo = "senha"
            return
        agora = time.time()
        chave = json.dumps([tipo, alvo and {k: alvo.get(k) for k in ("papel", "nome", "rotulo", "name", "id", "tag")},
                            d.get("valor"), d.get("tecla")], sort_keys=True)
        self._recentes = [(q, c) for q, c in self._recentes if agora - q < 2]
        if any(c == chave for _, c in self._recentes):
            return                                  # o mesmo evento, avisado por mais de um componente
        self._recentes.append((agora, chave))
        self._ultimo = chave
        papel = (alvo or {}).get("papel")
        quando, anterior = self._ult_clique
        if tipo == "valor" and papel in ("radio", "checkbox") and anterior and agora - quando < 1.5:
            return                                  # marcar já aparece como o clique
        if tipo == "clique":
            ult = self.eventos[-1] if self.eventos else None
            if (papel in ("radio", "checkbox") and anterior and anterior.get("tag") == "label" and agora - quando < 0.8
                    and ult and ult.get("tipo") == "clique" and ult.get("alvo") == anterior):
                self.eventos.pop()                  # clique no rótulo que marcou este radio: fica só um
                self.ao_passo("    (o clique anterior foi juntado a este)")
            self._ult_clique = (agora, alvo)
            self._registrar({"tipo": "clique", "alvo": alvo, "localizador": localizador(alvo), **base},
                            f"Clicou em {alvo.get('papel')} “{nome_alvo[:60]}”")
            self._pendentes[pagina] = time.time() + 1.5
        elif tipo == "valor":
            bruto = d.get("valor", "")
            valor = descrever_valor(bruto) if self.esconder else bruto
            self._registrar({"tipo": "valor", "alvo": alvo, "valor": valor, "localizador": localizador(alvo), **base},
                            f"Preencheu “{(alvo.get('rotulo') or nome_alvo)[:50]}” com {valor}")
            self._pendentes[pagina] = time.time() + 1.5
        elif tipo == "tecla":
            self._registrar({"tipo": "tecla", "tecla": d.get("tecla"), "alvo": alvo, **base},
                            f"Apertou {d.get('tecla')}" + (f" em “{nome_alvo[:40]}”" if alvo else ""))
            self._pendentes[pagina] = time.time() + 1.5

    def _navegou(self, pagina, quadro):
        if self.pausado or quadro != pagina.main_frame:
            return
        url = self._url(quadro.url)
        if url.startswith(("about:", "chrome", "devtools")):
            return
        self._registrar({"tipo": "pagina", "url": url}, f"Abriu a página {url[:90]}")
        self._pendentes[pagina] = time.time() + 2.0

    # ------------------------------------------------------------------
    def _preparar(self, pagina, injetar=True):
        js = _JS.replace("__BINDING__", self.binding)
        pagina.on("framenavigated", lambda q: self._navegou(pagina, q))
        self._pendentes[pagina] = time.time() + 2.0
        if not injetar:
            return                  # página nova: o script entra sozinho (add_init_script)
        for q in pagina.frames:
            try:
                q.evaluate(js)
            except Exception:  # noqa: BLE001 - quadro de outro site ou trocando
                pass

    def _capturar(self, pagina, motivo):
        if self.telas >= MAX_TELAS or pagina.is_closed():
            return
        b = self.binding
        try:
            assinatura = pagina.evaluate(f"window['__assinatura_{b}'] ? window['__assinatura_{b}']() : ''")
        except Exception:  # noqa: BLE001
            return
        if motivo == "auto" and assinatura == self._assinaturas.get(pagina):
            return
        self._assinaturas[pagina] = assinatura
        self.telas += 1
        n = self.telas
        destino = self.pasta / "paginas"
        destino.mkdir(parents=True, exist_ok=True)
        linhas = [f"Tela {n:02d} — capturada às {datetime.now():%H:%M:%S} ({'pedida por você' if motivo == 'manual' else 'automática'})",
                  f"Endereço: {self._url(pagina.url)}", f"Título: {self._m(pagina.title())}", ""]
        try:
            campos = pagina.evaluate(f"window['__campos_{b}'] ? window['__campos_{b}']() : []")
        except Exception:  # noqa: BLE001
            campos = []
        linhas.append(f"== Campos e botões visíveis ({len(campos)}) ==")
        for c in campos:
            c = self._limpar_alvo(c)
            if c.get("valor"):
                c["valor"] = descrever_valor(c["valor"]) if self.esconder else c["valor"]
            partes = [c.get("papel", ""), f"“{c.get('nome') or ''}”"]
            for k in ("rotulo", "name", "tipo", "placeholder", "valor", "dialogo"):
                if c.get(k):
                    partes.append(f"{k}={c[k]}")
            sug = localizador(c)
            linhas.append("  - " + " ".join(partes) + (f"   → {sug}" if sug else ""))
        linhas += ["", "== Estrutura da página (árvore de acessibilidade) =="]
        for q in pagina.frames:
            try:
                arvore = q.locator("body").aria_snapshot(timeout=8000)
            except Exception:  # noqa: BLE001
                continue
            if q != pagina.main_frame:
                linhas.append(f"--- quadro: {self._url(q.url)}")
            linhas.append(self._m(arvore))
        (destino / f"{n:02d}.txt").write_text("\n".join(linhas), encoding="utf-8")
        foto = ""
        if self.fotos:
            try:
                pagina.screenshot(path=str(destino / f"{n:02d}.png"), timeout=10000)
                foto = f"paginas/{n:02d}.png"
            except Exception:  # noqa: BLE001
                pass
        self._registrar({"tipo": "tela", "tela": n, "arquivo": f"paginas/{n:02d}.txt", "foto": foto,
                         "url": self._url(pagina.url), "titulo_pagina": self._m(pagina.title()), "campos": len(campos)},
                        f"Tela {n:02d} guardada: {self._m(pagina.title())[:50]} ({len(campos)} campos/botões)")

    # ------------------------------------------------------------------
    def rodar(self) -> Path:
        """Grava até receber 'parar'. Devolve o caminho do .zip."""
        from playwright.sync_api import sync_playwright
        self.pasta.mkdir(parents=True, exist_ok=True)
        with sync_playwright() as pw:
            chrome = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{self.porta}")
            contexto = chrome.contexts[0]
            contexto.expose_binding(self.binding, self._receber)
            contexto.add_init_script(_JS.replace("__BINDING__", self.binding))
            for p in contexto.pages:
                if not p.url.startswith(("devtools:", "chrome-extension:")):
                    self._preparar(p)
            contexto.on("page", lambda p: self._preparar(p, injetar=False))
            self.ao_passo("Gravando. Use o Chrome do bot normalmente.")
            ativa = next((p for p in contexto.pages if "force.com" in p.url), contexto.pages[0] if contexto.pages else None)
            if ativa:
                self._pendentes[ativa] = time.time()
            while True:
                try:
                    cmd, arg = self.comandos.get_nowait()
                except queue.Empty:
                    cmd = None
                if cmd == "parar":
                    break
                if cmd == "pausar":
                    self.pausado = arg
                    self._registrar({"tipo": "pausa", "pausado": arg}, "Gravação pausada" if arg else "Gravação retomada")
                elif cmd == "anotar" and arg.strip():
                    self._registrar({"tipo": "anotacao", "texto": arg.strip()}, f"Anotação: {arg.strip()}")
                elif cmd == "capturar":
                    alvo = next((p for p in reversed(contexto.pages) if "force.com" in p.url and not p.is_closed()), None) \
                        or next((p for p in contexto.pages if not p.is_closed()), None)
                    if alvo:
                        self._capturar(alvo, "manual")
                agora = time.time()
                for pagina, quando in list(self._pendentes.items()):
                    if pagina.is_closed():
                        self._pendentes.pop(pagina, None)
                    elif agora >= quando and not self.pausado:
                        self._pendentes.pop(pagina, None)
                        self._capturar(pagina, "auto")
                paginas = [p for p in contexto.pages if not p.is_closed()]
                if not paginas:
                    time.sleep(0.2)
                    continue
                try:
                    paginas[0].wait_for_timeout(200)     # deixa os avisos das páginas chegarem
                except Exception:  # noqa: BLE001
                    time.sleep(0.2)
        return self._salvar()

    def _salvar(self) -> Path:
        fim = datetime.now()
        (self.pasta / "passos.json").write_text(json.dumps(
            {"inicio": self.inicio.isoformat(timespec="seconds"), "fim": fim.isoformat(timespec="seconds"),
             "dados_pessoais_escondidos": self.esconder, "eventos": self.eventos}, ensure_ascii=False, indent=1),
            encoding="utf-8")
        md = [f"# Gravação: {self.pasta.name}", "",
              f"- Início: {self.inicio:%d/%m/%Y %H:%M:%S} · Fim: {fim:%H:%M:%S}",
              f"- Passos: {sum(e['tipo'] in ('clique', 'valor', 'tecla') for e in self.eventos)} · Telas guardadas: {self.telas}",
              f"- Dados pessoais escondidos: {'sim' if self.esconder else 'NÃO'}"
              + (" · As fotos podem mostrar dados de clientes." if self.fotos else ""), ""]
        for e in self.eventos:
            t = e["tipo"]
            if t == "pagina":
                md += ["", f"## {e['n']}. Página aberta: {e['url']}"]
            elif t == "tela":
                md.append(f"> **Tela {e['tela']:02d}** — {e['titulo_pagina']} ({e['campos']} campos/botões): "
                          f"`{e['arquivo']}`" + (f" · foto `{e['foto']}`" if e["foto"] else ""))
            elif t == "anotacao":
                md.append(f"\n**📝 {e['n']}. Anotação:** {e['texto']}\n")
            elif t == "senha":
                md.append(f"{e['n']}. ({e['hora']}) Digitou a senha — não gravada")
            elif t == "pausa":
                md.append(f"_{e['hora']} — {'pausou' if e['pausado'] else 'retomou'} a gravação_")
            else:
                a = e.get("alvo") or {}
                if t == "clique":
                    frase = f"Clicou em **{a.get('papel')}** “{a.get('nome') or a.get('rotulo') or a.get('tag')}”"
                elif t == "valor":
                    frase = f"Preencheu **“{a.get('rotulo') or a.get('nome') or a.get('name') or a.get('tag')}”** com `{e['valor']}`"
                else:
                    frase = f"Apertou **{e['tecla']}**" + (
                        f" em “{a.get('nome') or a.get('rotulo') or a.get('name') or a.get('tag')}”" if a else "")
                md.append(f"{e['n']}. ({e['hora']}) {frase}")
                det = []
                if e.get("localizador"):
                    det.append(f"localizar: `{e['localizador']}`")
                for k, rot in (("rotulo", "campo"), ("name", "name"), ("dialogo", "janela"), ("linha", "linha da tabela")):
                    if a.get(k) and not (k == "rotulo" and t == "valor"):
                        det.append(f"{rot}: {a[k]}")
                if a.get("data"):
                    det.append("atributos: " + ", ".join(f"{k}={v}" for k, v in list(a["data"].items())[:4]))
                if a.get("caminho"):
                    det.append(f"caminho: `{a['caminho']}`")
                det.append(f"página: {e.get('titulo_pagina', '')}")
                md += [f"   - {x}" for x in det]
        (self.pasta / "passos.md").write_text("\n".join(md) + "\n", encoding="utf-8")
        arquivo_zip = self.pasta.with_suffix(".zip")
        with zipfile.ZipFile(arquivo_zip, "w", zipfile.ZIP_DEFLATED) as z:
            for f in sorted(self.pasta.rglob("*")):
                if f.is_file():
                    z.write(f, f.relative_to(self.pasta.parent))
        return arquivo_zip
