"""Mapeia onde a situação cadastral aparece na tela do FOCO aberta no Chrome do bot.

Só lê a tela: não clica, não preenche e não salva nada. Esconde CPF, CNPJ, telefone e e-mail.
"""

import os
import re
import unicodedata
from pathlib import Path

for _var in ("NO_PROXY", "no_proxy"):
    os.environ[_var] = ",".join(
        filter(None, [os.environ.get(_var), "127.0.0.1", "localhost"])
    )

from playwright.sync_api import sync_playwright


ROTULO = re.compile(r"situacao|rfb|receita federal")
VALOR = re.compile(
    r"^(baixad|ativ|inativ|suspens|inapt|nul|regular|cancelad)[a-z]*\b"
)
IGNORAR = {"SCRIPT", "STYLE", "NOSCRIPT", "TEMPLATE"}


def normalizar(t):
    t = unicodedata.normalize("NFD", t or "")
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return " ".join(t.lower().split())


def mascarar(t):
    """Esconde CPF, CNPJ, telefone e e-mail."""
    t = re.sub(r"\S+@\S+", "[email]", t)
    return re.sub(r"\d(?:[\d./() -]{6,})\d", "[numero]", t)


def atributos(no):
    a = no.get("attributes") or []
    return dict(zip(a[::2], a[1::2]))


def tag(no):
    partes = [no["nodeName"].lower()]
    for k, v in atributos(no).items():
        if k == "style" or k.startswith("on") or k in ("href", "src", "d"):
            continue
        partes.append(f'{k}="{mascarar(v)[:120]}"')
    return "<" + " ".join(partes) + ">"


def filhos(no):
    """Filhos de verdade, inclusive dentro de shadow DOM e iframe."""
    out = [("[shadow] ", f) for f in no.get("shadowRoots") or []]
    if no.get("contentDocument"):
        out.append(("[iframe] ", no["contentDocument"]))
    return out + [("", f) for f in no.get("children") or []]


def achar(no, caminho, achados):
    if no["nodeName"] in IGNORAR:
        return
    if no["nodeType"] == 3:
        n = normalizar(no["nodeValue"])
        if n and len(n) < 80 and (ROTULO.search(n) or VALOR.match(n)):
            achados.append((no["nodeValue"], caminho))
        return
    a = atributos(no)
    for k in ("value", "data-value", "aria-label", "title", "field-label"):
        n = normalizar(a.get(k))
        if n and len(n) < 80 and (ROTULO.search(n) or VALOR.match(n)):
            achados.append((f"{k}={a[k]}", caminho + [no]))
            break
    for _, f in filhos(no):
        achar(f, caminho + [no], achados)


def desenhar(no, nivel, linhas, marca=""):
    if no["nodeName"] in IGNORAR or len(linhas) > 70:
        return
    recuo = "  " * nivel + marca
    if no["nodeType"] == 3:
        t = " ".join(no["nodeValue"].split())
        if t:
            linhas.append(recuo + '"' + mascarar(t)[:100] + '"')
        return
    if no["nodeType"] == 1:
        linhas.append(recuo + tag(no))
    for m, f in filhos(no):
        desenhar(f, nivel + 1, linhas, m)


def na_tela(cdp, caminho):
    for no in reversed(caminho):
        if no["nodeType"] == 1:
            try:
                m = cdp.send(
                    "DOM.getBoxModel", {"backendNodeId": no["backendNodeId"]}
                )["model"]
                return m["width"] > 0 and m["height"] > 0
            except Exception:
                return False
    return False


def mapear(saida, porta=9222):
    """Grava o mapa em saida. Devolve quantos pontos visíveis achou (None se o FOCO não está aberto)."""
    texto, total = [], 0

    with sync_playwright() as pw:
        chrome = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{porta}")
        contexto = chrome.contexts[0]
        abas = [p for p in contexto.pages if "force.com" in p.url]

        if not abas:
            return None

        for n, pagina in enumerate(abas, 1):
            cdp = contexto.new_cdp_session(pagina)
            raiz = cdp.send(
                "DOM.getDocument", {"depth": -1, "pierce": True}
            )["root"]
            achados = []
            achar(raiz, [], achados)
            achados = [(t, c, na_tela(cdp, c)) for t, c in achados]
            achados.sort(key=lambda x: not x[2])
            total += sum(v for _, _, v in achados)

            endereco = pagina.url.split("?")[0]
            texto.append(f"##### ABA {n}: {endereco}")
            texto.append("Quadros: " + ", ".join(
                f.url.split("?")[0][:100] for f in pagina.frames[1:]
            ))
            try:
                texto.append("Abas da tela: " + " | ".join(
                    mascarar(" ".join(x.split()))
                    for x in pagina.get_by_role("tab").all_inner_texts()
                ))
            except Exception:
                pass

            for i, (t, caminho, visivel) in enumerate(achados[:25], 1):
                elementos = [x for x in caminho if x["nodeType"] == 1]
                texto.append(
                    f"\n=== {i}. {mascarar(' '.join(t.split()))} "
                    f"({'visível' if visivel else 'escondido'})"
                )
                texto.append("Caminho: " + " > ".join(
                    x["nodeName"].lower() for x in elementos[-18:]
                ))
                bloco = []
                desenhar(elementos[-6:][0], 0, bloco)
                texto += bloco
            texto.append("")

    Path(saida).write_text("\n".join(texto), encoding="utf-8")
    return total
