"""Arquivo de resultado (Log_Final.xlsx): grava formatado e lê para continuar."""
import os
import time
from datetime import datetime
from pathlib import Path

COLUNAS = ["Linha", "CPF/CNPJ", "Tipo", "Origem", "Situação Cadastral", "Baixada?", "Acessou?", "Status"]
NOME = "Log_Final.xlsx"

CORES = {               # (fundo, fonte)
    "baixada": ("FFC7CE", "9C0006"),
    "suspensa": ("FFEB9C", "9C5700"),
    "acessado": ("C6EFCE", "006100"),
    "nao_encontrado": ("DDEBF7", "1F4E78"),
    "erro": ("EDEDED", "7F0000"),
    "invalido": ("EDEDED", "595959"),
}


def categoria(r) -> str:
    st = r.get("Status", "")
    sit = (r.get("Situação Cadastral") or "").lower()
    if st.startswith("Erro"):
        return "erro"
    if st.startswith("CPF/CNPJ inv"):
        return "invalido"
    if st.startswith("Não encontrado"):
        return "nao_encontrado"
    if r.get("Acessou?") == "Sim":
        return "acessado"
    if sit.startswith("baixad"):
        return "baixada"
    if sit.startswith("suspens"):
        return "suspensa"
    return "nao_acessado"


def contar(resultados) -> dict:
    c = {k: 0 for k in ("baixada", "suspensa", "acessado", "nao_encontrado", "erro", "invalido", "nao_acessado")}
    for r in resultados:
        c[categoria(r)] += 1
    return c


def _aba(wb, titulo, linhas, largura):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb.create_sheet(titulo)
    ws.append(COLUNAS)
    for r in linhas:
        ws.append([r.get(c, "") for c in COLUNAS])
        cor = CORES.get(categoria(r))
        if cor:
            for cel in ws[ws.max_row]:
                cel.fill = PatternFill("solid", fgColor=cor[0])
                cel.font = Font(color=cor[1])
    for cel in ws[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="1F4E79")
        cel.alignment = Alignment(vertical="center")
    for letra, w in zip("ABCDEFGH", largura):
        ws.column_dimensions[letra].width = w
    for (cel,) in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        cel.number_format = "@"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def gravar(caminho, resultados, planilha=""):
    """Grava à parte e troca no fim. Se o arquivo estiver aberto no Excel, usa outro nome. Devolve o caminho."""
    import openpyxl
    from openpyxl.styles import Font
    caminho = Path(caminho)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    largura = [8, 20, 7, 18, 20, 20, 10, 70]
    _aba(wb, "Resultado", resultados, largura)
    _aba(wb, "Baixadas e Suspensas",
         [r for r in resultados if categoria(r) in ("baixada", "suspensa")
          or (r.get("Situação Cadastral") or "").lower().startswith(("baixad", "suspens"))], largura)

    ws = wb.create_sheet("Resumo")
    c = contar(resultados)
    ws.append(["Resumo da consulta"])
    ws["A1"].font = Font(bold=True, size=14)
    for item in (("Planilha", planilha), ("Atualizado em", datetime.now().strftime("%d/%m/%Y %H:%M")),
                 ("Registros no resultado", len(resultados)), ("", ""),
                 ("Baixadas (não acessadas)", c["baixada"]), ("Suspensas (não acessadas)", c["suspensa"]),
                 ("Outras não acessadas", c["nao_acessado"]), ("Cadastros acessados", c["acessado"]),
                 ("Não encontrados", c["nao_encontrado"]), ("CPF/CNPJ inválidos", c["invalido"]), ("Com erro", c["erro"])):
        ws.append(list(item))
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 60

    temporario = caminho.with_name("~Log_gravando.xlsx")
    wb.save(temporario)
    try:
        os.replace(temporario, caminho)
    except PermissionError:
        caminho = caminho.with_name(time.strftime("Log_Final_%Y%m%d_%H%M%S.xlsx"))
        os.replace(temporario, caminho)
    return caminho


def ler(caminho) -> list[dict]:
    """Linhas da primeira aba de um log (desta versão ou das anteriores). [] se não for um log."""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        return []
    try:
        linhas = wb.worksheets[0].iter_rows(values_only=True)
        cab = [str(c or "").strip() for c in next(linhas, [])]
        if not set(COLUNAS) <= set(cab):
            return []
        out = []
        for v in linhas:
            d = {}
            for nome, val in zip(cab, v):
                if nome in COLUNAS:
                    if isinstance(val, float) and val.is_integer():
                        val = int(val)
                    d[nome] = "" if val is None else str(val)
            if d.get("Linha"):
                out.append(d)
        return out
    finally:
        wb.close()
