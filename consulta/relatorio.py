"""Arquivos de resultado (Log_Final.xlsx da consulta, Log_PCD.xlsx da atualização de PCD).

Cada tipo de execução tem um Modelo: colunas, categorias com cores e o resumo.
Grava formatado a cada registro e lê de volta para continuar de onde parou.
"""
from __future__ import annotations

import os
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

CORES = {               # (fundo, fonte)
    "vermelho": ("FFC7CE", "9C0006"),
    "amarelo": ("FFEB9C", "9C5700"),
    "verde": ("C6EFCE", "006100"),
    "azul": ("DDEBF7", "1F4E78"),
    "cinza": ("EDEDED", "595959"),
    "erro": ("EDEDED", "7F0000"),
}


@dataclass
class Modelo:
    nome_arquivo: str                       # Log_Final.xlsx
    colunas: list[str]
    larguras: list[int]
    chave: str                              # coluna que, com "Linha", identifica o registro
    categoria: Callable[[dict], str]
    categorias: dict[str, tuple[str, str]]  # categoria -> (texto no resumo, cor)
    aba_extra: tuple[str, Callable[[dict], bool]] | None = None
    texto_coluna: list[str] = field(default_factory=list)   # colunas gravadas como texto

    @property
    def prefixo(self):
        return Path(self.nome_arquivo).stem

    def contar(self, resultados) -> dict:
        c = {k: 0 for k in self.categorias}
        for r in resultados:
            k = self.categoria(r)
            c[k] = c.get(k, 0) + 1
        return c

    def texto_resumo(self, contagem) -> str:
        return "\n".join(f"{nome}: {contagem.get(k, 0)}" for k, (nome, _) in self.categorias.items())

    # ------------------------------------------------------------------
    def _aba(self, wb, titulo, linhas):
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
        ws = wb.create_sheet(titulo)
        ws.append(self.colunas)
        for r in linhas:
            ws.append([r.get(c, "") for c in self.colunas])
            cor = CORES.get(self.categorias.get(self.categoria(r), ("", ""))[1])
            if cor:
                for cel in ws[ws.max_row]:
                    cel.fill = PatternFill("solid", fgColor=cor[0])
                    cel.font = Font(color=cor[1])
        for cel in ws[1]:
            cel.font = Font(bold=True, color="FFFFFF")
            cel.fill = PatternFill("solid", fgColor="1F4E79")
            cel.alignment = Alignment(vertical="center")
        for i, w in enumerate(self.larguras, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for nome in self.texto_coluna:
            if nome in self.colunas:
                col = self.colunas.index(nome) + 1
                for (cel,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
                    cel.number_format = "@"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    def gravar(self, caminho, resultados, planilha="", prefixo=None) -> Path:
        """Grava à parte e troca no fim. Se o arquivo estiver aberto no Excel, usa outro nome."""
        import openpyxl
        from openpyxl.styles import Font
        caminho = Path(caminho)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        self._aba(wb, "Resultado", resultados)
        if self.aba_extra:
            self._aba(wb, self.aba_extra[0], [r for r in resultados if self.aba_extra[1](r)])
        ws = wb.create_sheet("Resumo")
        ws.append(["Resumo"])
        ws["A1"].font = Font(bold=True, size=14)
        ws.append(["Planilha", planilha])
        ws.append(["Atualizado em", datetime.now().strftime("%d/%m/%Y %H:%M")])
        ws.append(["Registros no resultado", len(resultados)])
        ws.append(["", ""])
        c = self.contar(resultados)
        for k, (nome, _) in self.categorias.items():
            ws.append([nome, c.get(k, 0)])
        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 60

        prefixo = prefixo or self.prefixo
        temporario = caminho.with_name(f"~{prefixo}_gravando.xlsx")
        wb.save(temporario)
        try:
            os.replace(temporario, caminho)
        except PermissionError:
            caminho = caminho.with_name(time.strftime(f"{prefixo}_%Y%m%d_%H%M%S.xlsx"))
            os.replace(temporario, caminho)
        return caminho

    def planilha_do_log(self, caminho) -> str:
        """Nome da planilha de origem anotado na aba Resumo ('' se não houver)."""
        import openpyxl
        try:
            wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        except Exception:  # noqa: BLE001
            return ""
        try:
            if "Resumo" not in wb.sheetnames:
                return ""
            for v in wb["Resumo"].iter_rows(min_row=1, max_row=6, values_only=True):
                if v and str(v[0] or "").strip() == "Planilha":
                    return str(v[1] or "").strip()
            return ""
        finally:
            wb.close()

    def ler(self, caminho) -> list[dict]:
        """Linhas da primeira aba de um log deste modelo. [] se não for um."""
        import openpyxl
        try:
            wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        except Exception:  # noqa: BLE001
            return []
        try:
            linhas = wb.worksheets[0].iter_rows(values_only=True)
            cab = [str(c or "").strip() for c in next(linhas, [])]
            if not set(self.colunas) <= set(cab):
                return []
            out = []
            for v in linhas:
                d = {}
                for nome, val in zip(cab, v):
                    if nome in self.colunas:
                        if isinstance(val, float) and val.is_integer():
                            val = int(val)
                        d[nome] = "" if val is None else str(val)
                if d.get("Linha"):
                    out.append(d)
            return out
        finally:
            wb.close()


# ---------------------------------------------------------------------------
# Consulta de situação cadastral
# ---------------------------------------------------------------------------
def _categoria_consulta(r) -> str:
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


CONSULTA = Modelo(
    nome_arquivo="Log_Final.xlsx",
    colunas=["Linha", "CPF/CNPJ", "Tipo", "Origem", "Situação Cadastral", "Baixada?", "Acessou?", "Status"],
    larguras=[8, 20, 7, 18, 20, 20, 10, 70],
    chave="CPF/CNPJ",
    categoria=_categoria_consulta,
    categorias={
        "baixada": ("Baixadas (não acessadas)", "vermelho"),
        "suspensa": ("Suspensas (não acessadas)", "amarelo"),
        "nao_acessado": ("Outras não acessadas", ""),
        "acessado": ("Cadastros acessados", "verde"),
        "nao_encontrado": ("Não encontrados", "azul"),
        "invalido": ("CPF/CNPJ inválidos", "cinza"),
        "erro": ("Com erro", "erro"),
    },
    aba_extra=("Baixadas e Suspensas",
               lambda r: (r.get("Situação Cadastral") or "").lower().startswith(("baixad", "suspens"))),
    texto_coluna=["CPF/CNPJ"],
)

# Compatibilidade com quem importava as funções soltas
NOME = CONSULTA.nome_arquivo
COLUNAS = CONSULTA.colunas
categoria = CONSULTA.categoria
contar = CONSULTA.contar


def gravar(caminho, resultados, planilha=""):
    return CONSULTA.gravar(caminho, resultados, planilha)


def ler(caminho):
    return CONSULTA.ler(caminho)
