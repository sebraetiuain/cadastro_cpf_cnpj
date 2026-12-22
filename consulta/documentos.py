"""CPF/CNPJ: validação e leitura da planilha de entrada (.xlsx, .xlsm ou .csv)."""
import csv
import re
from dataclasses import dataclass
from pathlib import Path

COLUNAS_CPF = {"CPF"}
COLUNAS_CNPJ = {"CNPJ"}
COLUNAS_MISTAS = {"CPFCNPJ", "CNPJCPF", "CPFOUCNPJ", "CNPJOUCPF", "DOCUMENTO"}


class ErroPlanilha(Exception):
    """Mensagem pronta para o usuário."""


@dataclass
class Documento:
    linha: int          # linha no Excel
    original: str       # como estava na planilha
    tipo: str           # CPF, CNPJ ou "" (inválido)
    numero: str         # só dígitos, com os zeros completados

    @property
    def chave(self):
        """Liga o documento ao resultado salvo no log."""
        return (str(self.linha), self.numero if self.tipo else self.original)


def cpf_valido(cpf):
    if not re.fullmatch(r"[0-9]{11}", cpf) or len(set(cpf)) == 1:
        return False
    for tam in (9, 10):
        soma = sum(int(cpf[i]) * (tam + 1 - i) for i in range(tam))
        if int(cpf[tam]) != (soma * 10) % 11 % 10:
            return False
    return True


def cnpj_valido(cnpj):
    """Aceita também o CNPJ alfanumérico (letras nas 12 primeiras posições)."""
    if not re.fullmatch(r"[0-9A-Z]{12}[0-9]{2}", cnpj) or len(set(cnpj)) == 1:
        return False
    pesos = [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    for tam in (12, 13):
        soma = sum((ord(c) - 48) * p for c, p in zip(cnpj[:tam], pesos[13 - tam:]))
        resto = soma % 11
        if int(cnpj[tam]) != (0 if resto < 2 else 11 - resto):
            return False
    return True


def texto_celula(valor):
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    texto = str(valor).strip()
    if re.fullmatch(r"[0-9]+\.0", texto):      # número lido como decimal
        texto = texto[:-2]
    return texto


def tratar_documento(valor, preferencia=""):
    """Devolve (tipo, número). Recoloca os zeros que o Excel remove. Tipo vazio = inválido."""
    limpo = re.sub(r"[^0-9A-Z]", "", texto_celula(valor).upper())
    if not limpo:
        return "", ""
    ordem = ["CNPJ", "CPF"] if preferencia == "CNPJ" else ["CPF", "CNPJ"]
    for tipo in ordem:
        if tipo == "CPF" and cpf_valido(limpo.zfill(11)):
            return "CPF", limpo.zfill(11)
        if tipo == "CNPJ" and cnpj_valido(limpo.zfill(14)):
            return "CNPJ", limpo.zfill(14)
    return "", limpo


def mapear_colunas(cabecalho):
    """[(índice, nome, preferência)] das colunas de CPF/CNPJ: CPF antes de CNPJ."""
    mapa = []
    for i, coluna in enumerate(cabecalho):
        nome = re.sub(r"[^A-Z]", "", texto_celula(coluna).upper())
        if nome in COLUNAS_CPF:
            mapa.append((i, coluna, "CPF"))
        elif nome in COLUNAS_CNPJ:
            mapa.append((i, coluna, "CNPJ"))
        elif nome in COLUNAS_MISTAS:
            mapa.append((i, coluna, ""))
    return sorted(mapa, key=lambda c: c[2] == "CNPJ")


def _linhas(caminho: Path):
    if caminho.suffix.lower() == ".csv":
        bruto = caminho.read_bytes()
        for cod in ("utf-8-sig", "cp1252"):
            try:
                texto = bruto.decode(cod)
                break
            except UnicodeDecodeError:
                continue
        sep = ";" if texto.split("\n", 1)[0].count(";") >= texto.split("\n", 1)[0].count(",") else ","
        yield from csv.reader(texto.splitlines(), delimiter=sep)
        return
    import openpyxl
    try:
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    except PermissionError as e:
        raise ErroPlanilha("A planilha está aberta em outro programa ou sem permissão de leitura.") from e
    except Exception as e:  # noqa: BLE001
        raise ErroPlanilha(f"Não consegui abrir a planilha ({type(e).__name__}). Ela precisa ser .xlsx, .xlsm ou .csv.") from e
    try:
        yield from wb.worksheets[0].iter_rows(values_only=True)
    finally:
        wb.close()


def ler_planilha(caminho, pesquisar="ambos"):
    """
    Devolve (documentos, info). pesquisar: ambos | cpf | cnpj.
    info tem colunas, linhas, linhas_vazias, cpfs, cnpjs, invalidos.
    """
    caminho = Path(caminho)
    linhas = _linhas(caminho)
    cabecalho = next(linhas, None) or []
    colunas = mapear_colunas(cabecalho)
    if not colunas:
        raise ErroPlanilha("A planilha precisa ter uma coluna CPF, CNPJ ou CPF/CNPJ na primeira linha.")

    docs, vazias, total = [], 0, 0
    for n, valores in enumerate(linhas, start=2):
        valores = list(valores or [])
        if not any(texto_celula(v) for v in valores):
            continue                                  # linha totalmente em branco
        total += 1
        achou = False
        for i, _, pref in colunas:
            original = texto_celula(valores[i] if i < len(valores) else None)
            if not original:
                continue
            achou = True
            tipo, numero = tratar_documento(original, pref)
            alvo = tipo or pref
            if pesquisar != "ambos" and alvo and alvo.lower() != pesquisar:
                continue
            docs.append(Documento(n, original, tipo, numero))
        vazias += not achou

    info = {
        "colunas": [str(c[1]) for c in colunas],
        "linhas": total,
        "linhas_vazias": vazias,
        "cpfs": sum(d.tipo == "CPF" for d in docs),
        "cnpjs": sum(d.tipo == "CNPJ" for d in docs),
        "invalidos": sum(not d.tipo for d in docs),
    }
    return docs, info
