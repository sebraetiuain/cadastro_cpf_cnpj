"""Consulta de CPF/CNPJ no Salesforce (FOCO)."""
import os
from pathlib import Path

__version__ = "1.5.1"
NOME_APP = "Consulta CPF/CNPJ - FOCO"
RAIZ = Path(__file__).resolve().parent.parent


def pasta_dados() -> Path:
    """Configuração, registros e cópias de versões. A atualização nunca mexe aqui."""
    base = os.environ.get("CONSULTA_DADOS") or os.path.join(
        os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config"), "ConsultaCPFCNPJ")
    p = Path(base)
    p.mkdir(parents=True, exist_ok=True)
    return p
