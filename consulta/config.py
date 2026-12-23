"""Preferências do usuário (config.json na pasta de dados)."""
import json
import os

from . import pasta_dados

SITUACOES = ("Baixada", "Suspensa", "Inapta", "Nula", "Ativa")

PADROES = {
    "atualizar_sozinho": True,
    "pular_versao": "",
    "nao_acessar": ["Baixada", "Suspensa"],   # situações que só são anotadas
    "pesquisar": "ambos",                      # ambos | cpf | cnpj
    "refazer_erros": True,
    "refazer_nao_encontrados": False,
    "rede_lenta": False,
    "falhas_seguidas": 3,
    "max_abas": 3,
    "fechar_abas": True,
    "abrir_ao_terminar": True,
    "som_ao_terminar": True,
    "tema": "Claro",
    "ultima_planilha": "",
    "ultima_planilha_pcd": "",
    "pcd_remover_outros": True,
    "ultima_planilha_resp": "",
    "resp_autorizar_contato": True,
    "resp_tentativas": 2,
    "resp_espera": 15,
}


def ler() -> dict:
    try:
        d = json.loads((pasta_dados() / "config.json").read_text(encoding="utf-8"))
        return {**PADROES, **d} if isinstance(d, dict) else dict(PADROES)
    except (OSError, ValueError):
        return dict(PADROES)


def gravar(**mudancas) -> dict:
    d = {**ler(), **mudancas}
    arq = pasta_dados() / "config.json"
    tmp = arq.with_suffix(".novo")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, arq)
    return d
