"""Consulta de CEP (ViaCEP e, se falhar, BrasilAPI), com memória durante a execução."""
from __future__ import annotations

import json
import urllib.request

import re


def digitos(texto) -> str:
    return re.sub(r"\D", "", str(texto or ""))

UFS = {"AC": "Acre", "AL": "Alagoas", "AP": "Amapá", "AM": "Amazonas", "BA": "Bahia", "CE": "Ceará",
       "DF": "Distrito Federal", "ES": "Espírito Santo", "GO": "Goiás", "MA": "Maranhão", "MT": "Mato Grosso",
       "MS": "Mato Grosso do Sul", "MG": "Minas Gerais", "PA": "Pará", "PB": "Paraíba", "PR": "Paraná",
       "PE": "Pernambuco", "PI": "Piauí", "RJ": "Rio de Janeiro", "RN": "Rio Grande do Norte",
       "RS": "Rio Grande do Sul", "RO": "Rondônia", "RR": "Roraima", "SC": "Santa Catarina", "SP": "São Paulo",
       "SE": "Sergipe", "TO": "Tocantins"}
_memoria: dict[str, dict] = {}


def consultar(cep: str) -> dict | None:
    cep = digitos(cep)
    if len(cep) != 8:
        return None
    if cep in _memoria:
        return _memoria[cep]
    for url in (f"https://viacep.com.br/ws/{cep}/json/", f"https://brasilapi.com.br/api/cep/v1/{cep}"):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "ConsultaCPFCNPJ"})
            with urllib.request.urlopen(req, timeout=8) as r:
                d = json.loads(r.read().decode("utf-8"))
        except (OSError, ValueError):
            continue
        cidade = (d.get("localidade") or d.get("city") or "").strip()
        if d.get("erro") or not cidade:
            continue
        uf = (d.get("uf") or d.get("state") or "").strip().upper()
        _memoria[cep] = {"Cidade": cidade, "Logradouro": (d.get("logradouro") or d.get("street") or "").strip(),
                         "Bairro": (d.get("bairro") or d.get("neighborhood") or "").strip(),
                         "UF": uf, "Estado": UFS.get(uf, uf)}
        return _memoria[cep]
    return None
