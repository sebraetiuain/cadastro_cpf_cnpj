"""Gera MANIFESTO.txt (sha256 + caminho de cada arquivo do programa). Rode antes de cada commit de versão:

    git add -A && python ferramentas/gerar_manifesto.py && git add MANIFESTO.txt

O atualizador baixa a lista por ele, sem usar a API do GitHub (que tem limite por endereço de internet),
e confere cada arquivo baixado.
"""
import hashlib
import subprocess
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
from consulta.atualizador import _do_programa  # noqa: E402

nomes = subprocess.run(["git", "ls-files"], cwd=RAIZ, capture_output=True, text=True, check=True).stdout.split("\n")
linhas = ["# Gerado por ferramentas/gerar_manifesto.py. Não edite à mão."]
for n in sorted(x for x in nomes if x and _do_programa(x) and x != "MANIFESTO.txt"):
    # Conteúdo como está no git (é o que o GitHub entrega), não como está na pasta
    dados = subprocess.run(["git", "show", f":{n}"], cwd=RAIZ, capture_output=True, check=True).stdout
    linhas.append(f"{hashlib.sha256(dados).hexdigest()}  {n}")
(RAIZ / "MANIFESTO.txt").write_text("\n".join(linhas) + "\n", encoding="utf-8")
print(f"{len(linhas) - 1} arquivos no MANIFESTO.txt")
