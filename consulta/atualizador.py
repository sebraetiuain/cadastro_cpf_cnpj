"""Atualização do programa pelo GitHub, com cópia de segurança e volta para versões anteriores.

Ao abrir (ou no botão Atualizar), o programa compara a versão instalada com a da 'main' no GitHub.
Para publicar: suba __version__ em consulta/__init__.py, anote em NOVIDADES.md e faça o push na main.
Configuração, planilhas, resultados e o Python portátil (runtime/) nunca são tocados.
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from . import RAIZ, __version__, pasta_dados

REPOSITORIO = "sebraetiuain/cadastro_cpf_cnpj"
RAMO = "main"
URL_VERSAO = f"https://raw.githubusercontent.com/{REPOSITORIO}/{RAMO}/consulta/__init__.py"
RAW = f"https://raw.githubusercontent.com/{REPOSITORIO}"
API = f"https://api.github.com/repos/{REPOSITORIO}"
MAX_DOWNLOAD = 40 * 1024 * 1024
MAX_BACKUPS = 10
IGNORAR = ("_backups/", "runtime/", "pacote_python/", ".git/", ".github/", "testes/", "erros_consulta/")
OBRIGATORIOS = ("iniciar.py", "consulta/__init__.py", "consulta/foco.py", "consulta/interface/app.py", "requirements.txt")
_RE_VERSAO = re.compile(r'__version__\s*=\s*["\'](\d+\.\d+\.\d+)["\']')


class ErroAtualizacao(Exception):
    """Mensagem pronta para o usuário."""


@dataclass
class Versao:
    nome: str
    url: str                          # ramo ou tag no GitHub ("" = cópia local)
    notas: str = ""
    arquivo: Path | None = None       # cópia de segurança deste computador

    @property
    def numero(self):
        return tupla(self.nome)


def tupla(v: str) -> tuple:
    n = [int(x) for x in re.findall(r"\d+", v or "")[:3]]
    return tuple(n + [0] * (3 - len(n)))


def versao_local() -> str:
    try:
        m = _RE_VERSAO.search((RAIZ / "consulta" / "__init__.py").read_text(encoding="utf-8"))
        return m.group(1) if m else __version__
    except OSError:
        return __version__


def _baixar(url: str, prazo: float, limite: int = 2_000_000) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": f"ConsultaCPFCNPJ/{__version__}", "Cache-Control": "no-cache"})
    try:
        with urllib.request.urlopen(req, timeout=prazo) as r:
            d = r.read(limite + 1)
    except urllib.error.HTTPError as e:
        if e.code in (403, 429):
            raise ErroAtualizacao("O GitHub recusou o acesso agora (limite de consultas ou bloqueio da rede). Tente mais tarde.") from e
        if e.code == 404:
            raise ErroAtualizacao("O projeto não foi encontrado no GitHub. O repositório precisa estar público.") from e
        raise ErroAtualizacao(f"O GitHub respondeu com erro {e.code}.") from e
    except OSError as e:
        raise ErroAtualizacao("Sem conexão com o GitHub. Verifique a internet ou o proxy da rede.") from e
    if len(d) > limite:
        raise ErroAtualizacao("O pacote da atualização é maior que o esperado. Nada foi alterado.")
    return d


# ---------------------------------------------------------------------------
# Consultar
# ---------------------------------------------------------------------------
def procurar(prazo: float = 6) -> Versao | None:
    """Versão mais nova que a instalada, ou None."""
    m = _RE_VERSAO.search(_baixar(URL_VERSAO, prazo).decode("utf-8", "replace"))
    if not m:
        raise ErroAtualizacao("Não consegui ler a versão publicada no GitHub.")
    return Versao(m.group(1), RAMO) if tupla(m.group(1)) > tupla(versao_local()) else None


def versoes_publicadas() -> list[Versao]:
    """Versões marcadas no GitHub (tags v1.2.3), da mais nova para a mais antiga."""
    tags = json.loads(_baixar(f"{API}/tags?per_page=50", 12))
    vs = [Versao(t["name"].lstrip("v"), t["name"])
          for t in tags if re.fullmatch(r"v?\d+\.\d+\.\d+", t.get("name", ""))]
    return sorted(vs, key=lambda v: v.numero, reverse=True)


def novidades() -> str:
    try:
        t = (RAIZ / "NOVIDADES.md").read_text(encoding="utf-8")
    except OSError:
        return ""
    return t.strip()


# ---------------------------------------------------------------------------
# Cópias de segurança
# ---------------------------------------------------------------------------
def _pasta_backups() -> Path:
    p = pasta_dados() / "versoes_anteriores"
    p.mkdir(exist_ok=True)
    return p


def _do_programa(rel: str) -> bool:
    return not rel.startswith(IGNORAR) and "__pycache__" not in rel and not rel.endswith((".pyc", ".lnk", ".novo"))


def criar_backup() -> Path:
    destino = _pasta_backups() / f"v{versao_local()}_{datetime.now():%Y%m%d_%H%M%S_%f}.zip"
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for rel in sorted(_arquivos_instalados()):
            z.write(RAIZ / rel, rel)
    for velho in sorted(_pasta_backups().glob("v*.zip"), key=lambda p: p.stat().st_mtime)[:-MAX_BACKUPS]:
        velho.unlink(missing_ok=True)
    return destino


def _arquivos_instalados() -> list[str]:
    """Só os arquivos do programa; nada que o usuário tenha deixado na pasta."""
    out = [p.name for p in RAIZ.iterdir() if p.is_file() and p.suffix in (".py", ".md", ".txt", ".bat", ".vbs", ".ico")]
    for pasta in ("consulta", "ferramentas"):
        out += [p.relative_to(RAIZ).as_posix() for p in (RAIZ / pasta).rglob("*") if p.is_file()]
    return [r for r in out if _do_programa(r)]


def backups() -> list[Versao]:
    out = []
    for p in sorted(_pasta_backups().glob("v*.zip"), key=lambda p: p.stat().st_mtime, reverse=True):
        v, _, quando = p.stem[1:].partition("_")
        try:
            q = datetime.strptime(quando, "%Y%m%d_%H%M%S_%f").strftime("%d/%m/%Y %H:%M")
        except ValueError:
            q = ""
        out.append(Versao(v, "", f"guardada em {q}", p))
    return out


# ---------------------------------------------------------------------------
# Instalar
# ---------------------------------------------------------------------------
def _abrir_pacote(dados: bytes, tirar_raiz: bool) -> dict[str, bytes]:
    out: dict[str, bytes] = {}
    try:
        with zipfile.ZipFile(io.BytesIO(dados)) as z:
            for i in z.infolist():
                nome = i.filename.replace("\\", "/")
                if tirar_raiz:
                    nome = nome.partition("/")[2]
                if i.is_dir() or not nome or not _do_programa(nome):
                    continue
                if RAIZ.resolve() not in (RAIZ / nome).resolve().parents:
                    raise ErroAtualizacao("O pacote tem um caminho inválido. Nada foi alterado.")
                out[nome] = z.read(i)
    except zipfile.BadZipFile as e:
        raise ErroAtualizacao("O pacote baixado está corrompido. Nada foi alterado.") from e
    falta = [f for f in OBRIGATORIOS if f not in out]
    if falta:
        raise ErroAtualizacao(f"O pacote está incompleto (falta {falta[0]}). Nada foi alterado.")
    return out


def _baixar_do_github(ref: str) -> dict[str, bytes]:
    """Só os arquivos do programa (sem o pacote do Python, que é grande e não muda a cada versão)."""
    arvore = json.loads(_baixar(f"{API}/git/trees/{ref}?recursive=1", 15, 5_000_000))
    nomes = [i["path"] for i in arvore.get("tree", []) if i.get("type") == "blob" and _do_programa(i["path"])]
    out: dict[str, bytes] = {}
    total = 0
    for nome in nomes:
        if RAIZ.resolve() not in (RAIZ / nome).resolve().parents:
            raise ErroAtualizacao("O pacote tem um caminho inválido. Nada foi alterado.")
        out[nome] = _baixar(f"{RAW}/{ref}/{urllib.request.quote(nome)}", 30, 10_000_000)
        total += len(out[nome])
        if total > MAX_DOWNLOAD:
            raise ErroAtualizacao("A atualização é maior que o esperado. Nada foi alterado.")
    falta = [f for f in OBRIGATORIOS if f not in out]
    if falta:
        raise ErroAtualizacao(f"A versão publicada está incompleta (falta {falta[0]}). Nada foi alterado.")
    return out


def _gravar(arquivos: dict[str, bytes]) -> None:
    for rel, conteudo in arquivos.items():
        destino = RAIZ / rel
        destino.parent.mkdir(parents=True, exist_ok=True)
        tmp = destino.with_name(destino.name + ".novo")
        tmp.write_bytes(conteudo)
        os.replace(tmp, destino)
    for c in (RAIZ / "consulta").rglob("__pycache__"):
        shutil.rmtree(c, ignore_errors=True)


def instalar(v: Versao) -> str:
    """Instala a versão (do GitHub ou de uma cópia deste computador). Devolve a versão que ficou."""
    if not os.access(RAIZ, os.W_OK):
        raise ErroAtualizacao("Sem permissão para gravar na pasta do programa. Mova a pasta para Documentos.")
    if v.arquivo:
        arquivos = _abrir_pacote(v.arquivo.read_bytes(), False)
    else:
        arquivos = _baixar_do_github(v.url)
    anterior = criar_backup()
    try:
        _gravar(arquivos)
        nova = versao_local()
        _marcar_teste(nova, anterior)
        return nova
    except OSError as e:
        with zipfile.ZipFile(anterior) as z:
            _gravar({i.filename: z.read(i) for i in z.infolist()})
        raise ErroAtualizacao(f"Não consegui gravar os arquivos ({e}). A versão anterior foi mantida.") from e


# ---------------------------------------------------------------------------
# Proteção: se a versão nova não conseguir abrir, a anterior volta sozinha
# ---------------------------------------------------------------------------
def _arq_teste() -> Path:
    return pasta_dados() / "versao_em_teste.json"


def _marcar_teste(nova: str, anterior: Path) -> None:
    _arq_teste().write_text(json.dumps({"versao": nova, "anterior": str(anterior), "tentativas": 0}), encoding="utf-8")


def confirmar_abertura() -> None:
    """Chamado quando a janela abriu: a versão instalada funciona."""
    _arq_teste().unlink(missing_ok=True)


def voltar_se_nao_abriu() -> tuple[str, str] | None:
    """Chamado antes de abrir. Devolve (versão com defeito, versão restaurada), ou None."""
    try:
        d = json.loads(_arq_teste().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if d["tentativas"] < 1:
        _arq_teste().write_text(json.dumps({**d, "tentativas": 1}), encoding="utf-8")
        return None
    _arq_teste().unlink(missing_ok=True)
    try:
        with zipfile.ZipFile(d["anterior"]) as z:
            _gravar({i.filename: z.read(i) for i in z.infolist()})
    except (OSError, zipfile.BadZipFile):
        return None
    return d["versao"], versao_local()


# ---------------------------------------------------------------------------
# Bibliotecas e reinício
# ---------------------------------------------------------------------------
def instalar_bibliotecas() -> None:
    """Se a versão nova pede outras bibliotecas, instala no Python portátil da pasta (precisa de internet)."""
    req = RAIZ / "requirements.txt"
    rt = RAIZ / "runtime"
    marca = rt / "requisitos.sha"
    if not (rt / "python.exe").exists() or Path(sys.executable).resolve().parent != rt.resolve():
        return                                # ambiente de desenvolvimento
    h = hashlib.sha256(req.read_bytes()).hexdigest()
    if marca.exists() and marca.read_text().strip() == h:
        return
    r = subprocess.run([str(rt / "python.exe"), "-m", "pip", "install", "--disable-pip-version-check", "-q",
                        "-r", str(req)],
                       capture_output=True, text=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode:
        raise ErroAtualizacao("A versão nova precisa de bibliotecas que não consegui baixar. "
                              "Verifique a internet e abra de novo.\n\n" + (r.stderr or r.stdout)[-400:])
    marca.write_text(h)


def reiniciar() -> None:
    exe = Path(sys.executable)
    if exe.name.lower() == "python.exe" and (exe.parent / "pythonw.exe").exists():
        exe = exe.parent / "pythonw.exe"
    subprocess.Popen([str(exe), str(RAIZ / "iniciar.py"), "--sem-atualizar"], cwd=RAIZ)
