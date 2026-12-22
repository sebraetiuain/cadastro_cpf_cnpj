"""Processamento da planilha, sem interface: pesquisa, salva a cada registro e continua de onde parou."""
from __future__ import annotations

import glob
import os
import threading
import time
from pathlib import Path

from . import chrome, relatorio
from .documentos import ler_planilha
from .foco import Foco, PrecisaLogin


class Avisos:
    """O que a execução precisa da tela. A interface troca estas funções."""

    def log(self, texto: str, tipo: str = "") -> None:
        print(texto)

    def progresso(self, feitos: int, total: int, contagem: dict, restante: float | None) -> None:
        pass

    def perguntar(self, titulo: str, texto: str) -> bool:
        return True


class Execucao:

    def __init__(self, planilha, cfg: dict, avisos: Avisos | None = None):
        self.planilha = Path(planilha)
        self.cfg = cfg
        self.av = avisos or Avisos()
        self.parar = threading.Event()
        self.caminho_log = self.planilha.with_name(relatorio.NOME)
        self.resumo: dict = {}

    # ------------------------------------------------------------------
    def _feito(self, r) -> bool:
        """Erros (e, se marcado, os não encontrados) são refeitos ao continuar."""
        if not r:
            return False
        st = r["Status"]
        if st.startswith(("Erro", "Não processado")):
            return False
        if self.cfg.get("refazer_nao_encontrados") and st.startswith("Não encontrado"):
            return False
        return True

    def _melhor_anterior(self, docs):
        """(resultados já salvos por documento, arquivo) do log desta planilha que tem mais registros feitos."""
        vazio = [None] * len(docs)
        melhor, arquivo = vazio, None
        lugares = {d.chave: i for i, d in enumerate(docs)}
        pasta = glob.escape(str(self.planilha.parent))
        for arq in sorted(glob.glob(os.path.join(pasta, "Log_Final*.xlsx")), key=os.path.getmtime, reverse=True):
            achados = list(vazio)
            for r in relatorio.ler(arq):
                i = lugares.get((r["Linha"].removesuffix(".0"), r["CPF/CNPJ"]))
                if i is not None:
                    r["Linha"] = int(float(r["Linha"]))
                    achados[i] = r
            if sum(map(self._feito, achados)) > sum(map(self._feito, melhor)):
                melhor, arquivo = achados, Path(arq)
        return melhor, arquivo

    def previa(self):
        """Para a tela: (info da planilha, quantos já feitos, total)."""
        docs, info = ler_planilha(self.planilha, self.cfg.get("pesquisar", "ambos"))
        melhor, _ = self._melhor_anterior(docs)
        return info, sum(map(self._feito, melhor)), len(docs)

    def _recuperar(self, docs):
        vazio = [None] * len(docs)
        melhor, arquivo = self._melhor_anterior(docs)
        feitos = sum(map(self._feito, melhor))
        if not feitos:
            continuar = False
        elif feitos == len(docs):
            continuar = not self.av.perguntar(
                "Planilha já concluída",
                f"Todos os {feitos} registros já estão em {arquivo.name}.\n\nQuer pesquisar tudo de novo?")
        else:
            continuar = self.av.perguntar(
                "Continuar de onde parou?",
                f"{feitos} de {len(docs)} registros já estão em {arquivo.name}.\n\n"
                "Sim: continua do que falta.\nNão: começa do zero (o arquivo anterior é guardado).")
        if continuar:
            self.caminho_log = arquivo
            self.av.log(f"Continuando: {feitos} já feitos, faltam {len(docs) - feitos}.", "info")
            return melhor
        if self.caminho_log.exists():
            guardado = self.caminho_log.with_name(time.strftime("Log_Anterior_%Y%m%d_%H%M%S.xlsx"))
            try:
                os.replace(self.caminho_log, guardado)
                self.av.log(f"Resultado anterior guardado em {guardado.name}", "info")
            except OSError:
                self.caminho_log = self.caminho_log.with_name(time.strftime("Log_Final_%Y%m%d_%H%M%S.xlsx"))
        return vazio

    # ------------------------------------------------------------------
    def _consultar(self, foco, tipo, numero):
        for _ in range(3):
            try:
                return foco.consultar(tipo, numero)
            except PrecisaLogin:
                if self.parar.is_set() or not foco.esperar_login():
                    break
        raise RuntimeError("o login no Salesforce não foi feito")

    def rodar(self) -> dict:
        """Roda tudo. Devolve o resumo (também guardado em self.resumo)."""
        av, cfg = self.av, self.cfg
        docs, info = ler_planilha(self.planilha, cfg.get("pesquisar", "ambos"))
        if not docs:
            raise RuntimeError("Nenhum CPF/CNPJ encontrado na planilha.")
        if info["linhas_vazias"]:
            av.log(f"{info['linhas_vazias']} linha(s) sem CPF/CNPJ foram ignoradas.", "aviso")
        total = len(docs)
        av.log(f"Planilha: {self.planilha.name} — {total} CPF/CNPJ ({info['cpfs']} CPF, {info['cnpjs']} CNPJ, "
               f"{info['invalidos']} inválidos)", "info")

        prontos = self._recuperar(docs)

        if not chrome.aberto():
            av.log("Abrindo o Chrome do bot...", "info")
            if not chrome.abrir():
                raise RuntimeError("O Chrome não abriu. Clique em 'Abrir Chrome' e tente de novo.")

        def log_foco(t):
            if "✖" in t:
                tipo = "erro"
            elif any(x in t for x in ("🔑", "[AVISO]", "[OK]", "Foto da tela", "Recomeçando")):
                tipo = "aviso"
            else:
                tipo = "passo"
            av.log(t, tipo)

        foco = Foco(porta=chrome.PORTA, log=log_foco,
                    pasta_erros=str(self.planilha.parent / "erros_consulta"), parar=self.parar,
                    nao_acessar=cfg.get("nao_acessar", ["Baixada", "Suspensa"]),
                    fator_tempo=2.0 if cfg.get("rede_lenta") else 1.0, fechar_abas=cfg.get("fechar_abas", True))
        motivo = ""
        feitos_agora, inicio = 0, time.time()
        try:
            foco.conectar()
            falhas: list[str] = []

            def aviso_progresso():
                ok = [r for r in prontos if r]
                faltam = total - sum(map(self._feito, prontos))
                ritmo = (time.time() - inicio) / feitos_agora if feitos_agora else None
                av.progresso(total - faltam, total, relatorio.contar(ok), ritmo * faltam if ritmo else None)

            aviso_progresso()
            for i, d in enumerate(docs):
                if self._feito(prontos[i]):
                    continue
                if self.parar.is_set():
                    break
                av.log(f"Registro {i + 1} de {total} — linha {d.linha}: {d.tipo or 'inválido'} {d.numero or d.original}", "titulo")
                if d.tipo:
                    try:
                        r = self._consultar(foco, d.tipo, d.numero)
                    except Exception as e:  # noqa: BLE001
                        if self.parar.is_set():
                            break
                        motivo = (str(e).splitlines() or ["erro"])[0]
                        av.log(f"A execução foi interrompida: {motivo}", "erro")
                        break
                else:
                    r = foco.montar_resultado("CPF/CNPJ inválido - não pesquisado")
                falhou = r.pop("_falhou")
                prontos[i] = {"Linha": d.linha, "CPF/CNPJ": d.numero if d.tipo else d.original, "Tipo": d.tipo, **r}
                feitos_agora += 1
                cat = relatorio.categoria(prontos[i])
                av.log(f"→ {r['Situação Cadastral'] or '-'} | Acessou? {r['Acessou?']} | {r['Status']}",
                       {"erro": "erro", "baixada": "baixada", "suspensa": "suspensa", "acessado": "ok"}.get(cat, ""))
                try:
                    self.caminho_log = relatorio.gravar(self.caminho_log, [x for x in prontos if x], self.planilha.name)
                except Exception as e:  # noqa: BLE001
                    av.log(f"O resultado parcial não foi salvo: {e}", "aviso")
                aviso_progresso()

                if falhou:
                    falhas = falhas + [falhou] if falhou in falhas else [falhou]
                elif d.tipo:
                    falhas = []
                if len(falhas) >= int(cfg.get("falhas_seguidas", 3)):
                    motivo = f"falha ao {falhou} em {len(falhas)} registros seguidos"
                    av.log(f"Parado: {motivo}", "erro")
                    break
            if not motivo:
                try:
                    foco.voltar_para_pesquisa()
                except Exception:  # noqa: BLE001
                    pass
        finally:
            foco.desconectar()

        resultados = [r for r in prontos if r]
        faltam = total - sum(map(self._feito, prontos))
        if self.parar.is_set() and faltam and not motivo:
            motivo = "você clicou em Parar"
        if resultados:
            self.caminho_log = relatorio.gravar(self.caminho_log, resultados, self.planilha.name)
        self.resumo = {"total": total, "feitos": total - faltam, "faltam": faltam, "motivo": motivo,
                       "contagem": relatorio.contar(resultados), "arquivo": str(self.caminho_log) if resultados else ""}
        return self.resumo
