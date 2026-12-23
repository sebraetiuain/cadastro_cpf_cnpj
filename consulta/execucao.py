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
    """Consulta de situação cadastral. Outras automações herdam e trocam os ganchos marcados."""

    MODELO = relatorio.CONSULTA
    ROTULO = "Consulta"         # nome e cor da aba do Chrome desta automação
    COR = "#1a5fb4"

    def __init__(self, planilha, cfg: dict, avisos: Avisos | None = None, sufixo: str = ""):
        """sufixo: quando várias planilhas da mesma pasta rodam juntas, cada uma tem o seu resultado
        (Log_Final - <nome da planilha>.xlsx)."""
        self.planilha = Path(planilha)
        self.cfg = cfg
        self.av = avisos or Avisos()
        self.parar = threading.Event()
        self.sufixo = sufixo
        self.prefixo = self.MODELO.prefixo + (f" - {sufixo}" if sufixo else "")
        self.caminho_log = self.planilha.with_name(self.prefixo + ".xlsx")
        self.resumo: dict = {}

    # ---------------------------------------------------------------- ganchos
    def ler_documentos(self):
        """(documentos, info). Cada documento tem .linha e .chave = (linha, valor da coluna-chave)."""
        return ler_planilha(self.planilha, self.cfg.get("pesquisar", "ambos"))

    def descrever_planilha(self, info, total) -> str:
        return (f"Planilha: {self.planilha.name} — {total} CPF/CNPJ ({info['cpfs']} CPF, {info['cnpjs']} CNPJ, "
                f"{info['invalidos']} inválidos)")

    def titulo_registro(self, d) -> str:
        return f"linha {d.linha}: {d.tipo or 'inválido'} {d.numero or d.original}"

    def criar_foco(self, **kw):
        return Foco(**kw, nao_acessar=self.cfg.get("nao_acessar", ["Baixada", "Suspensa"]))

    def processar(self, foco, d) -> dict:
        """Resultado do documento (com '_falhou'). Pode lançar PrecisaLogin."""
        if not d.tipo:
            r = Foco.montar_resultado("CPF/CNPJ inválido - não pesquisado")
        else:
            r = foco.consultar(d.tipo, d.numero)
        return {"Linha": d.linha, "CPF/CNPJ": d.numero if d.tipo else d.original, "Tipo": d.tipo, **r}

    def linha_resultado(self, r) -> str:
        return f"→ {r['Situação Cadastral'] or '-'} | Acessou? {r['Acessou?']} | {r['Status']}"

    def precisa_navegador(self, d) -> bool:
        return bool(d.tipo)

    # ------------------------------------------------------------------
    def _feito(self, r) -> bool:
        """Ao continuar, refaz o que não terminou e, conforme as Opções, os erros e os não encontrados."""
        if not r:
            return False
        st = r["Status"]
        if st.startswith("Não processado"):
            return False
        if st.startswith("Erro"):
            return not self.cfg.get("refazer_erros", True)
        if self.cfg.get("refazer_nao_encontrados") and st.startswith("Não encontrado"):
            return False
        return True

    def _melhor_anterior(self, docs):
        """(resultados já salvos por documento, arquivo) do log desta planilha que tem mais registros feitos."""
        vazio = [None] * len(docs)
        melhor, arquivo = vazio, None
        lugares = {d.chave: i for i, d in enumerate(docs)}
        pasta = glob.escape(str(self.planilha.parent))
        base = self.MODELO.prefixo
        for arq in sorted(glob.glob(os.path.join(pasta, f"{glob.escape(base)}*.xlsx")), key=os.path.getmtime,
                          reverse=True):
            nome = Path(arq).stem
            if "(cópia para consulta)" in nome or nome.startswith("~"):
                continue
            resto = nome[len(self.prefixo):] if nome.startswith(self.prefixo) else None
            proprio = resto is not None and (bool(self.sufixo) or not resto.startswith(" - "))
            if not proprio and self.MODELO.planilha_do_log(arq) != self.planilha.name:
                # Resultado de outra planilha da mesma pasta. Se a aba Resumo diz que é desta planilha (por exemplo,
                # ela rodou sozinha antes e agora roda junto com outras), vale para continuar.
                continue
            achados = list(vazio)
            for r in self.MODELO.ler(arq):
                i = lugares.get((r["Linha"].removesuffix(".0"), r[self.MODELO.chave]))
                if i is not None:
                    r["Linha"] = int(float(r["Linha"]))
                    achados[i] = r
            if sum(map(self._feito, achados)) > sum(map(self._feito, melhor)):
                melhor, arquivo = achados, Path(arq)
        return melhor, arquivo

    def previa(self):
        """Para a tela: (info da planilha, quantos já feitos, total)."""
        docs, info = self.ler_documentos()
        melhor, _ = self._melhor_anterior(docs)
        return info, sum(map(self._feito, melhor)), len(docs)

    def _recuperar(self, docs):
        vazio = [None] * len(docs)
        melhor, arquivo = self._melhor_anterior(docs)
        feitos = sum(map(self._feito, melhor))
        erros = sum(1 for r in melhor if r and r["Status"].startswith("Erro"))
        sobre_erros = ""
        if erros:
            sobre_erros = (f"\n\n{erros} registro(s) com erro serão feitos de novo." if self.cfg.get("refazer_erros", True)
                           else f"\n\n{erros} registro(s) com erro ficam como estão (Opções: não refazer erros).")
        if not feitos:
            continuar = False
        elif feitos == len(docs):
            continuar = not self.av.perguntar(
                "Planilha já concluída",
                f"Todos os {feitos} registros já estão em {arquivo.name}.{sobre_erros}\n\n"
                "Quer pesquisar tudo de novo?")
        else:
            continuar = self.av.perguntar(
                "Continuar de onde parou?",
                f"{feitos} de {len(docs)} registros já estão em {arquivo.name}.{sobre_erros}\n\n"
                "Sim: continua do que falta.\nNão: começa do zero (o arquivo anterior é guardado).")
        if continuar:
            self.caminho_log = arquivo
            self.av.log(f"Continuando: {feitos} já feitos, faltam {len(docs) - feitos}.", "info")
            return melhor
        if self.caminho_log.exists():
            guardado = self.caminho_log.with_name(time.strftime(
                "Log_Anterior" + (f" - {self.sufixo}" if self.sufixo else "") + "_%Y%m%d_%H%M%S.xlsx"))
            try:
                os.replace(self.caminho_log, guardado)
                self.av.log(f"Resultado anterior guardado em {guardado.name}", "info")
            except OSError:
                self.caminho_log = self.caminho_log.with_name(time.strftime(f"{self.prefixo}_%Y%m%d_%H%M%S.xlsx"))
        return vazio

    # ------------------------------------------------------------------
    def _consultar(self, foco, d):
        for _ in range(3):
            try:
                return self.processar(foco, d)
            except PrecisaLogin:
                if self.parar.is_set() or not foco.esperar_login():
                    break
        raise RuntimeError("o login no Salesforce não foi feito")

    def rodar(self) -> dict:
        """Roda tudo. Devolve o resumo (também guardado em self.resumo)."""
        av, cfg = self.av, self.cfg
        docs, info = self.ler_documentos()
        if not docs:
            raise RuntimeError("Nenhum registro para processar na planilha.")
        if info["linhas_vazias"]:
            av.log(f"{info['linhas_vazias']} linha(s) sem CPF/CNPJ foram ignoradas.", "aviso")
        total = len(docs)
        av.log(self.descrever_planilha(info, total), "info")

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

        foco = self.criar_foco(porta=chrome.PORTA, log=log_foco,
                    pasta_erros=str(self.planilha.parent / "erros_consulta"), parar=self.parar,
                    rotulo=self.ROTULO, cor=self.COR,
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
                av.progresso(total - faltam, total, self.MODELO.contar(ok), ritmo * faltam if ritmo else None)

            aviso_progresso()
            for i, d in enumerate(docs):
                if self._feito(prontos[i]):
                    continue
                if self.parar.is_set():
                    break
                av.log(f"Registro {i + 1} de {total} — {self.titulo_registro(d)}", "titulo")
                try:
                    r = self._consultar(foco, d) if self.precisa_navegador(d) else self.processar(None, d)
                except Exception as e:  # noqa: BLE001
                    if self.parar.is_set():
                        break
                    motivo = (str(e).splitlines() or ["erro"])[0]
                    av.log(f"A execução foi interrompida: {motivo}", "erro")
                    break
                falhou = r.pop("_falhou", "")
                prontos[i] = r
                feitos_agora += 1
                cor = self.MODELO.categorias.get(self.MODELO.categoria(r), ("", ""))[1]
                av.log(self.linha_resultado(r),
                       {"erro": "erro", "vermelho": "baixada", "amarelo": "suspensa", "verde": "ok"}.get(cor, ""))
                try:
                    self.caminho_log = self.MODELO.gravar(self.caminho_log, [x for x in prontos if x], self.planilha.name,
                                                          self.prefixo)
                except Exception as e:  # noqa: BLE001
                    av.log(f"O resultado parcial não foi salvo: {e}", "aviso")
                aviso_progresso()

                if falhou:
                    falhas = falhas + [falhou] if falhou in falhas else [falhou]
                elif self.precisa_navegador(d):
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
            self.caminho_log = self.MODELO.gravar(self.caminho_log, resultados, self.planilha.name, self.prefixo)
        self.resumo = {"total": total, "feitos": total - faltam, "faltam": faltam, "motivo": motivo,
                       "contagem": self.MODELO.contar(resultados), "arquivo": str(self.caminho_log) if resultados else ""}
        return self.resumo
