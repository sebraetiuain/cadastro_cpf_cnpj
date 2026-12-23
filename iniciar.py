"""Abre a Consulta CPF/CNPJ. Antes, atualiza sozinho pelo GitHub (se houver versão nova)."""
import os
import socket
import sys
import traceback
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
os.chdir(RAIZ)
PORTA_UNICA = 47671          # impede duas janelas do programa ao mesmo tempo


def mensagem(titulo: str, texto: str) -> None:
    import tkinter
    from tkinter import messagebox
    r = tkinter.Tk()
    r.withdraw()
    messagebox.showinfo(titulo, texto, parent=r)
    r.destroy()


def ja_aberto():
    """Devolve a trava (manter viva) ou None se já houver outro robô aberto."""
    s = socket.socket()
    if sys.platform == "win32":
        s.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
    else:
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    for _ in range(20 if "--sem-atualizar" in sys.argv else 1):     # no reinício, espera a janela antiga fechar
        try:
            s.bind(("127.0.0.1", PORTA_UNICA))
            s.listen(1)
            return s
        except OSError:
            import time
            time.sleep(0.3)
    return None


def atualizar() -> bool:
    """True se instalou uma versão nova (precisa abrir de novo)."""
    from consulta import atualizador as A, config
    if "--sem-atualizar" in sys.argv or not config.ler()["atualizar_sozinho"] or (RAIZ / ".git").exists():
        return False
    import queue
    import threading
    import tkinter as tk
    fila: queue.Queue = queue.Queue()

    def tarefa():
        try:
            v = A.procurar()
            if v and v.nome != config.ler()["pular_versao"]:
                fila.put(("texto", f"Instalando a versão {v.nome}…"))
                A.instalar(v)
                fila.put(("fim", True))
                return
        except Exception as e:  # noqa: BLE001 - sem internet ou GitHub fora: abre a versão instalada
            A.registrar_erro(f"ao abrir: {type(e).__name__}: {e}")
        fila.put(("fim", False))

    janela = tk.Tk()
    janela.title("Consulta CPF/CNPJ")
    janela.resizable(False, False)
    larg, alt = 380, 110
    janela.geometry(f"{larg}x{alt}+{(janela.winfo_screenwidth() - larg) // 2}+{(janela.winfo_screenheight() - alt) // 2}")
    aviso = tk.Label(janela, text="Procurando atualização…", font=("Segoe UI", 12))
    aviso.pack(expand=True)
    saida = {"novo": False}

    def olhar():
        while not fila.empty():
            tipo, valor = fila.get()
            if tipo == "texto":
                aviso.config(text=valor)
            else:
                saida["novo"] = valor
                janela.destroy()
                return
        janela.after(80, olhar)
    threading.Thread(target=tarefa, daemon=True).start()
    janela.after(80, olhar)
    janela.protocol("WM_DELETE_WINDOW", lambda: None)
    janela.mainloop()
    return saida["novo"]


def main() -> None:
    trava = ja_aberto()
    if not trava:
        mensagem("Consulta CPF/CNPJ", "O programa já está aberto. Procure a janela dele na barra de tarefas.")
        return
    from consulta import atualizador as A
    voltou = A.voltar_se_nao_abriu()
    if not voltou and atualizar():
        trava.close()
        A.reiniciar()
        return
    try:
        A.instalar_bibliotecas()
    except A.ErroAtualizacao as e:
        A.registrar_erro(f"bibliotecas: {e}")
        mensagem("Consulta CPF/CNPJ", str(e))
        return
    from consulta.interface.app import App
    app = App()
    A.confirmar_abertura()
    if voltou:
        from consulta import config
        config.gravar(pular_versao=voltou[0])
        app.after(600, lambda: app.avisar(f"A versão {voltou[0]} não abriu neste computador, então voltei para a {voltou[1]}. "
                                          "A próxima versão publicada será instalada normalmente."))
    app.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:  # noqa: BLE001 - sem console, o erro precisa aparecer em algum lugar
        from consulta import pasta_dados
        erro = traceback.format_exc()
        (pasta_dados() / "erro_ao_abrir.txt").write_text(erro, encoding="utf-8")
        mensagem("Consulta CPF/CNPJ", "O programa não conseguiu abrir.\n\n" + erro.strip().splitlines()[-1] +
                 f"\n\nDetalhes em: {pasta_dados() / 'erro_ao_abrir.txt'}")
        sys.exit(1)
