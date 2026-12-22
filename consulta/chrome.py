"""Abre o Google Chrome do bot com a porta de depuração (o login fica salvo no perfil)."""
import os
import platform
import shutil
import socket
import subprocess
import time

PORTA = 9222
URL_FOCO = "https://sebraecrm.lightning.force.com/"


def perfil() -> str:
    # O mesmo das versões anteriores: o login já feito continua valendo
    if platform.system() == "Windows":
        return r"C:\ChromeDevSession"
    return os.path.expanduser("~/ChromeDevSession")


def executavel() -> str:
    if platform.system() == "Windows":
        for c in (r"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
                  r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe",
                  r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"):
            c = os.path.expandvars(c)
            if os.path.exists(c):
                return c
    else:
        for nome in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"):
            c = shutil.which(nome)
            if c:
                return c
    raise FileNotFoundError("O Google Chrome não foi encontrado neste computador.")


def aberto(porta=PORTA) -> bool:
    try:
        with socket.create_connection(("127.0.0.1", porta), timeout=0.3):
            return True
    except OSError:
        return False


def abrir(porta=PORTA, prazo=20) -> bool:
    """Abre o Chrome do bot (ou só confirma, se já estiver aberto)."""
    if aberto(porta):
        return True
    os.makedirs(perfil(), exist_ok=True)
    subprocess.Popen([executavel(), f"--remote-debugging-port={porta}", f"--user-data-dir={perfil()}",
                      "--no-first-run", "--no-default-browser-check", URL_FOCO])
    fim = time.time() + prazo
    while time.time() < fim:
        if aberto(porta):
            return True
        time.sleep(0.2)
    return False
