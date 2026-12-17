import json
import os
import socket
import subprocess
import sys
import threading
import urllib.request
import zipfile

import webview
from servidor_sobras import (
    BASE_DIR,
    RequestHandler,
    ReusableThreadingHTTPServer,
    service,
)

VERSAO_ATUAL = "1.0.0"
# Aponte para o version.json do seu repositório no GitHub:
GITHUB_VERSION_URL = "https://raw.githubusercontent.com/SEU_USUARIO/monitor-sobras/main/version.json"


def _versao_tupla(v: str):
    partes = []
    for p in str(v or "0").strip().lstrip("vV").split("."):
        digitos = "".join(c for c in p if c.isdigit())
        partes.append(int(digitos or "0"))
    while len(partes) < 3:
        partes.append(0)
    return tuple(partes[:3])


def verificar_atualizacao_github() -> dict:
    try:
        req = urllib.request.Request(
            GITHUB_VERSION_URL,
            headers={"User-Agent": "MonitorSobrasUpdater/1.0", "Cache-Control": "no-cache"},
        )
        with urllib.request.urlopen(req, timeout=4) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
        remota = str(dados.get("versao", "")).strip()
        disponivel = bool(remota) and (_versao_tupla(remota) > _versao_tupla(VERSAO_ATUAL))
        return {
            "ok": True,
            "versao_atual": VERSAO_ATUAL,
            "versao_remota": remota or VERSAO_ATUAL,
            "disponivel": disponivel,
            "notas": dados.get("notas", ""),
            "url_download": dados.get("url_download", ""),
        }
    except Exception as e:
        return {
            "ok": False,
            "versao_atual": VERSAO_ATUAL,
            "disponivel": False,
            "erro": str(e),
        }


def baixar_e_aplicar_atualizacao(url_download: str) -> dict:
    if not getattr(sys, "frozen", False):
        return {"ok": False, "erro": "Auto-atualização funciona apenas no executável (.exe) compilado."}
    if not url_download:
        return {"ok": False, "erro": "URL de download da atualização não configurada no version.json."}

    exe_atual = os.path.abspath(sys.executable)
    nome_exe = os.path.basename(exe_atual)
    pasta_tmp = os.path.join(BASE_DIR, "_update_tmp")
    os.makedirs(pasta_tmp, exist_ok=True)

    arquivo_baixado = os.path.join(pasta_tmp, "pacote_update")
    try:
        req = urllib.request.Request(url_download, headers={"User-Agent": "MonitorSobrasUpdater/1.0"})
        with urllib.request.urlopen(req, timeout=60) as resp, open(arquivo_baixado, "wb") as out:
            out.write(resp.read())

        # Aceita tanto um .exe direto quanto um .zip contendo o .exe
        if zipfile.is_zipfile(arquivo_baixado):
            with zipfile.ZipFile(arquivo_baixado, "r") as zf:
                zf.extractall(pasta_tmp)
            os.remove(arquivo_baixado)
        else:
            os.replace(arquivo_baixado, os.path.join(pasta_tmp, nome_exe))

        bat_path = os.path.join(BASE_DIR, "_aplicar_update.bat")
        bat_conteudo = f"""@echo off
timeout /t 2 /nobreak >nul
:retry
xcopy /Y /E /I "%~dp0_update_tmp\\*" "%~dp0" >nul 2>&1
if errorlevel 1 (
    timeout /t 1 /nobreak >nul
    goto retry
)
rmdir /S /Q "%~dp0_update_tmp" >nul 2>&1
start "" "%~dp0{nome_exe}"
del "%~f0"
"""
        with open(bat_path, "w", encoding="utf-8") as f:
            f.write(bat_conteudo)

        subprocess.Popen(
            ["cmd", "/c", bat_path],
            creationflags=subprocess.CREATE_NO_WINDOW,
            close_fds=True,
        )
        threading.Timer(0.4, lambda: os._exit(0)).start()
        return {"ok": True}
    except Exception as e:
        return {"ok": False, "erro": f"Falha ao baixar atualização: {e}"}


class AppRequestHandler(RequestHandler):
    def do_GET(self):
        if self.path == "/api/versao":
            self._enviar_json(verificar_atualizacao_github())
            return
        super().do_GET()

    def do_POST(self):
        if self.path == "/api/atualizar_app":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
            self._enviar_json(baixar_e_aplicar_atualizacao(body.get("url_download", "")))
            return
        super().do_POST()


def _porta_livre(preferida: int = 8765) -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        if s.connect_ex(("127.0.0.1", preferida)) != 0:
            return preferida
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


if __name__ == "__main__":
    threading.Thread(target=service.loop_monitoramento_planilha, daemon=True).start()
    porta = _porta_livre(8765)
    server = ReusableThreadingHTTPServer(("127.0.0.1", porta), AppRequestHandler)
    threading.Thread(target=server.serve_forever, daemon=True).start()

    webview.create_window(
        title=f"Monitor Visual de Sobras — v{VERSAO_ATUAL}",
        url=f"http://127.0.0.1:{porta}",
        width=1360,
        height=820,
        min_size=(820, 620),
        maximized=True,
        background_color="#050807",
    )
    webview.start()
    server.shutdown()