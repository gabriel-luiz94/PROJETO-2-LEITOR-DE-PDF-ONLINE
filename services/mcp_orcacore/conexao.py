"""
services/mcp_orcacore/conexao.py — «Conectar IA» do OrçaCore desktop (TASK-317).

Um botão liga, dentro do próprio programa: (1) o servidor MCP em HTTP só em 127.0.0.1, com a chave secreta no caminho
(services/mcp_orcacore/http.py), usando o usuário LOGADO e o projeto escolhido; (2) o túnel rápido da Cloudflare (`cloudflared`),
que dá um endereço https://….trycloudflare.com. A tela mostra a URL pronta para colar no conector do claude.ai.

O `cloudflared` vem do PATH, de ORCACORE_CLOUDFLARED ou da pasta `ferramentas` ao lado do banco; se faltar, é baixado da release
oficial da Cloudflare no GitHub e conferido pelo SHA-256 que o GitHub publica para o arquivo (sem SHA-256, não usa).
Só é carregado pela rota /api/conectar-ia no modo desktop: o OrçaCore não depende do pacote `mcp` para nada mais.
"""
import hashlib
import json
import logging
import os
import platform
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.request

from services.mcp_orcacore import http

logger = logging.getLogger("orcacore.conectar_ia")

RE_URL = re.compile(r"https://[a-z0-9][a-z0-9-]*\.trycloudflare\.com")
API_RELEASE = "https://api.github.com/repos/cloudflare/cloudflared/releases/latest"


class ErroConexao(Exception):
    pass


def _pasta_ferramentas() -> str:
    import database
    p = os.path.join(os.path.dirname(os.path.abspath(database.DB_PATH)), "ferramentas")
    os.makedirs(p, exist_ok=True)
    return p


def _nome_asset() -> str:
    so, arq = platform.system().lower(), platform.machine().lower()
    bits = "amd64" if arq in ("amd64", "x86_64") else ("arm64" if arq in ("arm64", "aarch64") else "386")
    if so == "windows":
        return f"cloudflared-windows-{bits}.exe"
    if so == "linux":
        return f"cloudflared-linux-{bits}"
    raise ErroConexao("Baixar o cloudflared sozinho só funciona no Windows e no Linux; instale-o e deixe no PATH.")


def achar_cloudflared() -> str:
    """Caminho do cloudflared já existente (variável, PATH ou pasta ferramentas) ou ''."""
    v = str(os.environ.get("ORCACORE_CLOUDFLARED") or "").strip().strip('"')
    if v:
        return v if os.path.isfile(v) else ""
    w = shutil.which("cloudflared")
    if w:
        return w
    local = os.path.join(_pasta_ferramentas(), "cloudflared.exe" if os.name == "nt" else "cloudflared")
    return local if os.path.isfile(local) else ""


def _get(url: str, timeout=60) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "OrcaCore", "Accept": "application/vnd.github+json"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def baixar_cloudflared(obter=_get) -> str:
    """Baixa a última release oficial e confere o SHA-256 publicado pelo GitHub. Devolve o caminho."""
    nome = _nome_asset()
    try:
        rel = json.loads(obter(API_RELEASE, 30))
    except Exception as e:
        raise ErroConexao(f"Não consegui consultar a release do cloudflared no GitHub ({e}). Instale o cloudflared e tente de novo.")
    asset = next((a for a in rel.get("assets") or [] if a.get("name") == nome), None)
    digest = str((asset or {}).get("digest") or "")
    if not asset or not digest.startswith("sha256:"):
        raise ErroConexao("A release do cloudflared não traz o arquivo deste sistema com SHA-256; instale-o à mão e tente de novo.")
    try:
        dados = obter(asset["browser_download_url"], 300)
    except Exception as e:
        raise ErroConexao(f"Falha ao baixar o cloudflared ({e}).")
    if hashlib.sha256(dados).hexdigest() != digest.split(":", 1)[1].strip().lower():
        raise ErroConexao("O cloudflared baixado não confere com o SHA-256 da release; nada foi instalado.")
    destino = os.path.join(_pasta_ferramentas(), "cloudflared.exe" if os.name == "nt" else "cloudflared")
    tmp = destino + ".baixando"
    with open(tmp, "wb") as f:
        f.write(dados)
    os.chmod(tmp, 0o755)
    os.replace(tmp, destino)
    return destino


def _porta_livre(preferida: int) -> int:
    for p in (preferida, 0):
        s = socket.socket()
        try:
            s.bind(("127.0.0.1", p))
            return s.getsockname()[1]
        except OSError:
            continue
        finally:
            s.close()
    raise ErroConexao("Nenhuma porta local livre.")


class Conexao:
    """Uma conexão por programa. Seguro para chamar de várias requisições (trava interna)."""

    def __init__(self):
        self._trava = threading.Lock()
        self._limpar()

    def _limpar(self):
        self.estado = "desligado"          # desligado | ligando | ligado | erro
        self.mensagem = ""
        self.porta = None
        self.url_tunel = ""
        self.escrita = False
        self.projeto = ""
        self.email = ""
        self._servidor = None
        self._proc = None

    def status(self) -> dict:
        chave = http.chave() if self.estado in ("ligando", "ligado") else ""
        return {
            "estado": self.estado, "mensagem": self.mensagem, "escrita": self.escrita, "projeto": self.projeto, "email": self.email,
            "url_local": f"http://127.0.0.1:{self.porta}/mcp/{chave}" if self.porta and chave else "",
            "url_conector": f"{self.url_tunel}/mcp/{chave}" if self.url_tunel and chave else "",
            "cloudflared": bool(achar_cloudflared()),
        }

    def ligar(self, usuario: dict, projeto: str, escrita: bool = True, nova_chave: bool = False, espera: float = 45.0) -> dict:
        with self._trava:
            self._desligar()
            self.estado, self.mensagem = "ligando", "Iniciando o servidor MCP…"
            self.escrita, self.projeto, self.email = bool(escrita), str(projeto or ""), str(usuario.get("email") or "")
            try:
                self._subir_servidor(usuario, projeto, escrita, nova_chave)
                self.mensagem = "Abrindo o túnel da Cloudflare…"
                self._abrir_tunel()
            except ErroConexao as e:
                self._desligar()
                self.estado, self.mensagem = "erro", str(e)
                return self.status()
            except Exception as e:                                         # noqa: BLE001
                logger.exception("Conectar IA")
                self._desligar()
                self.estado, self.mensagem = "erro", f"Falha ao ligar: {e}"
                return self.status()
        fim = time.time() + espera
        while time.time() < fim and self.estado == "ligando":
            time.sleep(0.2)
        if self.estado == "ligando":
            self.mensagem = "O túnel ainda não informou o endereço; atualize em alguns segundos."
        return self.status()

    def desligar(self) -> dict:
        with self._trava:
            self._desligar()
        return self.status()

    def _desligar(self):
        proc, srv = self._proc, self._servidor
        if proc and proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(5)
            except subprocess.TimeoutExpired:
                proc.kill()
        if srv is not None:
            srv.should_exit = True
        os.environ.pop("ORCACORE_MCP_ESCRITA", None)
        self._limpar()

    def _subir_servidor(self, usuario, projeto, escrita, nova_chave):
        import uvicorn
        from services.mcp_orcacore.servidor import criar_servidor
        if escrita:
            os.environ["ORCACORE_MCP_ESCRITA"] = "1"
        else:
            os.environ.pop("ORCACORE_MCP_ESCRITA", None)
        user = {"user_id": usuario.get("user_id") or usuario.get("sub"), "email": usuario.get("email") or "",
                "role": usuario.get("role") or "viewer"}
        if not user["user_id"]:
            raise ErroConexao("Entre no OrçaCore antes de conectar a IA.")
        chave = http.chave(nova_chave)
        app = http.montar_app(criar_servidor(usuario=user, projeto_padrao=projeto or None), chave)
        self.porta = _porta_livre(http.PORTA_PADRAO)
        cfg = uvicorn.Config(app, host="127.0.0.1", port=self.porta, log_level="warning", lifespan="on")
        srv = uvicorn.Server(cfg)
        threading.Thread(target=srv.run, name="mcp-http", daemon=True).start()
        fim = time.time() + 15
        while not srv.started and time.time() < fim:
            time.sleep(0.05)
        if not srv.started:
            raise ErroConexao("O servidor MCP não subiu.")
        self._servidor = srv

    def _abrir_tunel(self):
        exe = achar_cloudflared()
        if not exe:
            self.mensagem = "Baixando o cloudflared (uma vez)…"
            exe = baixar_cloudflared()
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        self._proc = subprocess.Popen([exe, "tunnel", "--no-autoupdate", "--url", f"http://127.0.0.1:{self.porta}"],
                                      stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                      creationflags=flags)
        threading.Thread(target=self._ler_tunel, args=(self._proc,), name="cloudflared", daemon=True).start()

    def _ler_tunel(self, proc):
        ultimas = []
        for bruto in iter(proc.stdout.readline, b""):
            linha = bruto.decode("utf-8", "replace").strip()
            ultimas = (ultimas + [linha])[-5:]
            m = RE_URL.search(linha)
            if m and proc is self._proc and not self.url_tunel:
                self.url_tunel = m.group(0)
                self.estado, self.mensagem = "ligado", "Conectado. Cole a URL no conector do claude.ai."
        if proc is self._proc and self.estado in ("ligando", "ligado"):
            self.estado = "erro"
            self.mensagem = "O túnel fechou. " + (" · ".join(x for x in ultimas if x)[-300:] or "Ligue de novo.")


CONEXAO = Conexao()


def _ao_sair():
    try:
        CONEXAO.desligar()
    except Exception:                                                       # noqa: BLE001
        pass


import atexit                                                              # noqa: E402
atexit.register(_ao_sair)
