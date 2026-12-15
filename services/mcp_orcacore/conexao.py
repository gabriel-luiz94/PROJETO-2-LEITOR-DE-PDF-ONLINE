"""
services/mcp_orcacore/conexao.py — «Conectar IA» do OrçaCore desktop (TASK-317).

Um botão liga, dentro do próprio programa: (1) o servidor MCP em HTTP só em 127.0.0.1, com a chave secreta no caminho
(services/mcp_orcacore/http.py), usando o usuário LOGADO e o projeto escolhido; (2) o caminho até a internet, em um de três modos
(TASK-328), escolhidos pelo usuário e guardados em mcp_conexao.json ao lado do banco:
  - cloudflare: túnel rápido da Cloudflare (`cloudflared`), endereço https://….trycloudflare.com que MUDA a cada vez;
  - ngrok: endereço FIXO (domínio gratuito do ngrok), sai pelo proxy da empresa (proxy_url);
  - ponte: o conector aponta para o OrçaCore ONLINE (/ponte/<chave>/mcp), endereço fixo; o computador só faz HTTPS de saída
    (funciona atrás de qualquer proxy). Ver services/mcp_orcacore/ponte.py.
Com «ligar ao abrir», o OrçaCore liga sozinho ao iniciar, com o último usuário e as mesmas opções. A tela mostra a URL do conector.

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


MODOS = ("cloudflare", "ngrok", "ponte")
URL_API_CLOUDFLARE = "https://api.trycloudflare.com"
ARQUIVO_CONFIG = "mcp_conexao.json"
RE_URL_NGROK = re.compile(r"url=(https://[^\s\"]+)")


def _caminho_config() -> str:
    import database
    return os.path.join(os.path.dirname(os.path.abspath(database.DB_PATH)), ARQUIVO_CONFIG)


def ler_config() -> dict:
    try:
        with open(_caminho_config(), encoding="utf-8") as f:
            c = json.load(f)
        return c if isinstance(c, dict) else {}
    except (OSError, ValueError):
        return {}


def salvar_config(c: dict) -> None:
    cam = _caminho_config()
    with open(cam, "w", encoding="utf-8") as f:
        json.dump(c, f, ensure_ascii=False, indent=1)
    try:
        os.chmod(cam, 0o600)
    except OSError:
        pass


def config_publica(c: dict) -> dict:
    """O que a tela pode mostrar (o token do ngrok vai mascarado)."""
    t = str(c.get("ngrok_token") or "")
    return {"modo": c.get("modo") if c.get("modo") in MODOS else "cloudflare", "proxy": c.get("proxy") or "",
            "ngrok_dominio": c.get("ngrok_dominio") or "", "ngrok_token": ("•" * 8 + t[-4:]) if t else "",
            "ponte_url": c.get("ponte_url") or os.environ.get("ORCACORE_PONTE_URL") or os.environ.get("SERVER_URL", ""), "ligar_ao_abrir": bool(c.get("ligar_ao_abrir")),
            "projeto": c.get("projeto") or "", "escrita": c.get("escrita", True) is not False}


def proxy_efetivo(c: dict) -> str:
    """Proxy a usar: o da tela; senão o que a rede adaptativa escolheu; senão o do sistema (variáveis/Windows)."""
    p = str(c.get("proxy") or "").strip()
    if p:
        return p if "://" in p else "http://" + p
    try:
        from services import rede_adaptativa
        e = rede_adaptativa._estado
        if e.get("caminho") == "proxy" and e.get("proxy"):
            return e["proxy"]
        if rede_adaptativa._PROXY_ORIGINAL:
            return rede_adaptativa._PROXY_ORIGINAL
    except Exception:                                                       # noqa: BLE001
        pass
    return ""


def _alcanca(url: str, proxy: str, timeout: float = 8.0) -> bool:
    """O endereço responde (qualquer status HTTP) por este caminho? proxy='' = saída direta."""
    abre = urllib.request.build_opener(urllib.request.ProxyHandler({"http": proxy, "https": proxy} if proxy else {}))
    try:
        abre.open(urllib.request.Request(url, headers={"User-Agent": "OrcaCore"}), timeout=timeout).close()
        return True
    except urllib.error.HTTPError:
        return True
    except Exception:                                                       # noqa: BLE001
        return False


def rota_cloudflare(c: dict, alcanca=_alcanca) -> str:
    """Caminho para o cloudflared pedir o endereço: o proxy da tela; senão testa a saída DIRETA e depois o proxy do sistema
    (há redes com proxy configurado no Windows em que a saída direta funciona e o proxy trava a Cloudflare)."""
    p = str(c.get("proxy") or "").strip()
    if p:
        return p if "://" in p else "http://" + p
    if alcanca(URL_API_CLOUDFLARE, ""):
        return ""
    candidato = proxy_efetivo(c)
    return candidato if candidato and alcanca(URL_API_CLOUDFLARE, candidato) else candidato


def _post_json(url: str, proxy: str, timeout: float = 6.0) -> dict:     # o cloudflared espera só 15 s pela resposta
    abre = urllib.request.build_opener(urllib.request.ProxyHandler({"http": proxy, "https": proxy} if proxy else {}))
    req = urllib.request.Request(url, data=b"{}", method="POST", headers={"Content-Type": "application/json", "User-Agent": "OrcaCore"})
    with abre.open(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def _post_json_curl(url: str, proxy: str, timeout: float = 7.0) -> dict:
    """Mesmo pedido pelo curl.exe do Windows (que passa em firewalls que barram o jeito de conectar de outros programas)."""
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise OSError("curl não encontrado")
    cmd = [curl, "-sS", "-m", str(int(timeout)), "-X", "POST", "-H", "Content-Type: application/json", "-d", "{}"] + \
          (["-x", proxy] if proxy else ["--noproxy", "*"]) + [url]
    r = subprocess.run(cmd, capture_output=True, timeout=timeout + 5, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode != 0:
        raise OSError((r.stderr or b"").decode("utf-8", "replace").strip() or f"curl saiu com {r.returncode}")
    return json.loads(r.stdout.decode("utf-8"))


def pedir_tunel_rapido(proxy: str, tentativas=None) -> dict:
    """Faz o POST /tunnel da Cloudflare PELO ORÇACORE (Python e, se falhar, curl.exe) e devolve o JSON da resposta.
    Há firewalls que barram esse pedido feito pelo cloudflared, mas deixam o mesmo pedido feito por outro programa passar."""
    url = URL_API_CLOUDFLARE + "/tunnel"
    erros = []
    for nome, fn in (tentativas or (("python", _post_json), ("curl", _post_json_curl))):
        try:
            d = fn(url, proxy)
            res = (d or {}).get("result") or {}
            if not d.get("success") or not all(res.get(k) for k in ("hostname", "id", "secret", "account_tag")):
                raise ValueError(f"resposta inesperada: {str(d)[:150]}")
            return d
        except Exception as e:                                              # noqa: BLE001
            erros.append(f"{nome}: {e}")
    raise ErroConexao("Não consegui pedir o túnel à Cloudflare (" + "; ".join(erros)[:300] + ").")


class RetransmissorTunel:
    """TASK-332: serviço local (127.0.0.1) que o cloudflared usa como «--quick-service». Recebe o POST /tunnel do cloudflared e o
    repassa à Cloudflare pelo OrçaCore; o cloudflared segue o caminho normal do túnel rápido (registro e endereço públicos)."""

    def __init__(self, proxy: str, pedir=None):
        from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
        pedir = pedir or pedir_tunel_rapido
        dono = self

        class H(BaseHTTPRequestHandler):
            def do_POST(self):                                              # noqa: N802
                tam = int(self.headers.get("Content-Length") or 0)
                if tam:
                    self.rfile.read(tam)
                if self.path.split("?")[0].rstrip("/") != "/tunnel":
                    self.send_error(404)
                    return
                try:
                    corpo, status = json.dumps(pedir(proxy)).encode(), 200
                except ErroConexao as e:
                    dono.erro = str(e)
                    corpo, status = json.dumps({"success": False, "errors": [{"code": 0, "message": str(e)}]}).encode(), 502
                self.send_response(status)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(corpo)))
                self.end_headers()
                self.wfile.write(corpo)

            def log_message(self, *a):
                pass
        self.erro = ""
        self._srv = ThreadingHTTPServer(("127.0.0.1", 0), H)
        self.url = f"http://127.0.0.1:{self._srv.server_address[1]}"
        threading.Thread(target=self._srv.serve_forever, name="cf-retransmissor", daemon=True).start()

    def parar(self):
        try:
            self._srv.shutdown()
            self._srv.server_close()
        except Exception:                                                   # noqa: BLE001
            pass


def _env_com_proxy(proxy: str) -> dict:
    env = dict(os.environ)
    if not proxy:                       # saída direta: não herda o proxy que a rede adaptativa pôs no ambiente
        for k in ("HTTPS_PROXY", "HTTP_PROXY", "https_proxy", "http_proxy"):
            env.pop(k, None)
    if proxy:
        for k in ("HTTPS_PROXY", "HTTP_PROXY", "https_proxy", "http_proxy"):
            env[k] = proxy
        env.pop("no_proxy", None)
        env["NO_PROXY"] = "127.0.0.1,localhost"          # o retransmissor local do túnel nunca passa pelo proxy
    return env


def achar_ngrok() -> str:
    v = str(os.environ.get("ORCACORE_NGROK") or "").strip().strip('"')
    if v:
        return v if os.path.isfile(v) else ""
    w = shutil.which("ngrok")
    if w:
        return w
    local = os.path.join(_pasta_ferramentas(), "ngrok.exe" if os.name == "nt" else "ngrok")
    return local if os.path.isfile(local) else ""


def _config_ngrok(token: str, proxy: str) -> str:
    """Arquivo de configuração do ngrok (token e proxy) ao lado do banco, só com o necessário."""
    cam = os.path.join(_pasta_ferramentas(), "ngrok_orcacore.yml")
    linhas = ['version: "2"', f"authtoken: {json.dumps(token)}"] + ([f"proxy_url: {json.dumps(proxy)}"] if proxy else [])
    with open(cam, "w", encoding="utf-8") as f:
        f.write("\n".join(linhas) + "\n")
    try:
        os.chmod(cam, 0o600)
    except OSError:
        pass
    return cam


URL_NGROK = "https://bin.equinox.io/c/bNyj1mQVY4c/ngrok-v3-stable-windows-{bits}.zip"
ERROS_NGROK = {   # códigos conhecidos → explicação para quem não é técnico
    "ERR_NGROK_105": "O authtoken do ngrok está errado. Copie de novo em dashboard.ngrok.com → Your Authtoken.",
    "ERR_NGROK_107": "O authtoken do ngrok está errado ou foi revogado. Copie de novo em dashboard.ngrok.com → Your Authtoken.",
    "ERR_NGROK_4018": "Falta o authtoken do ngrok. Copie em dashboard.ngrok.com → Your Authtoken.",
    "ERR_NGROK_108": "Sua conta do ngrok já tem outro túnel aberto (em outro computador ou janela). Feche o outro e ligue de novo.",
    "ERR_NGROK_8012": "O ngrok não alcançou o OrçaCore local. Ligue de novo.",
    "ERR_NGROK_9009": "O ngrok não conseguiu sair pela rede. Confira o campo Proxy (ex.: http://proxy.empresa:8080).",
    "ERR_NGROK_320": "Esse domínio não é da sua conta do ngrok. Deixe o campo Domínio em branco ou copie o de dashboard.ngrok.com → Domains.",
    "ERR_NGROK_313": "Esse domínio não é da sua conta do ngrok. Deixe o campo Domínio em branco ou copie o de dashboard.ngrok.com → Domains.",
}


def _obter_com_proxy(proxy: str):
    handlers = [urllib.request.ProxyHandler({"http": proxy, "https": proxy})] if proxy else []
    abre = urllib.request.build_opener(*handlers)

    def obter(url, timeout=60):
        with abre.open(urllib.request.Request(url, headers={"User-Agent": "OrcaCore"}), timeout=timeout) as r:
            return r.read()
    return obter


def _assinatura_windows(caminho: str) -> bool:
    """Confere a assinatura digital (Authenticode) do ngrok.exe pelo próprio Windows: válida e emitida para a ngrok."""
    ps = ("$s=Get-AuthenticodeSignature -LiteralPath $env:ORCA_ARQ; "
          "if($s.Status -eq 'Valid'){$s.SignerCertificate.Subject}else{'INVALIDA:'+$s.Status}")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], capture_output=True, text=True, timeout=60,
                           env={**os.environ, "ORCA_ARQ": caminho}, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError):
        return False
    saida = (r.stdout or "").strip()
    return r.returncode == 0 and not saida.startswith("INVALIDA") and "ngrok" in saida.lower()


def baixar_ngrok(obter=None, verificar=None, proxy: str = "") -> str:
    """Baixa o ngrok oficial (Windows), confere a assinatura digital da ngrok e instala em ferramentas/ngrok.exe."""
    import io
    import zipfile
    if platform.system().lower() != "windows" and verificar is None:
        raise ErroConexao("Baixar o ngrok sozinho só funciona no Windows; instale-o e deixe no PATH.")
    arq = platform.machine().lower()
    bits = "arm64" if arq in ("arm64", "aarch64") else ("amd64" if arq in ("amd64", "x86_64") else "386")
    obter = obter or _obter_com_proxy(proxy)
    verificar = verificar or _assinatura_windows
    try:
        dados = obter(URL_NGROK.format(bits=bits), 300)
        with zipfile.ZipFile(io.BytesIO(dados)) as z:
            exe = z.read(next(n for n in z.namelist() if n.lower().endswith("ngrok.exe")))
    except StopIteration:
        raise ErroConexao("O arquivo baixado não traz o ngrok.exe; nada foi instalado.")
    except Exception as e:                                                  # noqa: BLE001
        raise ErroConexao(f"Não consegui baixar o ngrok ({e}). Se a rede bloquear, baixe o ngrok.exe em ngrok.com/download e coloque na pasta "
                          f"{_pasta_ferramentas()}.")
    destino = os.path.join(_pasta_ferramentas(), "ngrok.exe")
    tmp = destino + ".baixando.exe"
    with open(tmp, "wb") as f:
        f.write(exe)
    if not verificar(tmp):
        os.remove(tmp)
        raise ErroConexao("O ngrok baixado não tem a assinatura digital da ngrok; nada foi instalado.")
    os.chmod(tmp, 0o755)
    os.replace(tmp, destino)
    return destino


def _normalizar_dominio(d: str) -> str:
    d = str(d or "").strip()
    d = re.sub(r"^https?://", "", d).strip("/")
    if d and not re.match(r"^[A-Za-z0-9.-]+$", d):
        raise ErroConexao("Domínio do ngrok inválido (ex.: meu-nome.ngrok-free.app).")
    return d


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
        self.modo = ""
        self._ponte = None

    def status(self) -> dict:
        chave = http.chave() if self.estado in ("ligando", "ligado") else ""
        return {
            "estado": self.estado, "mensagem": self.mensagem, "escrita": self.escrita, "projeto": self.projeto, "email": self.email,
            "url_local": f"http://127.0.0.1:{self.porta}/mcp/{chave}" if self.porta and chave else "",
            "url_conector": (self._ponte.url_conector() if self._ponte is not None and self.estado in ("ligando", "ligado")
                             else (f"{self.url_tunel}/mcp/{chave}" if self.url_tunel and chave else "")),
            "cloudflared": bool(achar_cloudflared()), "ngrok": bool(achar_ngrok()), "modo": self.modo,
            "config": config_publica(ler_config()),
        }

    def ligar(self, usuario: dict, projeto: str, escrita: bool = True, nova_chave: bool = False, espera: float = 45.0, opcoes: dict = None) -> dict:
        """`opcoes` (TASK-328): modo, proxy, ngrok_token, ngrok_dominio, ponte_url, ligar_ao_abrir — salvas para a próxima vez."""
        cfg = self._mesclar_config(opcoes or {}, usuario, projeto, escrita)
        with self._trava:
            self._desligar()
            self.estado, self.mensagem = "ligando", "Iniciando o servidor MCP…"
            self.escrita, self.projeto, self.email = bool(escrita), str(projeto or ""), str(usuario.get("email") or "")
            self.modo = cfg["modo"]
            try:
                self._subir_servidor(usuario, projeto, escrita, nova_chave)
                if self.modo == "ngrok":
                    self.mensagem = "Abrindo o túnel do ngrok…"
                    self._abrir_ngrok(cfg)
                elif self.modo == "ponte":
                    self.mensagem = "Conectando à ponte do OrçaCore online (a 1ª vez pode levar ~1 min)…"
                    self._abrir_ponte(cfg)
                else:
                    self.mensagem = "Abrindo o túnel da Cloudflare…"
                    self._abrir_tunel(rota_cloudflare(cfg))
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
        if self._ponte is not None:
            self._ponte.parar()
        if getattr(self, "_retransmissor", None) is not None:
            self._retransmissor.parar()
            self._retransmissor = None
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

    def _abrir_tunel(self, proxy: str = ""):
        exe = achar_cloudflared()
        if not exe:
            self.mensagem = "Baixando o cloudflared (uma vez)…"
            exe = baixar_cloudflared()
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        env = _env_com_proxy(proxy)
        # TASK-332: o cloudflared faz o túnel rápido normal, mas o pedido do endereço passa pelo OrçaCore (retransmissor local)
        # http2 = TCP na porta 7844 (o QUIC usa UDP, que redes de empresa costumam bloquear)
        self._retransmissor = RetransmissorTunel(proxy)
        cmd = [exe, "tunnel", "--no-autoupdate", "--protocol", "http2", "--quick-service", self._retransmissor.url,
               "--url", f"http://127.0.0.1:{self.porta}"]
        self.mensagem = "Abrindo o túnel da Cloudflare…"
        self._proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                      creationflags=flags, env=env)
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
            dica = (" Parece bloqueio da rede (proxy da empresa): use o modo «ngrok» ou «Ponte pelo OrçaCore online»."
                    if any(x in " ".join(ultimas).lower() for x in ("timeout", "deadline", "7844", "proxy", "refused")) else "")
            ret = getattr(self, "_retransmissor", None)
            if ret is not None and ret.erro:
                dica = " " + ret.erro + dica
            self.mensagem = "O túnel fechou. " + (" · ".join(x for x in ultimas if x)[-300:] or "Ligue de novo.") + dica

    def _mesclar_config(self, opcoes: dict, usuario: dict, projeto: str, escrita: bool) -> dict:
        cfg = ler_config()
        for k in ("modo", "proxy", "ngrok_dominio", "ponte_url", "ligar_ao_abrir"):
            if k in opcoes and opcoes[k] is not None:
                cfg[k] = opcoes[k]
        tok = str(opcoes.get("ngrok_token") or "").strip()
        if tok and not tok.startswith("•"):
            cfg["ngrok_token"] = tok
        if cfg.get("modo") not in MODOS:
            cfg["modo"] = "cloudflare"
        cfg["projeto"], cfg["escrita"] = str(projeto or ""), bool(escrita)
        cfg["usuario"] = {k: usuario.get(k) for k in ("user_id", "email", "role")}
        salvar_config(cfg)
        return cfg

    def _abrir_ngrok(self, cfg: dict):
        token, dominio = str(cfg.get("ngrok_token") or "").strip(), _normalizar_dominio(cfg.get("ngrok_dominio"))
        if not token:
            raise ErroConexao("Cole o authtoken do ngrok (botão «Abrir o painel do ngrok» → Your Authtoken).")
        proxy = proxy_efetivo(cfg)
        exe = achar_ngrok()
        if not exe:
            self.mensagem = "Baixando o ngrok (programa oficial, ~10 MB)…"
            exe = baixar_ngrok(proxy=proxy)
        conf = _config_ngrok(token, proxy)
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        # sem domínio: o ngrok usa o domínio fixo da conta grátis (dev domain) — o endereço é lido do log
        cmd = [exe, "http", f"127.0.0.1:{self.porta}"] + (["--url", f"https://{dominio}"] if dominio else []) + \
              ["--config", conf, "--log", "stdout", "--log-format", "logfmt"]
        self._proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, creationflags=flags)
        self._dominio_ngrok = dominio
        threading.Thread(target=self._ler_ngrok, args=(self._proc,), name="ngrok", daemon=True).start()

    def _ler_ngrok(self, proc):
        ultimas = []
        for bruto in iter(proc.stdout.readline, b""):
            linha = bruto.decode("utf-8", "replace").strip()
            ultimas = (ultimas + [linha])[-5:]
            m = RE_URL_NGROK.search(linha)
            if m and proc is self._proc and not self.url_tunel and "started tunnel" in linha:
                self.url_tunel = m.group(1).rstrip("/")
                self.estado, self.mensagem = "ligado", "Conectado pelo ngrok (endereço fixo da sua conta)."
                self._lembrar_dominio(self.url_tunel)
            elif "lvl=eror" in linha or "lvl=crit" in linha or "ERR_NGROK" in linha:
                cod = re.search(r"ERR_NGROK_\d+", linha)
                self.mensagem = ERROS_NGROK.get(cod.group(0)) if cod and cod.group(0) in ERROS_NGROK else linha[-300:]
        if proc is self._proc and self.estado in ("ligando", "ligado"):
            self.estado = "erro"
            cod = next((c for c in ERROS_NGROK if any(c in x for x in ultimas)), None)
            self.mensagem = ("O ngrok fechou. " + ERROS_NGROK[cod]) if cod else \
                ("O ngrok fechou. " + (" · ".join(x for x in ultimas if x)[-300:] or "Ligue de novo."))

    @staticmethod
    def _lembrar_dominio(url: str):
        """Guarda o domínio que o ngrok usou: a tela passa a mostrá-lo e as próximas vezes pedem o mesmo."""
        try:
            c = ler_config()
            dom = re.sub(r"^https?://", "", url).strip("/")
            if c.get("ngrok_dominio") != dom:
                c["ngrok_dominio"] = dom
                salvar_config(c)
        except Exception:                                                   # noqa: BLE001
            pass

    def _abrir_ponte(self, cfg: dict):
        from services.mcp_orcacore.ponte import ClientePonte
        base = str(cfg.get("ponte_url") or os.environ.get("ORCACORE_PONTE_URL") or "").strip().rstrip("/")
        if not re.match(r"^(https://[A-Za-z0-9.-]+|http://(127\.0\.0\.1|localhost))(:\d+)?(/.*)?$", base):
            raise ErroConexao("Informe o endereço do OrçaCore online (https://…), o mesmo que você abre no navegador.")
        chave = http.chave()

        def mudar(estado, msg):
            if self._ponte is cliente:
                self.estado, self.mensagem = estado, msg
        cliente = ClientePonte(base, chave, f"http://127.0.0.1:{self.porta}/mcp/{chave}", proxy_efetivo(cfg), mudar)
        try:
            cliente.testar()
        except RuntimeError as e:
            raise ErroConexao(str(e))
        self._ponte = cliente
        cliente.iniciar()
        self.estado, self.mensagem = "ligado", "Conectado pela ponte do OrçaCore online (endereço fixo)."


CONEXAO = Conexao()


def ligar_ao_abrir() -> None:
    """Startup do desktop: religa com o último usuário e as mesmas opções, se «ligar ao abrir» estiver marcado (em segundo plano)."""
    cfg = ler_config()
    u = cfg.get("usuario") or {}
    if not cfg.get("ligar_ao_abrir") or not u.get("user_id"):
        return

    def ir():
        try:
            CONEXAO.ligar(u, cfg.get("projeto") or "", cfg.get("escrita", True) is not False, False, opcoes={})
            logger.info("Conectar IA ligado ao abrir (%s): %s", cfg.get("modo"), CONEXAO.estado)
        except Exception as e:                                             # noqa: BLE001
            logger.warning("Conectar IA não ligou ao abrir: %s", e)
    threading.Thread(target=ir, name="conectar-ia-auto", daemon=True).start()


def _ao_sair():
    try:
        CONEXAO.desligar()
    except Exception:                                                       # noqa: BLE001
        pass


import atexit                                                              # noqa: E402
atexit.register(_ao_sair)
