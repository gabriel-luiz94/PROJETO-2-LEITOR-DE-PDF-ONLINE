"""
services/mcp_orcacore/ponte.py — «Ponte pelo OrçaCore online» do Conectar IA (TASK-328).

Para redes com proxy da empresa, onde nenhum túnel sobe: o conector do claude.ai aponta para o OrçaCore ONLINE (Render),
`https://<online>/ponte/<chave>/mcp`, um endereço que nunca muda. O OrçaCore do computador não abre porta nem túnel: ele só faz
requisições HTTPS comuns ao online (como um navegador, pelo proxy), buscando os pedidos do Claude (espera longa) e devolvendo as
respostas, que ele obtém do servidor MCP local (127.0.0.1). A chave secreta no caminho é a mesma do modo túnel (mcp_chave.txt).

Lado ONLINE (Ponte): fila em memória por chave (o servidor online é um processo só). Lado COMPUTADOR (ClientePonte): uma thread que
busca → executa no MCP local → responde. Enquanto ligada, a busca a cada ~25 s também mantém o Render acordado.
"""
import hashlib
import json
import logging
import threading
import time
import urllib.error
import urllib.request
import uuid

logger = logging.getLogger("orcacore.ponte")

ESPERA_RESPOSTA = 150.0     # o Claude espera a resposta do computador até isto (TASK-334: prévias de base/vínculo podem levar mais de 1 min)
ESPERA_BUSCA = 25.0         # a busca do computador fica aberta até isto (espera longa)
COMPUTADOR_VIVO = 70.0      # sem busca há mais que isto = computador desligado
LIMITE_CORPO = 4 * 1024 * 1024
LIMITE_FILA = 30
CABECALHOS = ("content-type", "accept", "mcp-protocol-version", "mcp-session-id", "last-event-id")


def _id_jsonrpc(corpo):
    try:
        d = json.loads(corpo or "")
        return d.get("id") if isinstance(d, dict) else None
    except ValueError:
        return None


def _id_chave(chave: str) -> str:
    return hashlib.sha256(str(chave).encode("utf-8")).hexdigest()[:32]


class Ponte:
    """Lado online: recebe os pedidos do Claude e entrega ao computador da mesma chave."""

    def __init__(self):
        self._cond = threading.Condition()
        self._fila = {}          # id_chave -> [pedido]
        self._respostas = {}     # id_pedido -> resposta
        self._visto = {}         # id_chave -> último contato do computador

    def computador_ativo(self, chave: str) -> bool:
        return time.time() - self._visto.get(_id_chave(chave), 0) <= COMPUTADOR_VIVO

    def encaminhar(self, chave: str, metodo: str, cabecalhos: dict, corpo: bytes, espera: float = ESPERA_RESPOSTA) -> dict:
        """Chamado pela rota do Claude. Devolve {status, cabecalhos, corpo(bytes)}."""
        k = _id_chave(chave)
        if not self.computador_ativo(chave):
            return _erro(503, "O OrçaCore do computador não está conectado à ponte. Abra o OrçaCore e ligue o Conectar IA (modo Ponte).", corpo)
        if len(corpo or b"") > LIMITE_CORPO:
            return _erro(413, "Pedido grande demais.", corpo)
        pid = uuid.uuid4().hex
        pedido = {"id": pid, "metodo": metodo, "cabecalhos": {c: v for c, v in (cabecalhos or {}).items() if c.lower() in CABECALHOS},
                  "corpo": (corpo or b"").decode("utf-8", "replace")}
        with self._cond:
            fila = self._fila.setdefault(k, [])
            if len(fila) >= LIMITE_FILA:
                return _erro(429, "Muitos pedidos esperando o computador.", corpo)
            fila.append(pedido)
            self._cond.notify_all()
            fim = time.time() + espera
            while pid not in self._respostas:
                resto = fim - time.time()
                if resto <= 0:
                    if pedido in fila:
                        fila.remove(pedido)
                    return _erro(504, f"O OrçaCore do computador não respondeu em {int(espera)} s. A operação pode ter terminado "
                                      "mesmo assim: confira antes de repetir.", corpo)
                self._cond.wait(resto)
            r = self._respostas.pop(pid)
        return {"status": int(r.get("status") or 200), "cabecalhos": {"content-type": r.get("content_type") or "application/json"},
                "corpo": str(r.get("corpo") or "").encode("utf-8")}

    def buscar(self, chave: str, espera: float = ESPERA_BUSCA) -> list:
        """Chamado pelo computador: os pedidos pendentes (espera até chegar algum)."""
        k = _id_chave(chave)
        fim = time.time() + max(0.0, min(espera, 50.0))
        with self._cond:
            self._visto[k] = time.time()
            while not self._fila.get(k):
                resto = fim - time.time()
                if resto <= 0:
                    break
                self._cond.wait(resto)
                self._visto[k] = time.time()
            pedidos, self._fila[k] = list(self._fila.get(k) or []), []
            self._visto[k] = time.time()
            return pedidos

    def responder(self, chave: str, pedido_id: str, status: int, content_type: str, corpo: str) -> None:
        with self._cond:
            self._visto[_id_chave(chave)] = time.time()
            self._respostas[str(pedido_id)] = {"status": status, "content_type": content_type, "corpo": corpo}
            self._cond.notify_all()


def _erro(status: int, msg: str, corpo=None) -> dict:
    """Pedido JSON-RPC com id (chamada de ferramenta): devolve 200 + erro com o mesmo id, para o Claude mostrar a mensagem.
    Sem id: o status HTTP de verdade (TASK-334)."""
    rid = _id_jsonrpc(corpo.decode("utf-8", "replace") if isinstance(corpo, bytes) else corpo)
    return {"status": 200 if rid is not None else status, "cabecalhos": {"content-type": "application/json"},
            "corpo": json.dumps({"jsonrpc": "2.0", "id": rid, "error": {"code": -32000, "message": msg}}, ensure_ascii=False).encode("utf-8")}


PONTE = Ponte()


class ClientePonte:
    """Lado computador: busca os pedidos no online, executa no MCP local e devolve. Para com `parar()`."""

    def __init__(self, base_online: str, chave: str, url_local: str, proxy: str = "", ao_mudar=None):
        self.base = base_online.rstrip("/")
        self.chave = chave
        self.url_local = url_local
        self.proxy = proxy or ""
        self.ao_mudar = ao_mudar or (lambda estado, msg: None)
        self._parar = threading.Event()
        self._thread = None
        handlers = [urllib.request.ProxyHandler({"http": self.proxy, "https": self.proxy})] if self.proxy else []
        self._rede = urllib.request.build_opener(*handlers)
        self._local = urllib.request.build_opener(urllib.request.ProxyHandler({}))      # 127.0.0.1 nunca pelo proxy

    def url_conector(self) -> str:
        return f"{self.base}/ponte/{self.chave}/mcp"

    def iniciar(self):
        self._thread = threading.Thread(target=self._laco, name="ponte-mcp", daemon=True)
        self._thread.start()

    def parar(self):
        self._parar.set()

    def testar(self, timeout: float = 70.0) -> None:
        """Primeiro contato (acorda o online). Levanta erro com mensagem clara."""
        try:
            with self._rede.open(urllib.request.Request(f"{self.base}/ponte/{self.chave}/pedidos?espera=0", headers={"User-Agent": "OrcaCore"}),
                                 timeout=timeout) as r:
                r.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                raise RuntimeError("O OrçaCore online não tem a ponte (atualize o servidor online).")
            raise RuntimeError(f"O OrçaCore online respondeu {e.code}.")
        except Exception as e:                                             # noqa: BLE001
            raise RuntimeError(f"Não consegui falar com o OrçaCore online ({e}). Confira o endereço e o proxy.")

    def _laco(self):
        falhas = 0
        while not self._parar.is_set():
            try:
                req = urllib.request.Request(f"{self.base}/ponte/{self.chave}/pedidos?espera={int(ESPERA_BUSCA)}", headers={"User-Agent": "OrcaCore"})
                with self._rede.open(req, timeout=ESPERA_BUSCA + 40) as r:
                    pedidos = json.loads(r.read() or b"[]")
                if falhas:
                    self.ao_mudar("ligado", "Conectado pela ponte do OrçaCore online.")
                falhas = 0
                for p in pedidos:          # TASK-334: cada pedido em paralelo — um pedido lento não segura os outros
                    threading.Thread(target=self._atender, args=(p,), name="ponte-pedido", daemon=True).start()
            except Exception as e:                                         # noqa: BLE001
                falhas += 1
                self.ao_mudar("ligando", f"Reconectando à ponte ({e})…")
                self._parar.wait(min(30, 2 * falhas))

    def _atender(self, p: dict):
        try:
            corpo = (p.get("corpo") or "").encode("utf-8")
            req = urllib.request.Request(self.url_local, data=corpo if p.get("metodo") != "GET" else None, method=p.get("metodo") or "POST",
                                         headers=dict(p.get("cabecalhos") or {}))
            try:
                with self._local.open(req, timeout=ESPERA_RESPOSTA - 10) as r:
                    status, ct, txt = r.status, r.headers.get("content-type", "application/json"), r.read().decode("utf-8", "replace")
            except urllib.error.HTTPError as e:
                status, ct, txt = e.code, e.headers.get("content-type", "application/json"), e.read().decode("utf-8", "replace")
        except Exception as e:                                             # noqa: BLE001
            # TASK-334: 200 + erro JSON-RPC com o id do pedido — o Claude mostra a mensagem (um 502 vira só «Bad Gateway»)
            status, ct, txt = 200, "application/json", json.dumps({"jsonrpc": "2.0", "id": _id_jsonrpc(p.get("corpo")), "error": {
                "code": -32000, "message": f"O OrçaCore do computador não conseguiu atender ({e}). Se foi tempo esgotado, a operação pode "
                                           "ter terminado mesmo assim: confira antes de repetir."}})
        dados = json.dumps({"status": status, "content_type": ct, "corpo": txt}).encode("utf-8")
        req = urllib.request.Request(f"{self.base}/ponte/{self.chave}/resposta/{p.get('id')}", data=dados, method="POST",
                                     headers={"Content-Type": "application/json", "User-Agent": "OrcaCore"})
        with self._rede.open(req, timeout=30) as r:
            r.read()
