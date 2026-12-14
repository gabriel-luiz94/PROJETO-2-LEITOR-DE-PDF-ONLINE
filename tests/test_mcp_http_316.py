"""TASK-316 — modo HTTP de teste do servidor MCP (túnel + conector do claude.ai): chave no caminho, JSON sem SSE, escrita ligada."""
import asyncio
import os
import socket
import sqlite3
import subprocess
import sys
import time
import urllib.error
import urllib.request

import pytest

pytest.importorskip("mcp")

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ESCRITA = {"adicionar_linhas", "editar_linha", "remover_linhas", "lancar_cava", "desfazer", "exportar"}


def _porta_livre():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    p = s.getsockname()[1]
    s.close()
    return p


def test_chave_criada_guardada_e_trocada(tmp_path, monkeypatch):
    import database
    from services.mcp_orcacore import http
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "banco_resumo.db"))
    a = http.chave()
    assert len(a) >= 32 and a == http.chave()                                         # a mesma chave nas próximas vezes
    assert open(tmp_path / http.ARQUIVO_CHAVE, encoding="utf-8").read().strip() == a
    b = http.chave(nova=True)
    assert b != a and http.chave() == b
    (tmp_path / http.ARQUIVO_CHAVE).write_text("curta", encoding="utf-8")             # arquivo estragado → gera outra
    assert http.chave() not in ("curta", b)


@pytest.fixture
def servidor_http(tmp_path):
    banco = tmp_path / "banco_resumo.db"
    sqlite3.connect(banco).close()
    porta = _porta_livre()
    env = {**os.environ, "ORCACORE_MCP_BANCO": str(banco), "ORCACORE_MCP_ESCRITA": "", "ORCACORE_MCP_EMAIL": "ninguem@exemplo.test",
           "ORCACORE_MCP_PROJETO": "081"}
    proc = subprocess.Popen([sys.executable, os.path.join(RAIZ, "orcacore_mcp.py"), "--http", "--porta", str(porta)], env=env,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, cwd=str(tmp_path))
    try:
        for _ in range(120):
            arq = tmp_path / "mcp_chave.txt"
            if arq.exists():
                try:
                    socket.create_connection(("127.0.0.1", porta), timeout=0.5).close()
                    break
                except OSError:
                    pass
            if proc.poll() is not None:
                raise AssertionError(proc.stderr.read().decode("utf-8", "replace"))
            time.sleep(0.25)
        else:
            raise AssertionError("o servidor HTTP não subiu")
        yield porta, (tmp_path / "mcp_chave.txt").read_text(encoding="utf-8").strip(), proc
    finally:
        proc.terminate()
        try:
            proc.wait(10)
        except subprocess.TimeoutExpired:
            proc.kill()


def test_http_com_chave_lista_escrita_e_responde(servidor_http):
    from mcp import ClientSession
    from mcp.client.streamable_http import streamable_http_client
    porta, chave, _proc = servidor_http

    async def rodar():
        async with streamable_http_client(f"http://127.0.0.1:{porta}/mcp/{chave}") as conexao:
            r, w = conexao[0], conexao[1]
            async with ClientSession(r, w) as sessao:
                await sessao.initialize()
                nomes = {t.name for t in (await sessao.list_tools()).tools}
                erro = await sessao.call_tool("listar_obras", {})
                return nomes, erro
    nomes, erro = asyncio.run(asyncio.wait_for(rodar(), 60))
    assert ESCRITA <= nomes and "calcular_orcamento" in nomes                              # escrita ligada no modo HTTP
    assert erro.is_error and "Nenhum usuário do OrçaCore" in erro.content[0].text


def _post(url, host=None):
    corpo = b'{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},' \
            b'"clientInfo":{"name":"t","version":"1"}}}'
    req = urllib.request.Request(url, data=corpo, method="POST", headers={
        "Content-Type": "application/json", "Accept": "application/json, text/event-stream", **({"Host": host} if host else {})})
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            return resp.status, resp.headers.get("Content-Type", ""), resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers.get("Content-Type", ""), e.read()


def test_http_sem_chave_ou_chave_errada_da_404_e_aceita_host_do_tunel(servidor_http):
    porta, chave, _proc = servidor_http
    base = f"http://127.0.0.1:{porta}"
    assert _post(f"{base}/mcp")[0] == 404
    assert _post(f"{base}/mcp/chave-errada")[0] == 404
    assert _post(f"{base}/")[0] == 404
    status, tipo, corpo = _post(f"{base}/mcp/{chave}", host="abc-def.trycloudflare.com")      # o Host vem do túnel
    assert status == 200 and tipo.startswith("application/json") and b'"serverInfo"' in corpo  # JSON, sem SSE


def test_http_sem_escrita(tmp_path):
    from services.mcp_orcacore import http
    import database
    old = database.DB_PATH
    database.DB_PATH = str(tmp_path / "b.db")
    os.environ.pop("ORCACORE_MCP_ESCRITA", None)
    try:
        from services.mcp_orcacore.servidor import criar_servidor
        app = criar_servidor()
        nomes = {t.name for t in asyncio.run(app.list_tools())}
        assert not (ESCRITA & nomes)
        assert http.montar_app(app, http.chave()) is not None
    finally:
        database.DB_PATH = old
