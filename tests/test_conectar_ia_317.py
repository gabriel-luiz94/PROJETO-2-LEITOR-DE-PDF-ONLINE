"""TASK-317 — «Conectar IA»: liga o servidor MCP (HTTP, chave no caminho) e o túnel (cloudflared) dentro do OrçaCore desktop."""
import asyncio
import hashlib
import json
import os
import socket
import sys
import time
import types

import pytest

pytest.importorskip("mcp")

ESCRITA = {"adicionar_linhas", "editar_linha", "remover_linhas", "lancar_cava", "desfazer", "exportar"}
USUARIO = {"user_id": "u1", "email": "u1@exemplo.test", "role": "operador"}


@pytest.fixture
def banco(tmp_path, monkeypatch):
    import database
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "banco_resumo.db"))
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA", raising=False)
    return tmp_path


@pytest.fixture
def cloudflared_falso(banco, monkeypatch):
    exe = banco / "cloudflared_falso.py"
    exe.write_text("#!" + sys.executable + "\nimport sys,time\nprint('INF |  https://abc-def-ghi.trycloudflare.com  |', flush=True)\n"
                   "time.sleep(120)\n", encoding="utf-8")
    exe.chmod(0o755)
    monkeypatch.setenv("ORCACORE_CLOUDFLARED", str(exe))
    _sem_pedido_pelo_orcacore(monkeypatch)
    return exe


def _sem_pedido_pelo_orcacore(monkeypatch):
    """TASK-331: sem rede no teste — o pedido do túnel pelo OrçaCore falha e o cloudflared falso faz o caminho antigo."""
    from services.mcp_orcacore import conexao

    def falha(proxy, tentativas=None):
        raise conexao.ErroConexao("sem rede no teste")
    monkeypatch.setattr(conexao, "criar_tunel_rapido", falha)
    monkeypatch.setattr(conexao, "rota_cloudflare", lambda c, alcanca=None: str(c.get("proxy") or ""))


def test_achar_cloudflared_pela_variavel(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    monkeypatch.setenv("ORCACORE_CLOUDFLARED", str(banco / "nao-existe"))
    assert conexao.achar_cloudflared() == ""
    f = banco / "cf"
    f.write_bytes(b"x")
    monkeypatch.setenv("ORCACORE_CLOUDFLARED", str(f))
    assert conexao.achar_cloudflared() == str(f)


def test_baixar_confere_o_sha256(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    monkeypatch.setattr(conexao, "_nome_asset", lambda: "cloudflared-teste")
    dados = b"binario-oficial"
    certo = "sha256:" + hashlib.sha256(dados).hexdigest()

    def obter_com(digest):
        def obter(url, timeout=60):
            if url == conexao.API_RELEASE:
                a = {"name": "cloudflared-teste", "browser_download_url": "https://x/cf"}
                if digest:
                    a["digest"] = digest
                return json.dumps({"assets": [a]}).encode()
            return dados
        return obter
    caminho = conexao.baixar_cloudflared(obter_com(certo))
    assert open(caminho, "rb").read() == dados and os.path.dirname(caminho).endswith("ferramentas")
    os.remove(caminho)
    with pytest.raises(conexao.ErroConexao, match="não confere"):
        conexao.baixar_cloudflared(obter_com("sha256:" + "0" * 64))
    with pytest.raises(conexao.ErroConexao, match="SHA-256"):
        conexao.baixar_cloudflared(obter_com(None))
    assert not os.path.exists(caminho)


def test_ligar_mostra_url_do_conector_e_desligar_fecha(cloudflared_falso):
    from services.mcp_orcacore import conexao, http
    from mcp import ClientSession
    from mcp.client.streamable_http import streamable_http_client
    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", escrita=True, espera=20)
        chave = http.chave()
        assert st["estado"] == "ligado", st
        assert st["url_conector"] == f"https://abc-def-ghi.trycloudflare.com/mcp/{chave}"
        assert st["email"] == "u1@exemplo.test" and st["projeto"] == "081" and st["escrita"] is True

        async def rodar():
            async with streamable_http_client(st["url_local"]) as con:
                async with ClientSession(con[0], con[1]) as s:
                    await s.initialize()
                    return {t.name for t in (await s.list_tools()).tools}
        nomes = asyncio.run(asyncio.wait_for(rodar(), 30))
        assert ESCRITA <= nomes
        proc, porta = c._proc, c.porta
    finally:
        fim = c.desligar()
    assert fim["estado"] == "desligado" and fim["url_conector"] == "" and "ORCACORE_MCP_ESCRITA" not in os.environ
    assert proc.poll() is not None                                              # cloudflared encerrado
    for _ in range(50):
        try:
            socket.create_connection(("127.0.0.1", porta), timeout=0.2).close()
            time.sleep(0.1)
        except OSError:
            break
    else:
        raise AssertionError("o servidor MCP continuou escutando")


def test_ligar_sem_escrita_e_tunel_que_cai(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    exe = banco / "cf_cai.py"
    exe.write_text("#!" + sys.executable + "\nprint('failed to request quick Tunnel', flush=True)\n", encoding="utf-8")
    exe.chmod(0o755)
    monkeypatch.setenv("ORCACORE_CLOUDFLARED", str(exe))
    _sem_pedido_pelo_orcacore(monkeypatch)
    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", escrita=False, espera=10)
        assert st["estado"] == "erro" and "túnel fechou" in st["mensagem"] and "quick Tunnel" in st["mensagem"]
        assert "ORCACORE_MCP_ESCRITA" not in os.environ
    finally:
        c.desligar()


def test_ligar_sem_usuario_recusa(cloudflared_falso):
    from services.mcp_orcacore import conexao
    c = conexao.Conexao()
    st = c.ligar({"email": "x"}, "081")
    assert st["estado"] == "erro" and "Entre no OrçaCore" in st["mensagem"]


def _req(user=USUARIO):
    return types.SimpleNamespace(state=types.SimpleNamespace(user={"sub": user["user_id"], "email": user["email"], "role": user["role"]}))


def test_rota_so_no_desktop(banco, monkeypatch):
    import config
    from fastapi import HTTPException
    from routers import conectar_ia
    monkeypatch.setattr(config, "APP_MODE", "server")
    assert conectar_ia.estado(_req())["disponivel"] is False
    with pytest.raises(HTTPException) as e:
        conectar_ia.ligar(conectar_ia.Ligar(projeto="081"), _req())
    assert e.value.status_code == 400
    with pytest.raises(HTTPException) as e:
        conectar_ia.estado(types.SimpleNamespace(state=types.SimpleNamespace(user=None)))
    assert e.value.status_code == 401


def test_rota_desktop_liga_com_o_usuario_logado(cloudflared_falso, monkeypatch):
    import config
    from routers import conectar_ia
    from services.mcp_orcacore import conexao
    monkeypatch.setattr(config, "APP_MODE", "desktop")
    c = conexao.Conexao()
    monkeypatch.setattr(conexao, "CONEXAO", c)
    try:
        assert conectar_ia.estado(_req())["estado"] == "desligado"
        st = conectar_ia.ligar(conectar_ia.Ligar(projeto=" 081 ", escrita=True), _req())
        assert st["disponivel"] and st["estado"] == "ligado" and st["email"] == "u1@exemplo.test" and st["projeto"] == "081"
        assert conectar_ia.desligar(_req())["estado"] == "desligado"
    finally:
        c.desligar()
