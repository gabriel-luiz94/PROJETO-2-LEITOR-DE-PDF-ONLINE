"""TASK-328 — «Conectar IA» com três modos (Cloudflare com proxy, ngrok com endereço fixo, ponte pelo OrçaCore online),
configuração salva e «ligar ao abrir»."""
import asyncio
import json
import os
import sys
import threading
import time

import pytest

pytest.importorskip("mcp")

USUARIO = {"user_id": "u1", "email": "u1@exemplo.test", "role": "operador"}
ESCRITA = {"adicionar_linhas", "editar_linha", "remover_linhas"}


@pytest.fixture
def banco(tmp_path, monkeypatch):
    import database
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "banco_resumo.db"))
    for k in ("ORCACORE_MCP_ESCRITA", "HTTPS_PROXY", "HTTP_PROXY", "https_proxy", "http_proxy", "ORCACORE_NGROK", "SERVER_URL"):
        monkeypatch.delenv(k, raising=False)
    return tmp_path


def _exe(banco, nome, corpo):
    f = banco / nome
    f.write_text("#!" + sys.executable + "\n" + corpo, encoding="utf-8")
    f.chmod(0o755)
    return f


def test_config_salva_mascara_token_e_proxy(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    c = conexao.Conexao()
    cfg = c._mesclar_config({"modo": "ngrok", "ngrok_token": "tok-secreto-1234", "ngrok_dominio": "eu.ngrok-free.app",
                             "proxy": "proxy.emp:8080", "ligar_ao_abrir": True}, USUARIO, "081", True)
    assert cfg["modo"] == "ngrok" and cfg["usuario"]["user_id"] == "u1"
    pub = conexao.config_publica(conexao.ler_config())
    assert pub["ngrok_token"].endswith("1234") and "tok-secreto" not in pub["ngrok_token"] and pub["ligar_ao_abrir"] is True
    # o token mascarado que volta da tela não sobrescreve o verdadeiro
    c._mesclar_config({"ngrok_token": pub["ngrok_token"]}, USUARIO, "081", True)
    assert conexao.ler_config()["ngrok_token"] == "tok-secreto-1234"
    assert conexao.proxy_efetivo(conexao.ler_config()) == "http://proxy.emp:8080"
    env = conexao._env_com_proxy("http://p:1")
    assert env["HTTPS_PROXY"] == "http://p:1" and env["NO_PROXY"] == "127.0.0.1,localhost"
    c._mesclar_config({"modo": "qualquer"}, USUARIO, "081", True)
    assert conexao.ler_config()["modo"] == "cloudflare"


def test_cloudflare_recebe_o_proxy(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    exe = _exe(banco, "cf.py", "import os,sys,time\nopen(os.path.join(os.path.dirname(sys.argv[0]),'env.txt'),'w').write(os.environ.get('HTTPS_PROXY','')+'|'+' '.join(sys.argv[1:]))\n"
                                "print('INF | https://abc.trycloudflare.com |', flush=True)\ntime.sleep(60)\n")
    monkeypatch.setenv("ORCACORE_CLOUDFLARED", str(exe))

    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", True, espera=20, opcoes={"modo": "cloudflare", "proxy": "http://proxy.emp:8080"})
        assert st["estado"] == "ligado" and st["modo"] == "cloudflare"
        proxy, args = (banco / "env.txt").read_text().split("|")
        assert proxy == "http://proxy.emp:8080" and "--protocol http2" in args
    finally:
        c.desligar()


def test_ngrok_endereco_fixo_e_config(banco, monkeypatch):
    from services.mcp_orcacore import conexao, http
    exe = _exe(banco, "ngrok.py", "import sys,time\nargs=sys.argv[1:]\nurl=args[args.index('--url')+1]\n"
                                  "conf=open(args[args.index('--config')+1]).read()\nassert 'tok-1' in conf and 'proxy_url' in conf, conf\n"
                                  "print('t=1 lvl=info msg=\"started tunnel\" obj=tunnels name=x addr=http://127.0.0.1 url='+url, flush=True)\ntime.sleep(60)\n")
    monkeypatch.setenv("ORCACORE_NGROK", str(exe))
    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", True, espera=20, opcoes={"modo": "ngrok", "ngrok_token": "tok-1",
                                                                "ngrok_dominio": "https://eu.ngrok-free.app/", "proxy": "http://p:3128"})
        assert st["estado"] == "ligado", st
        assert st["url_conector"] == f"https://eu.ngrok-free.app/mcp/{http.chave()}"
    finally:
        c.desligar()


def test_ngrok_sem_programa_ou_sem_token(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    monkeypatch.setattr(conexao.shutil, "which", lambda n: None)
    c = conexao.Conexao()
    st = c.ligar(USUARIO, "081", True, espera=5, opcoes={"modo": "ngrok", "ngrok_token": "t", "ngrok_dominio": "eu.ngrok-free.app"})
    assert st["estado"] == "erro" and "ngrok" in st["mensagem"]
    monkeypatch.setenv("ORCACORE_NGROK", str(_exe(banco, "ng.py", "print(1)\n")))
    os.remove(conexao._caminho_config())             # sem token salvo de antes (um token vazio na tela mantém o salvo)
    st = c.ligar(USUARIO, "081", True, espera=5, opcoes={"modo": "ngrok", "ngrok_token": "", "ngrok_dominio": ""})
    assert st["estado"] == "erro" and "authtoken" in st["mensagem"]
    c.desligar()


def test_ponte_leva_o_pedido_ate_o_mcp_local(banco, monkeypatch):
    """Online (FastAPI com /ponte) em 127.0.0.1 + computador ligando no modo ponte: o cliente MCP fala pelo endereço do online."""
    import uvicorn
    from fastapi import FastAPI
    from routers import ponte_mcp
    from services.mcp_orcacore import conexao, http
    from mcp import ClientSession
    from mcp.client.streamable_http import streamable_http_client

    online = FastAPI()
    online.include_router(ponte_mcp.router)
    porta = conexao._porta_livre(18900)
    srv = uvicorn.Server(uvicorn.Config(online, host="127.0.0.1", port=porta, log_level="warning"))
    threading.Thread(target=srv.run, daemon=True).start()
    for _ in range(100):
        if srv.started:
            break
        time.sleep(0.05)
    base = f"http://127.0.0.1:{porta}"
    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", True, espera=20, opcoes={"modo": "ponte", "ponte_url": base})
        assert st["estado"] == "ligado", st
        assert st["url_conector"] == f"{base}/ponte/{http.chave()}/mcp"

        async def rodar():
            async with streamable_http_client(st["url_conector"]) as con:
                async with ClientSession(con[0], con[1]) as s:
                    await s.initialize()
                    return {t.name for t in (await s.list_tools()).tools}
        assert ESCRITA <= asyncio.run(asyncio.wait_for(rodar(), 40))
    finally:
        c.desligar()
        srv.should_exit = True


def test_ponte_recusa_endereco_sem_https(banco):
    from services.mcp_orcacore import conexao
    c = conexao.Conexao()
    st = c.ligar(USUARIO, "081", True, espera=5, opcoes={"modo": "ponte", "ponte_url": "http://exemplo.com"})
    assert st["estado"] == "erro" and "https" in st["mensagem"]
    c.desligar()


def test_ponte_sem_computador_responde_503_e_chave_invalida_404():
    from fastapi.testclient import TestClient
    from fastapi import FastAPI
    from routers import ponte_mcp
    app = FastAPI()
    app.include_router(ponte_mcp.router)
    cli = TestClient(app)
    r = cli.post("/ponte/" + "a" * 40 + "/mcp", content=b"{}", headers={"content-type": "application/json"})
    assert r.status_code == 503
    assert cli.get("/ponte/curta/pedidos").status_code == 404


def test_ligar_ao_abrir_so_quando_marcado(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    chamadas = []
    monkeypatch.setattr(conexao.CONEXAO, "ligar", lambda *a, **k: chamadas.append(a))
    conexao.salvar_config({"ligar_ao_abrir": False, "usuario": USUARIO})
    conexao.ligar_ao_abrir()
    conexao.salvar_config({"ligar_ao_abrir": True, "usuario": USUARIO, "projeto": "081", "modo": "ponte"})
    conexao.ligar_ao_abrir()
    for _ in range(50):
        if chamadas:
            break
        time.sleep(0.05)
    assert len(chamadas) == 1 and chamadas[0][0]["user_id"] == "u1" and chamadas[0][1] == "081"


# ── TASK-329: o OrçaCore configura o ngrok (baixa, domínio automático, erros claros) ──

def test_baixar_ngrok_confere_assinatura(banco):
    import io
    import zipfile
    from services.mcp_orcacore import conexao
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("ngrok.exe", b"binario-ngrok")
    urls = []

    def obter(url, timeout=60):
        urls.append(url)
        return buf.getvalue()
    caminho = conexao.baixar_ngrok(obter, verificar=lambda p: True)
    assert open(caminho, "rb").read() == b"binario-ngrok" and caminho.endswith(os.path.join("ferramentas", "ngrok.exe"))
    assert urls[0].startswith("https://bin.equinox.io/") and urls[0].endswith(".zip")
    os.remove(caminho)
    with pytest.raises(conexao.ErroConexao, match="assinatura"):
        conexao.baixar_ngrok(obter, verificar=lambda p: False)
    assert not os.path.exists(caminho) and not os.path.exists(caminho + ".baixando.exe")


def test_ngrok_sem_dominio_usa_o_da_conta_e_guarda(banco, monkeypatch):
    from services.mcp_orcacore import conexao, http
    exe = _exe(banco, "ngrok2.py", "import sys,time\nassert '--url' not in sys.argv, sys.argv\n"
                                   "print('t=1 lvl=info msg=\"started tunnel\" url=https://minha-conta.ngrok-free.app', flush=True)\ntime.sleep(60)\n")
    monkeypatch.setenv("ORCACORE_NGROK", str(exe))
    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", True, espera=20, opcoes={"modo": "ngrok", "ngrok_token": "tok-2", "ngrok_dominio": ""})
        assert st["estado"] == "ligado", st
        assert st["url_conector"] == f"https://minha-conta.ngrok-free.app/mcp/{http.chave()}"
        assert conexao.ler_config()["ngrok_dominio"] == "minha-conta.ngrok-free.app"
    finally:
        c.desligar()


def test_ngrok_erro_de_token_vira_mensagem_clara(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    exe = _exe(banco, "ngrok3.py", "print('t=1 lvl=eror msg=\"failed\" err=\"authentication failed ERR_NGROK_105\"', flush=True)\n")
    monkeypatch.setenv("ORCACORE_NGROK", str(exe))
    c = conexao.Conexao()
    st = c.ligar(USUARIO, "081", True, espera=10, opcoes={"modo": "ngrok", "ngrok_token": "errado"})
    for _ in range(50):
        if c.status()["estado"] == "erro":
            break
        time.sleep(0.1)
    st = c.status()
    assert st["estado"] == "erro" and "authtoken" in st["mensagem"].lower() and "ERR_NGROK" not in st["mensagem"]
    c.desligar()


# ── TASK-330: Cloudflare escolhe entre saída direta e proxy ──

def test_rota_cloudflare_prefere_direto_quando_funciona(banco, monkeypatch):
    from services.mcp_orcacore import conexao
    from services import rede_adaptativa
    monkeypatch.setattr(rede_adaptativa, "_PROXY_ORIGINAL", "http://192.168.100.1:3128")
    assert conexao.rota_cloudflare({}, alcanca=lambda u, p: p == "") == ""
    assert conexao.rota_cloudflare({}, alcanca=lambda u, p: p != "") == "http://192.168.100.1:3128"
    assert conexao.rota_cloudflare({"proxy": "10.0.0.1:8080"}, alcanca=lambda u, p: False) == "http://10.0.0.1:8080"
    monkeypatch.setenv("HTTPS_PROXY", "http://herdado:1")
    assert "HTTPS_PROXY" not in conexao._env_com_proxy("")


# ── TASK-331/332: o pedido do túnel passa pelo OrçaCore (retransmissor local usado como --quick-service) ──

def test_pedir_tunel_rapido_tenta_python_e_depois_curl():
    from services.mcp_orcacore import conexao
    chamadas = []

    def py(url, proxy):
        chamadas.append(("py", url, proxy))
        raise TimeoutError("timed out")

    def curl(url, proxy):
        chamadas.append(("curl", url, proxy))
        return {"success": True, "result": {"id": "t1", "name": "qt", "hostname": "a-b-c.trycloudflare.com", "account_tag": "acc", "secret": "c2Vn"}}
    d = conexao.pedir_tunel_rapido("http://p:1", tentativas=(("python", py), ("curl", curl)))
    assert d["result"]["hostname"] == "a-b-c.trycloudflare.com" and [c[0] for c in chamadas] == ["py", "curl"]
    assert chamadas[0][1] == "https://api.trycloudflare.com/tunnel" and chamadas[1][2] == "http://p:1"
    with pytest.raises(conexao.ErroConexao, match="túnel"):
        conexao.pedir_tunel_rapido("", tentativas=(("python", py),))


def test_cloudflare_pede_o_endereco_pelo_retransmissor(banco, monkeypatch):
    from services.mcp_orcacore import conexao, http
    exe = _exe(banco, "cf_ret.py",
               "import sys,json,time,urllib.request\nargs=sys.argv[1:]\nqs=args[args.index('--quick-service')+1]\n"
               "r=json.loads(urllib.request.urlopen(urllib.request.Request(qs+'/tunnel',data=b'',method='POST'),timeout=10).read())\n"
               "print('INF |  https://'+r['result']['hostname']+'  |', flush=True)\ntime.sleep(60)\n")
    monkeypatch.setenv("ORCACORE_CLOUDFLARED", str(exe))
    resp = {"success": True, "result": {"id": "t", "name": "q", "hostname": "x-y-z.trycloudflare.com", "account_tag": "a", "secret": "s"}}
    monkeypatch.setattr(conexao, "pedir_tunel_rapido", lambda proxy, tentativas=None: resp)
    monkeypatch.setattr(conexao, "rota_cloudflare", lambda c, alcanca=None: "")
    c = conexao.Conexao()
    try:
        st = c.ligar(USUARIO, "081", True, espera=20, opcoes={"modo": "cloudflare"})
        assert st["estado"] == "ligado", st
        assert st["url_conector"] == f"https://x-y-z.trycloudflare.com/mcp/{http.chave()}"
    finally:
        c.desligar()
    assert c._retransmissor is None


def test_retransmissor_devolve_erro_claro(banco):
    import urllib.error
    import urllib.request
    from services.mcp_orcacore import conexao

    def falha(proxy):
        raise conexao.ErroConexao("Não consegui pedir o túnel à Cloudflare (python: timeout).")
    r = conexao.RetransmissorTunel("", pedir=falha)
    try:
        with pytest.raises(urllib.error.HTTPError) as e:
            urllib.request.urlopen(urllib.request.Request(r.url + "/tunnel", data=b"", method="POST"), timeout=5)
        assert e.value.code == 502 and "timeout" in r.erro
    finally:
        r.parar()


# ── TASK-334: ponte com espera longa e erros legíveis ──

def test_ponte_erro_com_id_volta_200_e_a_mensagem():
    import json as _j
    from services.mcp_orcacore import ponte
    r = ponte._erro(504, "demorou", b'{"jsonrpc":"2.0","id":7,"method":"tools/call"}')
    d = _j.loads(r["corpo"])
    assert r["status"] == 200 and d["id"] == 7 and d["error"]["message"] == "demorou"
    assert ponte._erro(503, "x", b"{}")["status"] == 503


def test_ponte_espera_curta_responde_com_id(monkeypatch):
    import json as _j
    from services.mcp_orcacore import ponte
    p = ponte.Ponte()
    chave = "c" * 40
    p._visto[ponte._id_chave(chave)] = time.time()
    r = p.encaminhar(chave, "POST", {"content-type": "application/json"}, b'{"jsonrpc":"2.0","id":3,"method":"tools/call"}', espera=0.2)
    d = _j.loads(r["corpo"])
    assert r["status"] == 200 and d["id"] == 3 and "confira antes de repetir" in d["error"]["message"]
    assert ponte.ESPERA_RESPOSTA >= 120


def test_cliente_ponte_falha_local_vira_erro_legivel(monkeypatch):
    import json as _j
    from services.mcp_orcacore import ponte
    enviados = []

    class Abre:
        def __init__(self, falha):
            self.falha = falha

        def open(self, req, timeout=None):
            if self.falha:
                raise TimeoutError("timed out")
            enviados.append(_j.loads(req.data))

            class R:
                def __enter__(s):
                    return s

                def __exit__(s, *a):
                    return False

                def read(s):
                    return b"{}"
            return R()
    c = ponte.ClientePonte("https://online.exemplo", "k" * 40, "http://127.0.0.1:1/mcp/x")
    c._local, c._rede = Abre(True), Abre(False)
    c._atender({"id": "p1", "metodo": "POST", "cabecalhos": {}, "corpo": '{"jsonrpc":"2.0","id":9,"method":"tools/call"}'})
    corpo = _j.loads(enviados[0]["corpo"])
    assert enviados[0]["status"] == 200 and corpo["id"] == 9 and "timed out" in corpo["error"]["message"]
