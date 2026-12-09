"""TASK-143 — o plugin do nanoCAD entrega a obra ao GridReader instalado (aberto) ou o abre já com ela (fechado)."""
import json
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

import app as appmod
import config
import database
from middleware.auth_middleware import create_jwt_token
from services import janela_desktop, programa_local

RAIZ = Path(__file__).resolve().parent.parent
ENV = json.loads((RAIZ / "plugin_nanocad" / "exemplos" / "Projeto_Rua_das_Flores.obra.json").read_text(encoding="utf-8"))


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "t.db"))
    database.init_db()
    conn = database.get_connection()
    conn.execute("INSERT OR IGNORE INTO projetos (nome, codigo) VALUES ('PERNAMBUCO', '081')")
    conn.commit()
    conn.close()
    monkeypatch.setattr(config, "APP_MODE", "desktop")
    return TestClient(appmod.app)


def cab():
    return {"Authorization": f"Bearer {create_jwt_token('u1', 'u1@x.com', 'operador')}"}


def test_programa_se_apresenta_sem_login(client, monkeypatch):
    j = client.get("/api/plugin/desktop").json()
    assert j["app"] == "GridReader" and j["desktop"] is True
    monkeypatch.setattr(config, "APP_MODE", "server")
    assert client.get("/api/plugin/desktop").json()["desktop"] is False


def test_plugin_antigo_so_com_a_obra_ainda_e_recebido_sem_gravar_no_banco(client, monkeypatch):
    urls = []
    monkeypatch.setattr(janela_desktop, "disponivel", lambda: True)
    monkeypatch.setattr(janela_desktop, "mostrar", lambda url, porta=None: urls.append(url) or True)
    r = client.post("/api/plugin/receber", json={"chave": "C:/obras/rua.dwg", "envelope": ENV})       # sem token: é o plugin
    assert r.status_code == 200 and r.json()["janela"] is True
    assert urls == [r.json()["url"]] and r.json()["url"].startswith("/resumo?plugin_pendente=")
    i = r.json()["id"]
    assert client.get(f"/api/plugin/pendente/{i}").status_code == 401                                 # a janela busca com login
    d = client.get(f"/api/plugin/pendente/{i}", headers=cab()).json()
    assert d["chave"] == "C:/obras/rua.dwg" and d["envelope"]["tipo"] == "obra"
    assert client.get("/api/obras?projeto=081", headers=cab()).json() == []                           # TASK-163: nada no banco


def test_so_no_programa_instalado_e_so_do_proprio_computador(client, monkeypatch):
    monkeypatch.setattr(janela_desktop, "mostrar", lambda url, porta=None: True)
    monkeypatch.setattr(config, "APP_MODE", "server")
    assert client.post("/api/plugin/receber", json={"chave": "a", "envelope": ENV}).status_code == 403
    monkeypatch.setattr(config, "APP_MODE", "desktop")
    remoto = TestClient(appmod.app, client=("192.168.0.9", 50000))
    assert remoto.post("/api/plugin/receber", json={"chave": "a", "envelope": ENV}).status_code == 403
    assert client.post("/api/plugin/receber", json={"chave": "a", "envelope": {"tipo": "modelo"}}).status_code == 400
    assert client.get("/api/plugin/pendente/naoexiste", headers=cab()).status_code == 404


def test_programa_fechado_abre_com_o_arquivo_do_plugin(tmp_path, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path))
    monkeypatch.setenv("GRIDREADER_REGISTRAR", "1")
    programa_local.registrar(8123, "2.2.0")
    reg = json.loads((tmp_path / "OrcamentoNanoCAD" / "programa.json").read_text(encoding="utf-8"))
    assert reg["porta"] == 8123 and reg["versao"] == "2.2.0" and reg["exe"]
    assert "cadsuite_proxy" not in reg
    arq = tmp_path / "obra.json"
    arq.write_text(json.dumps({"chave": "rua.dwg", "envelope": ENV}), encoding="utf-8")
    assert programa_local.ler_argumento(["--abrir-obra", str(arq)]) == str(arq)
    assert programa_local.ler_argumento([f"--abrir-obra={arq}"]) == str(arq)
    i = programa_local.carregar_arquivo(str(arq))
    assert i and programa_local.pegar(i)["chave"] == "rua.dwg" and not arq.exists()      # o arquivo é apagado
    ruim = tmp_path / "ruim.json"
    ruim.write_text("{}", encoding="utf-8")
    assert programa_local.carregar_arquivo(str(ruim)) == ""


def test_executavel_empacotado_anuncia_o_conversor(tmp_path, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path))
    monkeypatch.setattr(programa_local.sys, "frozen", True, raising=False)
    programa_local.registrar(8123, "2.9.7")
    registro = json.loads((tmp_path / "OrcamentoNanoCAD" / "programa.json").read_text(encoding="utf-8"))
    assert registro["cadsuite_proxy"] == 1


def test_app_e_resumo_ligados():
    app_py = (RAIZ / "app.py").read_text(encoding="utf-8")
    assert "programa_local.registrar(port, APP_VERSION)" in app_py and "janela_desktop.vincular(window)" in app_py
    assert "programa_local.url_pendente(_id_obra)" in app_py
    js = (RAIZ / "static" / "resumo.js").read_text(encoding="utf-8")
    assert "plugin_pendente" in js and "/api/plugin/pendente/" in js

def test_resposta_do_cad_precede_a_navegacao_da_janela(monkeypatch):
    import asyncio
    from fastapi import BackgroundTasks
    from starlette.requests import Request
    from starlette.responses import JSONResponse
    from routers import plugin_cad

    ordem = []
    monkeypatch.setattr(config, "APP_MODE", "desktop")
    monkeypatch.setattr(janela_desktop, "disponivel", lambda: True)
    monkeypatch.setattr(janela_desktop, "mostrar", lambda *args: ordem.append("janela"))
    req = Request({"type": "http", "scheme": "http", "method": "POST", "path": "/api/plugin/receber",
                   "headers": [], "query_string": b"", "server": ("localhost", 8000), "client": ("127.0.0.1", 1234)})
    tarefas = BackgroundTasks()
    resposta = plugin_cad.receber_obra(plugin_cad.ReceberPayload(chave="cad", envelope=ENV), req, tarefas)

    async def enviar(evento):
        if evento["type"] == "http.response.body":
            ordem.append("resposta")

    asyncio.run(JSONResponse(resposta, background=tarefas)(req.scope, None, enviar))
    assert ordem == ["resposta", "janela"]


def test_anotacoes_usam_credencial_local_e_confirmacao_do_resumo(client, monkeypatch):
    lote = "37ecfa0871494619846156d41515fd19"
    avisos = []
    monkeypatch.setattr(janela_desktop, "mostrar", lambda url, porta=None, somente_resumo=False:
                        avisos.append((url, somente_resumo)) or True)
    credencial = {"Authorization": "Bearer " + programa_local._chave_anotacoes}
    caminho = "/api/plugin/receber-anotacoes"
    env = dict(ENV, dados={"cabos": [{"entidade": "CABO", "ativo": "CAA 4 A 40 m", "operacao": "I",
                                     "vinculoEstruturas": [0.01]}],
                           "outros": [{"entidade": "0", "ativo": "Nota do poste", "operacao": "*M",
                                       "comentario": True, "bloqueada": True}]})
    payload = {"chave": "desenho.dwg", "lote": lote, "envelope": env}
    assert client.post(caminho, json=payload).status_code == 403
    assert client.post(caminho, json=payload, headers=credencial).json() == {"id": lote}
    assert avisos == [(programa_local.url_pendente(lote), True)]
    pendente = f"/api/plugin/pendente/{lote}"
    assert client.get(pendente).status_code == 401
    d = client.get(pendente, headers=cab()).json()
    assert d["modo"] == "anotacoes" and d["estado"] == "aguardando"
    assert d["envelope"]["dados"]["outros"][0]["congelada"] is True
    assert d["envelope"]["dados"]["outros"][0]["bloqueada"] is True
    assert d["envelope"]["dados"]["cabos"][0]["vinculoEstruturas"] == [0.01]
    confirmar = pendente + "/confirmar-anotacoes?estado=adicionado"
    assert client.post(confirmar).status_code == 401
    assert client.post(confirmar, headers=cab()).status_code == 200
    status = "/api/plugin/status-anotacoes?lote=" + lote
    assert client.get(status).status_code == 403
    assert client.get(status, headers=credencial).json() == {"estado": "adicionado"}
    assert client.post(caminho, json=payload, headers=credencial).json() == {"id": lote}
    assert len(avisos) == 1


def test_acrescimo_no_resumo_preserva_as_linhas_existentes_e_remapeia_o_lote():
    import shutil
    import subprocess

    node = shutil.which("node")
    if not node:
        pytest.skip("Node indisponível")
    fonte = (RAIZ / "static" / "resumo.js").read_text(encoding="utf-8")
    inicio = fonte.index("    function adicionarObraAoProjeto(")
    fim = fonte.index("    /** Acrescenta as linhas da obra com sinal invertido", inicio)
    ini_f = fonte.index("    function congelarFicticias(")                                  # a função da tela que congela o F sem marca (usada ao acrescentar)
    congelar = fonte[ini_f:fonte.index("    function listaOperacao()", ini_f)]
    preparar = """
const assert = require('node:assert/strict');
""" + congelar + """
const antigos = [{ ativo: 'Rua A', qtdAtivos: 9, vinculoEstruturas: [0] }];
const tableStates = { cabos: { data: antigos.slice() }, outros: { data: [{ ativo: 'Poste A' }] } };
const window = {};
let baselineManual, passos = 0;
const pushHistory = () => { passos++; };
const linhasDoSnap = (snap, tipo) => snap[tipo];
const recalcAllQtdAtivos = itens => { itens.forEach(item => item.qtdAtivos = 1); };
const renderTable = () => {}, refreshAllFilters = () => {}, buildAtivoSets = () => {}, buildDataLists = () => {};
"""
    ver = """
const lote = { cabos: [{ ativo: 'Novo cabo', vinculoEstruturas: [0.02, 8], vinculoPostes: [0], bloqueada: true }],
               outros: [{ ativo: 'Anotação do poste B', comentario: true, congelada: true }] };
assert.equal(adicionarObraAoProjeto(lote, true), true);
assert.equal(tableStates.cabos.data[0], antigos[0]);
assert.equal(tableStates.cabos.data[0].qtdAtivos, 9);
assert.deepEqual(tableStates.cabos.data[0].vinculoEstruturas, [0]);
assert.deepEqual(tableStates.cabos.data[1].vinculoEstruturas, [1.02]);
assert.deepEqual(tableStates.cabos.data[1].vinculoPostes, [1]);
assert.equal(tableStates.cabos.data[1].bloqueada, true);
assert.equal(tableStates.outros.data[1].congelada, true);
assert.equal(passos, 1);
"""
    subprocess.run([node, "-e", preparar + fonte[inicio:fim] + ver], check=True, timeout=10)
