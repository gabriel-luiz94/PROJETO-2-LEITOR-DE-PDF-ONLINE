"""TASK-323 — o agente pede ao plugin do nanoCAD que leia um DWG: fila de pedidos, rotas do plugin e ferramentas MCP."""
import json
import threading
import time
import types

import pytest

from services import pedidos_plugin

ENVELOPE = {"formato": "leitor-obra", "versao": 1, "tipo": "obra", "nome": "NOTA 1 (nanoCAD)", "projeto": "081",
            "dados": {"cabos": [{"operacao": "I", "ativo": "3xA35P(7,94)-13,8kV 40 m", "vinculoEstruturas": [0, 1]}],
                      "outros": [{"operacao": "I", "ativo": "12600D, CE3", "entidade": "0"}, {"operacao": "I", "ativo": "12600D, CE3", "entidade": "0"},
                                 {"operacao": "F", "ativo": "12300D, CE1"}]}}


@pytest.fixture
def banco(tmp_path, monkeypatch):
    import database
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "b.db"))
    pedidos_plugin._vistos.clear()
    return tmp_path


def test_fila_pega_um_de_cada_vez_e_so_do_usuario(banco):
    p = pedidos_plugin.criar("u1", "081", {"arquivo": "C:/a.dwg"})
    assert p["estado"] == "pendente"
    assert pedidos_plugin.proximo("u2") is None                                       # outro usuário não vê
    q = pedidos_plugin.proximo("u1")
    assert q["id"] == p["id"] and q["estado"] == "lendo" and q["parametros"]["arquivo"] == "C:/a.dwg"
    assert pedidos_plugin.proximo("u1") is None                                       # não entrega duas vezes
    assert pedidos_plugin.plugin_ativo("u1") and not pedidos_plugin.plugin_ativo("u3")              # u3 nunca consultou
    with pytest.raises(pedidos_plugin.ErroPedido):
        pedidos_plugin.obter(p["id"], "u2")


def test_limite_de_pedidos_abertos_e_vencimento(banco, monkeypatch):
    for _ in range(3):
        pedidos_plugin.criar("u1", "081", {})
    with pytest.raises(pedidos_plugin.ErroPedido, match="esperando"):
        pedidos_plugin.criar("u1", "081", {})
    agora = time.time()
    monkeypatch.setattr(pedidos_plugin.time, "time", lambda: agora + pedidos_plugin.VALIDADE_PENDENTE_S + 5)
    v = pedidos_plugin.obter(1, "u1")
    assert v["estado"] == "erro" and "pegou o pedido" in v["resultado"]["mensagem"]


def test_gravar_obra_do_plugin_mantem_vinculos_e_congela_F(banco):
    p = pedidos_plugin.criar("u1", "081", {"arquivo": "C:/a.dwg", "nome": "NOTA 9101575771"})
    gravadas = []
    r = pedidos_plugin.gravar_obra_do_plugin({"user_id": "u1"}, p, dict(ENVELOPE, projeto="999"), gravar=lambda u, reg: gravadas.append(reg))
    assert r["nome"] == "NOTA 9101575771" and r["cabos"] == 1 and r["outros"] == 3
    reg = gravadas[0]
    assert reg["projeto"] == "081" and reg["publica"] is False and reg["id"] == r["obra"]
    dados = json.loads(reg["dados_json"])
    assert dados["cabos"]["data"][0]["vinculoEstruturas"] == [0, 1]
    assert dados["outros"]["data"][2]["congelada"] is True                            # F fictício fica fora do orçamento


def _req(uid="u1"):
    return types.SimpleNamespace(state=types.SimpleNamespace(user={"user_id": uid, "email": "e", "role": "admin"}))


def test_rotas_do_plugin(banco, monkeypatch):
    from fastapi import HTTPException
    from routers import plugin_cad
    gravadas = []
    monkeypatch.setattr(pedidos_plugin, "gravar_obra_do_plugin",
                        lambda user, pedido, env, gravar=None: (gravadas.append(env), {"obra": "obra_x", "nome": "N", "cabos": 1, "outros": 3})[1])
    assert plugin_cad.proximo_pedido(_req())["pedido"] is None
    p = pedidos_plugin.criar("u1", "081", {"arquivo": "C:/a.dwg", "cercas": True})
    got = plugin_cad.proximo_pedido(_req())["pedido"]
    assert got["id"] == p["id"] and got["arquivo"] == "C:/a.dwg" and got["cercas"] is True and got["projeto"] == "081"
    r = plugin_cad.resultado_pedido(p["id"], plugin_cad.RespostaPedido(ok=True, obra=ENVELOPE, resumo="2 postes"), _req())
    assert r["estado"] == "concluido" and r["resultado"]["obra"] == "obra_x" and gravadas
    with pytest.raises(HTTPException) as e:                                            # já concluído
        plugin_cad.resultado_pedido(p["id"], plugin_cad.RespostaPedido(ok=False, mensagem="x"), _req())
    assert e.value.status_code == 409
    p2 = pedidos_plugin.criar("u1", "081", {})
    plugin_cad.proximo_pedido(_req())
    r2 = plugin_cad.resultado_pedido(p2["id"], plugin_cad.RespostaPedido(ok=False, mensagem="DXF ilegível"), _req())
    assert r2["estado"] == "erro" and r2["resultado"]["mensagem"] == "DXF ilegível"
    with pytest.raises(HTTPException) as e:
        plugin_cad.proximo_pedido(types.SimpleNamespace(state=types.SimpleNamespace(user=None)))
    assert e.value.status_code == 401


def test_ferramenta_mcp_pede_e_espera_o_plugin(banco, monkeypatch, tmp_path):
    from services.mcp_orcacore import nucleo
    from services.mcp_orcacore.nucleo import ErroMCP, Sessao
    s = Sessao(user={"user_id": "u1", "email": "e", "role": "operador"}, projeto="081")
    dwg = tmp_path / "NOTA.dwg"
    dwg.write_bytes(b"x")
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA", raising=False)
    with pytest.raises(ErroMCP, match="escrita"):
        nucleo.ler_desenho_no_plugin(s, str(dwg))
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    with pytest.raises(ErroMCP, match=".dwg ou .dxf"):
        nucleo.ler_desenho_no_plugin(s, str(tmp_path / "a.pdf"))
    with pytest.raises(ErroMCP, match="não encontrado"):
        nucleo.ler_desenho_no_plugin(s, str(tmp_path / "nao.dwg"))
    with pytest.raises(ErroMCP, match="não está conectado"):
        nucleo.ler_desenho_no_plugin(s, str(dwg))

    pedidos_plugin.plugin_visto("u1")

    def plugin_falso():                                                                # pega o pedido e responde como o plugin
        for _ in range(50):
            p = pedidos_plugin.proximo("u1")
            if p:
                assert p["parametros"]["cercas"] is True and p["parametros"]["arquivo"] == str(dwg)
                pedidos_plugin.concluir(p["id"], "u1", {"obra": "obra_9", "nome": "NOTA", "cabos": 2, "outros": 4, "resumo": "ok"}, True)
                return
            time.sleep(0.1)
    t = threading.Thread(target=plugin_falso)
    t.start()
    r = nucleo.ler_desenho_no_plugin(s, str(dwg), espera=10)
    t.join()
    assert r["estado"] == "concluido" and r["obra"] == "obra_9" and r["cabos"] == 2
    assert nucleo.ver_pedido_plugin(s, r["pedido"], espera=0)["obra"] == "obra_9"
    p = pedidos_plugin.criar("u1", "081", {"arquivo": str(dwg)})
    assert nucleo.ver_pedido_plugin(s, p["id"], espera=0)["estado"] == "pendente"


def test_F_criado_pelo_agente_nasce_congelado():
    from services.mcp_orcacore import nucleo
    assert nucleo._linha_nova("outros", "F", "12300D, CE1")["congelada"] is True
    assert "congelada" not in nucleo._linha_nova("outros", "I", "12300D, CE1")
