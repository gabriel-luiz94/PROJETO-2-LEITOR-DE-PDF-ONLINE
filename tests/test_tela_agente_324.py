"""TASK-324 — a obra aberta no Resumo ↔ agente (MCP): a tela publica o que está nela (sem salvar) e aplica o que o agente altera."""
import json
import time
import types

import pytest

from services import tela_obra
from services.mcp_orcacore import nucleo

DADOS = {"cabos": [{"operacao": "I", "ativo": "3xA35P(7,94)-13,8kV 40 m", "vinculoEstruturas": [0, 1]}],
         "outros": [{"operacao": "I", "ativo": "12600D, CE3"}, {"operacao": "I", "ativo": "12600D, CE3"}]}


@pytest.fixture
def banco(tmp_path, monkeypatch):
    import database
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "b.db"))
    return tmp_path


def _s(uid="u1", projeto="081"):
    return nucleo.Sessao({"user_id": uid, "email": "e", "role": "admin"}, projeto)


def test_tela_publica_e_agente_le_sem_salvar(banco):
    tela_obra.publicar("u1", "081", "NOTA 1", {"municipio": "CARUARU"}, DADOS)
    r = nucleo.abrir_obra(_s(), "tela")
    assert r["id"] == "tela" and r["nome"] == "NOTA 1"
    texto = json.dumps(r, ensure_ascii=False)
    assert "3xA35P" in texto and "12600D, CE3" in texto
    assert nucleo.abrir_obra(_s(), "obra aberta")                                   # apelido
    o = tela_obra.obra("u1", "081")
    assert json.loads(o["dados_json"])["projeto_trabalho"]["sap"]["municipio"] == "CARUARU"


def test_sem_tela_aberta_ou_outro_projeto_ou_outro_usuario(banco, monkeypatch):
    with pytest.raises(nucleo.ErroMCP, match="não está aberto"):
        nucleo.abrir_obra(_s(), "tela")
    tela_obra.publicar("u1", "081", "", {}, DADOS)
    with pytest.raises(nucleo.ErroMCP, match="projeto 081"):
        nucleo.abrir_obra(_s(projeto="229"), "tela")
    with pytest.raises(nucleo.ErroMCP, match="não está aberto"):
        nucleo.abrir_obra(_s(uid="u2"), "tela")
    agora = time.time()
    monkeypatch.setattr(tela_obra.time, "time", lambda: agora + tela_obra.TELA_ATIVA_S + 5)
    with pytest.raises(nucleo.ErroMCP, match="não está aberto"):
        nucleo.abrir_obra(_s(), "tela")


def test_agente_altera_e_tela_aplica(banco, monkeypatch):
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    gravadas = []
    monkeypatch.setattr("routers.obras.gravar_obra", lambda u, reg: gravadas.append(reg))
    tela_obra.publicar("u1", "081", "NOTA 1", {}, DADOS)
    nucleo.adicionar_linhas(_s(), "tela", "outros", [{"operacao": "I", "ativo": "ESTAI"}])
    assert gravadas == []                                                           # não grava a obra salva
    # o agente já lê a versão nova, antes da tela aplicar
    assert "ESTAI" in json.dumps(nucleo.abrir_obra(_s(), "tela"))
    # enquanto a tela não aplicou, um retrato dela não apaga a alteração
    tela_obra.publicar("u1", "081", "NOTA 1", {}, DADOS)
    p = tela_obra.pendente("u1")
    assert p and [r["ativo"] for r in p["dados"]["outros"]][-1] == "ESTAI"
    tela_obra.aplicado("u1", p["id"], True)
    assert tela_obra.pendente("u1") is None
    novo = dict(DADOS, outros=DADOS["outros"] + [{"operacao": "I", "ativo": "ESTAI"}])
    tela_obra.publicar("u1", "081", "NOTA 1", {}, novo)
    assert "ESTAI" in json.dumps(nucleo.abrir_obra(_s(), "tela"))
    # desfazer do agente também volta na tela
    nucleo.desfazer(_s(), "tela")
    p2 = tela_obra.pendente("u1")
    assert p2 and "ESTAI" not in json.dumps(p2["dados"])


def test_escrita_desligada_nao_altera_tela(banco, monkeypatch):
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA", raising=False)
    tela_obra.publicar("u1", "081", "", {}, DADOS)
    with pytest.raises(nucleo.ErroMCP):
        nucleo.adicionar_linhas(_s(), "tela", "outros", [{"operacao": "I", "ativo": "ESTAI"}])
    assert tela_obra.pendente("u1") is None


def test_dados_invalidos(banco):
    with pytest.raises(tela_obra.ErroTela):
        tela_obra.publicar("u1", "081", "", {}, {"cabos": "x"})


def _req(uid="u1"):
    return types.SimpleNamespace(state=types.SimpleNamespace(user={"user_id": uid, "email": "e", "role": "operador"}))


def test_rotas_so_no_desktop(banco, monkeypatch):
    import config
    from routers import tela
    monkeypatch.setattr(config, "APP_MODE", "server")
    assert tela.ativo(_req()) == {"sincronizar": False}
    assert tela.publicar(tela.Publicacao(projeto="081", dados=DADOS), _req()) == {"ignorado": True}
    assert not tela_obra.tela_ativa("u1")
    monkeypatch.setattr(config, "APP_MODE", "desktop")
    assert tela.ativo(_req())["sincronizar"] is True
    assert tela.publicar(tela.Publicacao(projeto="081", nome="N", dados=DADOS), _req())["versao"] == 1
    assert tela.pendente(_req()) == {"pendente": None}
    assert tela_obra.tela_ativa("u1")


def test_ferramenta_ver_obra_aberta_registrada(monkeypatch):
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA", raising=False)
    from services.mcp_orcacore import servidor
    import asyncio
    app = servidor.criar_servidor(usuario={"user_id": "u1", "email": "e", "role": "admin"}, projeto_padrao="081")
    nomes = {t.name for t in asyncio.run(app.list_tools())}
    assert "ver_obra_aberta" in nomes
