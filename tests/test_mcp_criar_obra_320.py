"""TASK-320 — agente MCP cria obra nova (vazia ou cópia), com linhas iniciais e município."""
import json

import pytest

from services.mcp_orcacore import nucleo
from services.mcp_orcacore.nucleo import ErroMCP, Sessao
from test_mcp_orcacore_312 import fonte  # noqa: F401


@pytest.fixture
def grava(fonte, monkeypatch):
    original = fonte.gravar

    def gravar(user, registro):
        if registro["id"] not in fonte.obras:
            fonte.obras[registro["id"]] = {**registro, "dono": user["user_id"]}
            fonte.gravadas += 1
        else:
            original(user, registro)
    monkeypatch.setattr(fonte, "gravar", gravar)
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    return fonte


def _s():
    return Sessao(user={"user_id": "u1", "email": "u1@exemplo.test", "role": "operador"}, projeto="081")


def test_criar_vazia_com_linhas_e_municipio(grava):
    r = nucleo.criar_obra(_s(), "  9101999999  RUA NOVA ", linhas=[{"tabela": "outros", "operacao": "I", "ativo": "12600D"},
                                                                  {"tabela": "outros", "operacao": "I", "ativo": "ESTAI"}],
                          municipio="Caruaru", fonte=grava)
    assert r["nome"] == "9101999999 RUA NOVA" and r["outros"] == 2 and r["cabos"] == 0
    snap = json.loads(grava.obras[r["obra"]]["dados_json"])
    assert snap["projeto_trabalho"]["sap"]["municipio"] == "Caruaru" and [x["ativo"] for x in snap["outros"]["data"]] == ["12600D", "ESTAI"]
    assert grava.obras[r["obra"]]["projeto"] == "081" and grava.obras[r["obra"]]["publica"] is False
    assert nucleo.prever_cava(_s(), r["obra"], fonte=grava)["cavas"] >= 1                     # usa o município guardado
    assert nucleo.criar_obra(_s(), "9101999999 RUA NOVA", fonte=grava)["nome"] == "9101999999 RUA NOVA (2)"


def test_criar_copia_sem_mexer_na_original(grava):
    antes = grava.obras["obra_1"]["dados_json"]
    r = nucleo.criar_obra(_s(), "COPIA", copiar_de="obra_1", fonte=grava)
    assert r["outros"] == 3 and r["obra"] != "obra_1" and grava.obras["obra_1"]["dados_json"] == antes
    nucleo.adicionar_linhas(_s(), r["obra"], "outros", [{"operacao": "I", "ativo": "ESTAI"}], fonte=grava)
    assert grava.obras["obra_1"]["dados_json"] == antes


def test_criar_limites(grava, monkeypatch):
    with pytest.raises(ErroMCP, match="nome"):
        nucleo.criar_obra(_s(), "   ", fonte=grava)
    with pytest.raises(ErroMCP, match="tabela"):
        nucleo.criar_obra(_s(), "X", linhas=[{"operacao": "I", "ativo": "N3"}], fonte=grava)
    with pytest.raises(ErroMCP, match="No máximo"):
        nucleo.criar_obra(_s(), "X", linhas=[{"tabela": "outros", "operacao": "I", "ativo": "N3"}] * 11, fonte=grava)
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA")
    with pytest.raises(ErroMCP, match="escrita"):
        nucleo.criar_obra(_s(), "X", fonte=grava)
