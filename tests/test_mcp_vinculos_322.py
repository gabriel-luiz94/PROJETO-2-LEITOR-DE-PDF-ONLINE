"""TASK-322 — agente MCP analisa e faz o vínculo cabo ↔ estrutura da obra (manual e automático)."""
import json

import pytest

from services.autonomo.pipeline import Contexto
from services.autonomo.totalizadora import REGRA_PADRAO
from services.mcp_orcacore import nucleo
from services.mcp_orcacore.nucleo import ErroMCP, Sessao
from test_mcp_orcacore_312 import BASE, _obra, fonte  # noqa: F401

CFG = {"versao": 2, "cabos": [], "ordem_maior": ["C", "P", "A"], "scripts": [], "dicionario_cabos": [], "estruturas": [
    {"padrao": "N3, CE3", "qtd_cabos": 1, "lados": "LIVRE", "amarracao": True, "parametros": "cabo", "ativa": True},
    {"padrao": "N1", "qtd_cabos": 2, "lados": "IGUAIS", "parametros": "cabo", "ativa": True}]}


@pytest.fixture
def obra_vao(fonte, monkeypatch):
    monkeypatch.setattr(fonte, "contexto", lambda p, u: Contexto(projeto_codigo=p, projeto_nome="PERNAMBUCO", user_id=u,
                                                                 regras_conversao=[dict(REGRA_PADRAO)], base_orcamento=BASE, vinculacao_cfg=CFG))
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    _obra(fonte, "vao", "VAO", [{"entidade": "0", "operacao": "I", "ativo": "12600D, N3"},
                               {"entidade": "0", "operacao": "I", "ativo": "12600D, N1, N3"},
                               {"entidade": "0", "operacao": "R", "ativo": "12600D, N3"}],
          cabos=[{"operacao": "I", "ativo": "3xA35P(7,94)-13,8kV 40 m"}, {"operacao": "I", "ativo": "3xA35P(7,94)-13,8kV 30 m"}])
    return fonte


def _s():
    return Sessao(user={"user_id": "u1", "email": "u1@exemplo.test", "role": "operador"}, projeto="081")


def test_analisar_mostra_pendencias(obra_vao):
    r = nucleo.analisar_vinculos(_s(), "vao", fonte=obra_vao)
    assert {c["id"]: c["estado"] for c in r["cabos"]} == {"C1": "sem cabo", "C2": "sem cabo"}
    ests = {e["id"]: e for e in r["estruturas"]}
    assert set(ests) == {"O1", "O2", "O2.2"}                                                   # linha de retirada não entra; O2 = N1, O2.2 = N3
    assert ests["O2"]["estrutura"] == "N1" and ests["O2.2"]["estrutura"] == "N3" and ests["O1"]["regra_vinculo"] == 1
    assert set(r["pendentes"]["estruturas"]) == {"O1", "O2", "O2.2"}


def test_vincular_acrescentar_remover_e_desfazer(obra_vao):
    r = nucleo.vincular(_s(), "vao", "C1", ["O1", "O2.2"], fonte=obra_vao)
    assert r["depois"] == ["O1", "O2.2"] and r["cabos"][0]["estado"] == "ok" and r["cabos"][0]["liga_em"] == ["O1", "O2.2"]
    est = {e["id"]: e for e in r["estruturas"]}
    assert est["O1"]["estado"] == "ok" and est["O1"]["cabos"] == ["C1"] and est["O1"].get("parametros_recebidos")
    snap = json.loads(obra_vao.obras["vao"]["dados_json"])
    assert snap["cabos"]["data"][0]["vinculoEstruturas"] == [0, 1.01]                          # mesmo formato da tela
    r2 = nucleo.vincular(_s(), "vao", "C2", ["O2"], modo="acrescentar", fonte=obra_vao)
    assert r2["depois"] == ["O2"] and {e["id"]: e["estado"] for e in r2["estruturas"]}["O2"] == "incompleto"   # N1 precisa de 2
    r3 = nucleo.vincular(_s(), "vao", "C1", ["O1"], modo="remover", fonte=obra_vao)
    assert r3["depois"] == ["O2.2"]
    nucleo.desfazer(_s(), "vao", fonte=obra_vao)
    assert json.loads(obra_vao.obras["vao"]["dados_json"])["cabos"]["data"][0]["vinculoEstruturas"] == [0, 1.01]


def test_vincular_recusa_o_que_nao_existe(obra_vao, monkeypatch):
    with pytest.raises(ErroMCP, match="não é uma estrutura"):
        nucleo.vincular(_s(), "vao", "C1", ["O3"], fonte=obra_vao)                            # linha de retirada
    with pytest.raises(ErroMCP, match="não é uma estrutura"):
        nucleo.vincular(_s(), "vao", "C1", ["O1.2"], fonte=obra_vao)                          # O1 só tem uma estrutura
    with pytest.raises(ErroMCP, match="inválida"):
        nucleo.vincular(_s(), "vao", "C1", ["X1"], fonte=obra_vao)
    with pytest.raises(ErroMCP, match="não existe"):
        nucleo.vincular(_s(), "vao", "C9", ["O1"], fonte=obra_vao)
    with pytest.raises(ErroMCP, match="C<n>"):
        nucleo.vincular(_s(), "vao", "O1", ["O1"], fonte=obra_vao)
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA")
    with pytest.raises(ErroMCP, match="escrita"):
        nucleo.vincular(_s(), "vao", "C1", ["O1"], fonte=obra_vao)


def test_vincular_automaticamente_sem_coordenadas_nao_grava(obra_vao):
    antes = obra_vao.gravadas
    r = nucleo.vincular_automaticamente(_s(), "vao", fonte=obra_vao)
    assert r["gravado"] is False and r["vinculados"] == 0 and obra_vao.gravadas == antes
