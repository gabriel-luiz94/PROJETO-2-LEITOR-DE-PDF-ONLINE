"""TASK-319 — agente MCP e as regras de vínculo (Tabela de Estruturas): ler, propor (validação + simulação), publicar/desfazer (escrita + admin)."""
import copy

import pytest

from services.mcp_orcacore import nucleo
from services.mcp_orcacore.nucleo import ErroMCP, Sessao
from test_mcp_orcacore_312 import _linha, _obra, fonte  # noqa: F401

CFG = {"versao": 2, "cabos": [], "estruturas": [
    {"padrao": "N1, B1MT", "qtd_cabos": 2, "lados": "IGUAIS", "parametros": "tipocabo", "se_diferem": "BLOQUEAR", "obs": "passante", "ativa": True},
    {"padrao": "N3, B3MT", "qtd_cabos": 1, "lados": "LIVRE", "amarracao": True, "parametros": "tipocabo, cabo", "obs": "fim de linha", "ativa": True}],
    "ordem_maior": ["C", "P", "A"], "scripts": [], "dicionario_cabos": []}


@pytest.fixture
def vinc(fonte, monkeypatch, tmp_path):
    import database
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "v.db"))
    estado = {"cfg": copy.deepcopy(CFG), "salvos": []}
    monkeypatch.setattr(fonte, "vinculo_config", lambda p: (copy.deepcopy(estado["cfg"]), "salva"), raising=False)

    def salvar(p, cfg):
        estado["salvos"].append((p, copy.deepcopy(cfg)))
        estado["cfg"] = copy.deepcopy(cfg)
    monkeypatch.setattr(fonte, "salvar_vinculo", salvar, raising=False)
    monkeypatch.setattr(nucleo, "_auditar_cfg", lambda *a, **k: None)
    _obra(fonte, "obra_3", "OBRA COM N3", [_linha("I", "12600D, N3")])
    return estado


def _s(role="operador"):
    return Sessao(user={"user_id": "u1", "email": "u1@exemplo.test", "role": role}, projeto="081")


SUH = {"padrao": "SUH, SUH_REAP", "qtd_cabos": 2, "lados": "LIVRE", "parametros": "cabo, cabo2", "obs": "chave faca", "ativa": True}


def test_ler_e_qual_regra_vale(fonte, vinc):
    r = nucleo.ler_regras_vinculo(_s(), estrutura="N3", fonte=fonte)
    assert r["total"] == 2 and r["assinatura"] and [x["n"] for x in r["regras"]] == [1, 2]
    assert r["estrutura"]["regra"] == 2 and r["estrutura"]["efeito"]["amarracao"] is True
    nada = nucleo.ler_regras_vinculo(_s(), estrutura="SUH_REAP", fonte=fonte)["estrutura"]
    assert nada["regra"] is None and "não recebe cabo" in nada["obs"]
    assert [x["n"] for x in nucleo.ler_regras_vinculo(_s(), filtro="fim de", fonte=fonte)["regras"]] == [2]


def test_propor_valida_sem_gravar(fonte, vinc):
    r = nucleo.propor_regra_vinculo(_s(), "adicionar", regra=SUH, fonte=fonte)
    assert not r["erros"] and r["mudanca"]["regra"] == 3 and r["mudanca"]["depois"]["padrao"] == "SUH, SUH_REAP"
    assert r["simulacao"]["obras"] == [] and r["simulacao"]["obs"]                          # nenhuma obra tem SUH
    ruim = nucleo.propor_regra_vinculo(_s(), "alterar", numero=2, regra=dict(SUH, lados="TORTO"), fonte=fonte)
    assert ruim["erros"] and "simulacao" not in ruim
    frente = nucleo.propor_regra_vinculo(_s(), "adicionar", numero=1, regra=SUH, fonte=fonte)
    assert "aviso_ordem" in frente
    with pytest.raises(ErroMCP, match="número da regra"):
        nucleo.propor_regra_vinculo(_s(), "remover", numero=9, fonte=fonte)
    assert vinc["salvos"] == []


def test_propor_simula_na_obra_que_tem_a_estrutura(fonte, vinc):
    r = nucleo.propor_regra_vinculo(_s(), "alterar", numero=2, regra=dict(CFG["estruturas"][1], parametros="cabo"), fonte=fonte)
    assert not r["erros"]
    assert [o["obra"] for o in r["simulacao"]["obras"]] == ["obra_3"]
    assert "erro" not in r["simulacao"]["obras"][0]


def test_publicar_e_desfazer(fonte, vinc, monkeypatch):
    assin = nucleo.propor_regra_vinculo(_s(), "adicionar", regra=SUH, fonte=fonte)["assinatura"]
    with pytest.raises(ErroMCP, match="escrita"):
        nucleo.publicar_regra_vinculo(_s("admin"), "adicionar", assin, regra=SUH, fonte=fonte)
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    with pytest.raises(ErroMCP, match="administrador"):
        nucleo.publicar_regra_vinculo(_s(), "adicionar", assin, regra=SUH, fonte=fonte)
    with pytest.raises(ErroMCP, match="mudou desde a prévia"):
        nucleo.publicar_regra_vinculo(_s("admin"), "adicionar", "velha", regra=SUH, fonte=fonte)
    with pytest.raises(ErroMCP, match="desfazer|anterior"):
        nucleo.desfazer_regra_vinculo(_s("admin"), fonte=fonte)
    r = nucleo.publicar_regra_vinculo(_s("admin"), "adicionar", assin, regra=SUH, fonte=fonte)
    assert r["status"] == "ok" and len(vinc["cfg"]["estruturas"]) == 3 and vinc["cfg"]["estruturas"][2]["padrao"] == "SUH, SUH_REAP"
    assert nucleo.ler_regras_vinculo(_s(), estrutura="SUH_REAP", fonte=fonte)["estrutura"]["regra"] == 3
    d = nucleo.desfazer_regra_vinculo(_s("admin"), fonte=fonte)
    assert d["regras"] == 2 and len(vinc["cfg"]["estruturas"]) == 2
    assert len(nucleo.desfazer_regra_vinculo(_s("admin"), fonte=fonte) and vinc["cfg"]["estruturas"]) == 3   # de novo, refaz
