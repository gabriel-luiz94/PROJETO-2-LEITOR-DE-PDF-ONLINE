"""TASK-326 — edição/vínculo em lote, escritas serializadas, geometria da obra e tela sem recálculo."""
import json
import threading

import pytest

from services import tela_obra
from services.mcp_orcacore import nucleo

DADOS = {"cabos": [{"operacao": "I", "ativo": "3xA35P(7,94)-13,8kV", "_geo": [[0, 0], [40, 0]]},
                   {"operacao": "I", "ativo": "PB35 40 m", "_geo": [[0, 1], [40, 1]]}],
         "outros": [{"operacao": "F", "ativo": "@P1", "_poste": [0, 0]}, {"operacao": "I", "ativo": "12600D, CE3", "_poste": [0, 0]},
                    {"operacao": "F", "ativo": "@P2", "_poste": [40, 0]}, {"operacao": "I", "ativo": "12600D, CE3", "_poste": [40, 0]}]}


@pytest.fixture
def banco(tmp_path, monkeypatch):
    import database
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "b.db"))
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    tela_obra.publicar("u1", "081", "N", {}, DADOS)
    return tmp_path


def _s():
    return nucleo.Sessao({"user_id": "u1", "email": "e", "role": "admin"}, "081")


def test_editar_linhas_em_lote_e_desfazer(banco):
    r = nucleo.editar_linhas(_s(), "tela", [{"id_linha": "C1", "ativo": "3xA35P(7,94)-13,8kV 40 m"}, {"id_linha": "O1", "ativo": "@P1"}])
    assert [e["linha"] for e in r["editadas"]] == ["C1", "O1"]
    assert "40 m" in json.dumps(nucleo.abrir_obra(_s(), "tela"))
    nucleo.desfazer(_s(), "tela")
    assert "40 m" not in json.dumps(tela_obra.pendente("u1")["dados"]["cabos"][0])
    with pytest.raises(nucleo.ErroMCP):
        nucleo.editar_linhas(_s(), "tela", [{"id_linha": "C99", "ativo": "X"}])


def test_vincular_varios_e_geometria(banco):
    g = nucleo.ver_geometria(_s(), "tela", cabos=["C1"])
    c = g["cabos"][0]
    assert c["ponta1"][0]["poste"] == "@P1" and c["ponta2"][0]["poste"] == "@P2" and c["comprimento_desenho"] == 40.0
    assert c["ponta1"][0]["linhas"] == ["O1", "O2"]
    r = nucleo.vincular_varios(_s(), "tela", [{"cabo": "C1", "estruturas": ["O2", "O4"]}])
    assert r["feitos"][0]["depois"] == ["O2", "O4"]


def test_escritas_paralelas_nao_se_perdem(banco):
    erros = []

    def editar(i):
        try:
            nucleo.adicionar_linhas(_s(), "tela", "outros", [{"operacao": "I", "ativo": f"ESTAI"}])
        except Exception as e:  # noqa: BLE001
            erros.append(e)
    ts = [threading.Thread(target=editar, args=(i,)) for i in range(6)]
    [t.start() for t in ts]
    [t.join() for t in ts]
    assert not erros
    assert sum(1 for r in tela_obra.pendente("u1")["dados"]["outros"] if r["ativo"] == "ESTAI") == 6


def test_tela_nao_recalcula(banco, monkeypatch):
    monkeypatch.setattr(nucleo, "_calcular", lambda *a, **k: (_ for _ in ()).throw(AssertionError("não devia calcular")))
    nucleo.editar_linha(_s(), "tela", "C1", ativo="3xA35P(7,94)-13,8kV 40 m")
