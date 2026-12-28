"""TASK-344: regulador de tensão vai inteiro como avulso na ICP (como o religador) — a ICP não tem aba de regulador."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from services import icp_mapa


def _e(ativo, params=None, itens=(), op="I"):
    return {"ativo": ativo, "texto": ativo, "params": params or {}, "operacao": op, "qtd": 1, "filtro": "6.CHAVE", "origem": "OUTROS",
            "itens": [{"operacao": op, "codigo": c, "mdo": "MATERIAL", "qtd": q} for c, q in itens]}


def test_regulador_e_reaplicacao_vao_inteiros_como_avulso():
    for ativo in ("REGULADOR", "RT", "REGULADOR_REAP", "RT_REAP"):
        motivo = icp_mapa.so_avulso(_e(ativo, {"POSTE": "121500R", "CABO": "S4/0", "CABO2": "S4/0"}))
        assert motivo and "regulador" in motivo, ativo
    assert icp_mapa.so_avulso(_e("N3", {"POSTE": "121500R"})) is None


def test_regulador_nao_cai_em_bloco_de_estrutura():
    reg = _e("REGULADOR", {"POSTE": "121500R", "CABO": "S4/0", "CABO2": "S4/0"}, [("2314003", 6), ("3430150", 6)])
    m = icp_mapa.mapear_odi([reg], com_parametros=False)
    assert m["blocos"] == [] and m["sem_bloco"][0]["motivo"].startswith("obra de regulador")
    d = icp_mapa.mapear_odd([_e("REGULADOR", {"POSTE": "121500R"}, [("1000035", 3)], op="R")])
    assert d["linhas"] == [] and d["sem_item"][0]["motivo"].startswith("obra de regulador")
