"""TASK-284: o cálculo corta a vírgula do nome do cabo («S336,4» → S336); a ICP precisa achar o bloco/item do 336 mesmo assim."""
from services import icp_mapa


def test_s336_acha_bloco_e_item_pelo_texto_ou_pelo_comeco_do_nome():
    for texto in ("S336,4", "CAA336", ""):
        e = {"ativo": "S336", "texto": texto, "qtd": 300.0, "fases": 3, "operacao": "I"}
        m = icp_mapa._cabo_odi(e)
        assert m and "336,4 CAA LINNET" in m["bloco"]["titulo"] and m["valor"] == 0.1, texto
        x, q = icp_mapa._cabo_odd(dict(e, operacao="R"))
        assert x["item"] == "336,4 LINNET CAA" and q == 0.1, texto


def test_cabo_sem_mapeamento_continua_sem():
    assert icp_mapa._cabo_odi({"ativo": "S2/0", "texto": "S2/0", "qtd": 300.0, "fases": 3, "operacao": "I"}) is None
