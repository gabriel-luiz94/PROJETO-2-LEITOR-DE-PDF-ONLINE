"""TASK-283: bloco de cabo com NBSP no título (CAL 2 AWG AMES) e cabo sem bloco/item próprio — a quantidade sai dos códigos, não da metragem."""
from services import icp_mapa


def test_titulo_com_nbsp_acha_o_bloco_do_w02():
    m = icp_mapa._cabo_odi({"ativo": "W02", "qtd": 300.0, "fases": 3, "operacao": "I"})
    assert m and "AMES" in m["bloco"]["titulo"] and m["valor"] == 0.1 and m["unidade"] == "km de linha"


def test_todos_os_cabos_mapeados_acham_bloco_e_item():
    for cabo, d in icp_mapa.carregar()["cabos"].items():
        for f in d.get("odi", {}):
            assert icp_mapa._cabo_odi({"ativo": cabo, "qtd": 300.0, "fases": 1 if f == "1" else 3, "operacao": "I"}), (cabo, f)
        for f in d.get("odd", {}):
            assert icp_mapa._cabo_odd({"ativo": cabo, "qtd": 300.0, "fases": 1 if f == "1" else 3, "operacao": "R"}), (cabo, f)


def test_cabo_sem_item_proprio_na_desat_nao_usa_a_metragem():
    """W02 (CAL 2 AWG) não tem item na TAB-DESAT: o item escolhido pelos códigos é em km — 300 m não podem virar 300 unidades."""
    e = {"ativo": "W02", "texto": "W02", "qtd": 300.0, "fases": 3, "comprimento": 100.0, "operacao": "R", "origem": "CABOS", "params": {},
         "filtro": "2.CONDUTOR", "itens": [{"codigo": "7912007", "mdo": "MATERIAL", "operacao": "R", "qtd": 32.46},
                                           {"codigo": "SDEMU1401RD", "mdo": "MAO-DE-OBRA", "operacao": "R", "qtd": 32.46}]}
    from services import icp_versao
    with icp_versao.usar("1.62"):                                       # TASK-339: 7912007 é a sucata da V1.62
        linhas = icp_mapa.mapear_odd([e])["linhas"]
    assert linhas and all(l["qtd"] < 1 for l in linhas)
    e["itens"][0]["codigo"] = "7912010"                                 # na V1.63 a mesma sucata é 7912010
    linhas = icp_mapa.mapear_odd([e])["linhas"]
    assert linhas and all(l["qtd"] < 1 for l in linhas)
