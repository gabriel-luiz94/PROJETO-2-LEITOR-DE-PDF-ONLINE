"""TASK-281: estrutura sem aba pronta dividida (CE_4_TR = CE-4 + TT), religador inteiro como avulso e a aba «Mudanças ICP» do relatório detalhado."""
import io

from services import icp_mapa
from services.exportar_relatorio_xlsx import gerar_relatorio_xlsx
from services.icp_preencher import _ajustar


def _e(ativo, params=None, itens=(), op="I", qtd=1):
    return {"ativo": ativo, "texto": ativo, "params": params or {}, "operacao": op, "qtd": qtd, "filtro": "5.TRAFO", "origem": "OUTROS",
            "itens": [{"operacao": op, "codigo": c, "mdo": "MATERIAL", "qtd": q} for c, q in itens]}


def test_ce4_tr_vira_ce4_mais_tt():
    e = _e("CE_4_TR", {"TRAFO": "30KVA"}, [("2322005", 6), ("3420090", 6), ("210456", 1), ("2448043", 3), ("9999999", 1)])
    partes = icp_mapa.dividir(e, icp_mapa._totais(e, "I"))
    assert [b["aba"] for b, _t in partes] == ["CE-4", "TT"]
    estrutura, trafo = partes[0][1], partes[1][1]
    assert {"2322005", "3420090", "9999999"} <= set(estrutura) and set(trafo) == {"210456", "2448043"}   # o que nenhum bloco tem fica com a estrutura


def test_ce4_tr_sem_trafo_e_em_poste_circular():
    sem = _e("CE_4_TR", {}, [("2322005", 6)])
    assert [b["aba"] for b, _t in icp_mapa.dividir(sem, icp_mapa._totais(sem, "I"))] == ["CE-4"]          # sem código de trafo, o TT não entra
    circ = _e("CE_4_TR", {"POSTE": "111000R"}, [("2322005", 6), ("210446", 1)])
    assert [b["aba"] for b, _t in icp_mapa.dividir(circ, icp_mapa._totais(circ, "I"))] == ["CE-4 R", "TT R"]


def test_estrutura_que_a_icp_tem_pronta_nao_e_dividida():
    e = _e("CE_2_TR", {}, [("2322005", 1)])
    assert icp_mapa.dividir(e, icp_mapa._totais(e, "I")) is None                                       # a ICP tem a aba CE-2 TR
    assert icp_mapa.dividir(_e("N3", {}, [("2322005", 3)]), {}) is None
    for ativo in ("N1_TT", "N3_TT", "B3MT_TT", "CE3U_TR"):                # abas «N1TT-B1TT», «N3-TT B3TT», «CE3U TR»
        assert icp_mapa.dividir(_e(ativo, {}, [("2322005", 1)]), {"2322005": ("M", 1.0)}) is None, ativo


def test_mapear_odi_usa_a_divisao():
    e = _e("CE_4_TR", {"TRAFO": "30KVA"}, [("2322005", 6), ("210456", 1)])
    m = icp_mapa.mapear_odi([e], com_parametros=False)
    assert sorted(b["aba"] for b in m["blocos"]) == ["CE-4", "TT"] and not m["sem_bloco"]
    assert "dividida em CE-4 + TT" in m["linhas"][0]["obs"]


def test_religador_vai_inteiro_como_avulso():
    for ativo, params in (("RL", {}), ("B4MT_RL", {}), ("RL_REAP", {}), ("PARA_RAIO", {"TIPO": "RL"}), ("ATRINT_EQ", {"TIPO": "RL_CU"}), ("ATREXT_EQ", {"TIPO": "RL"})):
        assert icp_mapa.so_avulso(_e(ativo, params)), ativo
    for ativo, params in (("PARA_RAIO", {"TIPO": "PADRAO"}), ("ATRINT_EQ", {"TIPO": "TTN"}), ("N3", {})):
        assert icp_mapa.so_avulso(_e(ativo, params)) is None, ativo
    rl = _e("RL", {}, [("2322005", 3)])
    m = icp_mapa.mapear_odi([rl], com_parametros=False)
    assert m["blocos"] == [] and m["sem_bloco"][0]["motivo"].startswith("obra de religador")
    d = icp_mapa.mapear_odd([_e("RL", {}, [("7927010", 1)], op="R")])
    assert d["linhas"] == [] and d["sem_item"][0]["motivo"].startswith("obra de religador")


def test_parte_do_religador_sai_como_avulso_separado_com_motivo():
    orcado = {"3490080": {"tipo": "M", "qtd": 10.0, "desc": "PORCA"}, "5555": {"tipo": "M", "qtd": 2.0, "desc": "SO DO RL"}}
    lista_icp = [["M", 3490080.0, 4.0, 1600, "PORCA"]]                    # a N3 gera 4; o religador tem mais 6 porcas e o 5555
    reg = []
    final, avulsos, _av, _c = _ajustar(orcado, lista_icp, "ODI", reg, {}, {"3490080": "obra de religador (RL)", "5555": "obra de religador (RL)"},
                                       {"3490080": 6.0, "5555": 2.0})
    assert final[0][2] == 4.0                                            # a linha da ICP fica com a parte da N3
    assert sorted((c, q) for _t, c, q, _ce, _d in avulsos) == [("3490080", 6.0), ("5555", 2.0)]
    assert all(r["motivo"] == "obra de religador (RL)" for r in reg if r["tipo"] == "avulso")


def test_aba_mudancas_icp_no_relatorio_detalhado():
    from openpyxl import load_workbook
    mud = [{"lista": "ODI", "tipo": "avulso", "codigo": "2025151", "desc": "RELIGADOR", "qtd_icp": 0, "qtd_final": 1, "local": "ODI!lista",
            "ativos": "RL ×1", "motivo": "obra de religador (RL)"},
           {"lista": "ODI", "tipo": "estrutura dividida", "codigo": "", "desc": "CE_4_TR", "qtd_icp": None, "qtd_final": 1, "local": "CE-4; TT",
            "ativos": "CE_4_TR", "motivo": "a ICP não tem a estrutura pronta: dividida em CE-4 + TT"}]
    odi = [{"mdo": "MATERIAL", "codigo": "2025151", "desc": "RELIGADOR", "qtd": 1}]
    wb = load_workbook(io.BytesIO(gerar_relatorio_xlsx(odi, [], {}, None, None, mudancas_icp=mud)))
    ws = wb["Mudanças ICP"]
    assert ws.cell(5, 2).value == "estrutura dividida" and ws.cell(6, 3).value == "2025151" and ws.cell(6, 9).value == "obra de religador (RL)"
    assert "Mudanças ICP" not in load_workbook(io.BytesIO(gerar_relatorio_xlsx(odi, [], {}, None, None))).sheetnames   # só quando vem da ICP
