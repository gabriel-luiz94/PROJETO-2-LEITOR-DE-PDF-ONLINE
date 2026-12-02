"""TASK-282: LV só onde a base tem código de linha viva (SDEV) · multiplexado é UM cabo (3xPB35(35) = 100 m, não 400 m)."""
import subprocess
from pathlib import Path

from services import anotacao_cabos as ac
from services import exportar_relatorio_xlsx as er
from services import icp_mapa
from services.orcamento_calc import extrair_ativo_cabo

RAIZ = Path(__file__).resolve().parent.parent


def _linha(ativo, componente, codigo, lv):
    return {"ativo": ativo, "componente": componente, "codigo": codigo, "lv": lv, "filtro": "3.ESTRUTURAMT", "desc_codigo": "", "mdo": "MAO-DE-OBRA"}


BASE = [_linha("N3", "N3", "SDEVU3205II", "LV"), _linha("N3", "N3", "SDEMU3205II", "LM"),
        dict(_linha("9400D, DT9/400", "9400D", "SDEMU1004II", "A"), filtro="1.POSTE"),
        dict(_linha("S04", "S04", "SDEVU1434II", "LV"), filtro="2.CONDUTOR"),
        dict(_linha("PB35", "PB35", "SDEMU1405II", "A"), filtro="2.CONDUTOR")]


def test_multiplexado_e_um_cabo_so_na_notacao():
    for t in ("3xPB35 100", "3xPB35(35) 100", "PB35 100", "3XRAMA25(25) 100"):
        itens = ac.interpretar(t)["itens"]
        assert len(itens) == 1 and itens[0]["fases"] == 1 and itens[0]["comprimento"] == 100.0, t
    assert ac.fases_da_linha("3xPB35(35) 100") == 1
    assert ac.fases_da_linha("3xA35P(7,94)-13,8kV 45") == 3                 # os outros cabos continuam com as fases


def test_js_igual_ao_python_no_multiplexado():
    js = (RAIZ / "static" / "anotacao_cabos.js").as_posix()
    prog = ("const A=require('" + js + "');"
            "console.log(JSON.stringify(['3xPB35(35) 100','3xPB70 50','3XRAMA25 10'].map(t=>A.interpretar(t).itens)))")
    out = subprocess.run(["node", "-e", prog], capture_output=True, text=True, check=True).stdout
    import json
    assert json.loads(out) == [ac.interpretar(t)["itens"] for t in ("3xPB35(35) 100", "3xPB70 50", "3XRAMA25 10")]


def test_calculo_nao_multiplica_multiplexado_pelas_fases():
    assert extrair_ativo_cabo({"ativo": "PB35 3 100", "operacao": "I"})["qtd"] == 100.0
    assert extrair_ativo_cabo({"ativo": "PB35 1 100", "operacao": "I", "qtdAtivos": 3})["qtd"] == 100.0       # qtdAtivos salvo antes da correção
    assert extrair_ativo_cabo({"ativo": "S04 3 100", "operacao": "I"})["qtd"] == 300.0


def test_relatorio_so_marca_lv_quem_tem_codigo_lv():
    info = er.secoes_da_base(BASE, "PERNAMBUCO")
    tab = {"cabos": [{"operacao": "*I", "ativo": "3xS04 100"}, {"operacao": "*I", "ativo": "3xPB35(35) 100"}],
           "outros": [{"operacao": "*I", "ativo": "9400D"}, {"operacao": "*I", "ativo": "N3"}, {"operacao": "I", "ativo": "9400D"}]}
    modo = {x["ativo"]: (x["modo"], x["qtd"]) for ls in er.totalizar_tabelas(tab, info).values() for x in ls}
    assert modo["N3"] == ("LV", 1.0) and modo["3xS04"] == ("LV", 100.0)
    assert modo["9400D"] == ("LM", 2.0)                                       # o *I e o I do poste somam numa linha LM
    assert modo["3xPB35(35)"] == ("LM", 100.0)


def test_sem_base_nada_muda():
    tab = {"outros": [{"operacao": "*I", "ativo": "9400D"}]}
    assert [x["modo"] for ls in er.totalizar_tabelas(tab, None).values() for x in ls] == ["LV"]


def test_icp_usa_lv_so_com_codigo_sdev():
    assert icp_mapa.modo("*I", {"itens": [{"codigo": "SDEMU1004II"}]}) == "LM"
    assert icp_mapa.modo("*I", {"itens": [{"codigo": "SDEVU3205II"}]}) == "LV"
    assert icp_mapa.modo("*R") == "LV" and icp_mapa.modo("I", {"itens": [{"codigo": "SDEVU3205II"}]}) == "LM"


def test_remocao_de_cabo_protegido_vai_em_metro_de_linha():
    """TAB-DESAT V1.62: XLPE = (fator × qtd)/1000 de sucata e 3 × qtd de MDO → metro de linha (300 m de cabo = 100 m de linha)."""
    for cabo in ("A35P", "A70P", "A185P"):
        x, q = icp_mapa._cabo_odd({"ativo": cabo, "qtd": 300.0, "fases": 3, "operacao": "R"})
        assert x["item"].startswith("XLPE") and q == 100.0, cabo
    assert icp_mapa._cabo_odd({"ativo": "S04", "qtd": 300.0, "fases": 3, "operacao": "R"})[1] == 0.1          # cabo nu continua em km
    assert icp_mapa._cabo_odd({"ativo": "PB35", "qtd": 100.0, "fases": 1, "operacao": "R"})[1] == 100.0       # multiplexado em metro
