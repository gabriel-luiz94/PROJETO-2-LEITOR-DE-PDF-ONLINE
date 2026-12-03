"""TASK-291: a comparação com a ICP no Resultado desfaz o DE-PARA KIM e não soma linha repetida · luminária em poste circular vai para a aba LUMI."""
import json
import os

from services import icp_mapa
from services.icp_preencher import listas_da_icp

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def test_referencia_com_o_codigo_do_orcamento_e_sem_somar_repetido():
    lista = [["M", 2412002.0, 16.0, 1600.0, "CONECTOR 25-95"], ["N", "SDEVU1434RD", 407.6, 1600.0, "RETIRAR"], ["N", "SDEVU1434RD", 407.6, 1600.0, "RETIRAR"]]
    r = {x["codigo"]: x["qtd"] for x in listas_da_icp(lista, {"2412002": "2412001"})}
    assert r == {"2412001": 16.0, "SDEVU1434RD": 407.6}


def test_tela_usa_o_de_para_nos_ativos_de_origem():
    html = open(os.path.join(RAIZ, "static", "resultado_orcamento.html"), encoding="utf-8").read()
    assert "dePara: j.de_para || {}" in html and "volta.get(cod)" in html


def _lumi(poste, cods):
    return {"ativo": "LUMI", "texto": f"LUMI({poste})", "params": {"POSTE": poste}, "qtd": 1.0, "operacao": "I", "origem": "OUTROS", "desc": "REALOCAR LUMINÁRIA",
            "itens": [{"codigo": c, "mdo": m, "operacao": "I", "qtd": q} for c, m, q in cods]}


def test_luminaria_em_poste_circular_vai_para_a_aba_lumi():
    dt = _lumi("12600D", [("2412004", "MATERIAL", 2), ("SDEMU4061LI", "MAO-DE-OBRA", 1), ("3493325", "MATERIAL", 2), ("3480385", "MATERIAL", 2)])
    circ = _lumi("121000R", [("2412004", "MATERIAL", 2), ("SDEMU4061LI", "MAO-DE-OBRA", 1), ("3416115", "MATERIAL", 2), ("3480270", "MATERIAL", 2)])
    r = icp_mapa.mapear_odi([dt, circ, dict(circ)])
    bl = [b for b in r["blocos"] if b["aba"] == "LUMI"]
    assert len(bl) == 1 and bl[0]["celulas"][0]["valor"] == 3.0
    assert not any("LUMI" in s["ativo"] for s in r["sem_bloco"])
    obs = " ".join(l["obs"] for l in r["linhas"] if l["parametros"] == "poste=121000R")
    assert "ajuste à mão" in obs
