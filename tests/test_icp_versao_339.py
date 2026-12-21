"""TASK-339 — O OrçaCore reconhece a versão da ICP enviada (V1.62 ou V1.63) e preenche com o mapa e o modelo dela."""
from services import icp_mapa, icp_versao
from services.icp_xlsb import XlsbEditor
from test_icp_preencher_266 import montar_xlsb


def _icp(desat_nomes, ce3_der_c15):
    tab = {f"A{i + 2}": n for i, n in enumerate(desat_nomes)}
    return XlsbEditor(montar_xlsb({"TAB-DESAT": tab, "CE-3 DER": {"C15": ce3_der_c15}}, textos=tuple(desat_nomes) + ("X",)))


def _nomes(v):
    return [x["item"] for x in icp_mapa.carregar(v)["desat"]]


def test_reconhece_a_v163_e_a_v162_pelo_conteudo():
    r = icp_versao.detectar(_icp(_nomes("1.63"), 2210005.0))
    assert r["versao"] == "1.63" and r["pontos"]["1.63"] > r["pontos"]["1.62"]
    r = icp_versao.detectar(_icp(_nomes("1.62"), 3430350.0))
    assert r["versao"] == "1.62" and r["pontos"]["1.62"] > r["pontos"]["1.63"]


def test_arquivo_estranho_cai_na_versao_atual_sem_certeza():
    r = icp_versao.detectar(XlsbEditor(montar_xlsb({"X": {"A1": 1.0}})))
    assert r["versao"] == icp_versao.ATUAL and r["exata"] is False


def test_mapa_por_versao():
    v62, v63 = icp_mapa.carregar("1.62"), icp_mapa.carregar("1.63")
    assert "15kVA 3F" in _nomes("1.62") and "15kVA 3F - AL" in _nomes("1.63") and "5kVA - CU" in _nomes("1.63")
    der = lambda d: [i["cod"] for b in d["blocos"] if b["aba"] == "CE-3 DER" for i in b["itens"]]
    assert "2210005" not in der(v62) and "2210005" in der(v63)                    # a V1.63 inseriu o fio de alumínio coberto 10 mm²
    with icp_versao.usar("1.62"):
        assert icp_mapa.carregar() is v62
    assert icp_mapa.carregar() is v63 and icp_versao.ATUAL == "1.63"
