"""TASK-292: um Gerar Material de teste (encaixe na DESAT2) que colou uma lista mais longa não pode deixar o fim dela na ODD — o Gerar Material seguinte
limpa também o que este preenchimento colou (antes sobrava uma linha solta depois das linhas em branco)."""
from services.icp_macros import ICPSimulada
from services.icp_xlsb import XlsbEditor
from test_icp_preencher_266 import mini_icp


def _linha(cod):
    return ["N", cod, 1.0, 1000.0, "DESC " + cod]


def test_gerar_odd_limpa_a_lista_mais_longa_colada_antes(monkeypatch):
    icp = ICPSimulada(mini_icp())
    monkeypatch.setattr(icp, "_local_escolhido", lambda botao: True)
    respostas = iter([[_linha(c) for c in ("A", "B", "C", "D", "E")], [_linha(c) for c in ("A", "B")]])
    monkeypatch.setattr(icp, "_linhas_filtradas", lambda aba: ([["TIPO", "CÓDIGO", "QTD", "CENTRO", "DESC"]], next(respostas)))
    assert len(icp.gerar_odd()) == 5
    assert len(icp.gerar_odd()) == 2
    ed = XlsbEditor(icp.ed.salvar())
    cods = sorted((r + 1, v) for (r, c), v in ed.valores("ODD", ate=40, colunas={3}).items() if r >= 10)
    assert cods == [(11, "A"), (12, "B")]
