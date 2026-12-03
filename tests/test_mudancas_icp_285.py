"""TASK-285: aba «Mudanças ICP» com VALOR GERADO PELA ICP, VALOR ALTERADO e POR QUÊ em frase simples."""
import io

from openpyxl import load_workbook

from services.exportar_relatorio_xlsx import gerar_relatorio_xlsx, por_que_icp


def _m(tipo, cod, q_icp, q_final, motivo=""):
    return {"lista": "ODI", "tipo": tipo, "codigo": cod, "desc": "X", "qtd_icp": q_icp, "qtd_final": q_final, "mdo": "M", "centro": 1600,
            "motivo": motivo}


def test_colunas_valor_gerado_alterado_e_por_que():
    mud = [_m("linha apagada", "400057", 3, 0, "removido — não faz parte da obra"),
           _m("quantidade corrigida", "3428085", 1, 2, "alterado — a ICP gerou 1"),
           _m("avulso", "2025151", 0, 1, "adicionado — obra de religador")]
    odi = [{"mdo": "MATERIAL", "codigo": "2025151", "desc": "RELIGADOR", "qtd": 1}]
    ws = load_workbook(io.BytesIO(gerar_relatorio_xlsx(odi, [], {}, None, None, mudancas_icp=mud)))["Mudanças ICP"]
    linhas = [[c.value for c in r] for r in ws.iter_rows()]
    assert ["TIPO", "CÓDIGO", "QTD", "CENTRO", "DESCRIÇÃO DO MATERIAL", "VALOR GERADO PELA ICP", "VALOR ALTERADO", "POR QUÊ"] in linhas
    d = {l[1]: l for l in linhas if l[1] in (400057, 3428085, 2025151)}
    assert d[400057][5:7] == [3, 0] and d[3428085][2] == 2 and d[3428085][5:7] == [1, 2] and d[2025151][5:7] == [0, 1]
    assert d[400057][7] == "A ICP inclui este material no padrão dela, mas esta obra não usa."
    assert d[3428085][7] == "A obra usa mais do que o padrão da ICP para este material."
    assert "religador" in d[2025151][7]


def test_frases_simples():
    assert "menos" in por_que_icp(_m("quantidade corrigida", "1", 5, 2))
    assert "repetido" in por_que_icp(_m("linha repetida apagada", "1", 5, 0))
    assert por_que_icp(_m("avulso", "1", 0, 2, "adicionado — item não gerado pela ICP")) == "A obra usa este material, mas nenhuma estrutura da ICP o gera."
    for t in ("linha apagada", "quantidade corrigida", "avulso"):
        f = por_que_icp(_m(t, "1", 1, 2, "x"))
        assert "OrçaCore" not in f and "ativo" not in f.lower() and "parâmetro" not in f.lower()
