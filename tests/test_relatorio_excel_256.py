"""TASK-256 — Excel do Resultado com o relatório completo: entidades do cálculo, onde cada ativo entra na ICP V1.62 e as abas do arquivo."""
import io

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

import database
from middleware.auth_middleware import create_jwt_token
from services import icp_mapa as im
from services import orcamento_calc as calc
from services.exportar_relatorio_xlsx import gerar_relatorio_xlsx, totalizar_tabelas


def L(ativo, comp="", cod="", fi=1.0, mdo="MATERIAL", **k):
    r = {"ativo": ativo, "desc_ativo": "d " + (comp or ativo), "componente": comp, "projeto": "", "mdo": mdo, "codigo": cod, "desc_codigo": f"d {cod}",
         "fator_i": fi, "fator_r": fi, "filtro": "3.ESTRUTURAMT", "origem": "", "lv": "A"}
    r.update(k)
    return r


BASE = [L("N1=N1(tipo)"), L("N1(tipo=C)", "N1C_", "k1c"), L("N1(tipo=D)", "N1D_", "k1d"),
        L("N2=N2(tipo)"), L("N2(tipo=C)", "N2C_", "k2c"), L("T3", "T3_", "t3"),
        L("N1C:=N1(C) + 2*N2(C)"), L("S04", "S04_", "cabo", fi=0.5, filtro="2.CONDUTOR")]


def ent(ativo, op, itens, params=None, qtd=1.0, filtro="3.ESTRUTURAMT", **k):
    e = {"ativo": ativo, "texto": ativo, "params": params or {}, "desc": "", "qtd": qtd, "operacao": op, "origem": "OUTROS", "filtro": filtro,
         "itens": [{"codigo": c, "mdo": "MATERIAL" if c[:1].isdigit() else "MAO-DE-OBRA", "operacao": "R" if op.lstrip("*") == "R" else "I", "qtd": q}
                   for c, q in itens.items()]}
    e.update(k)
    return e


N1_LV = ent("N1", "*I", {"SDEVU3203II": 1, "3340014": 1, "2314003": 3, "3428086": 3, "2200001": 0.27, "2278000": 0.12, "3480305": 2, "3493315": 4},
            {"POSTE": "12600D", "CABO": "S04"})
POSTE = ent("12600D", "I", {"3300082": 1, "SDEMU1004II": 1, "SDETU5011SI": 1}, {"FASES": "TRI"}, filtro="1.POSTE")


# ── cálculo: entidades ──
def test_entidades_nao_mudam_o_resultado_e_trazem_os_codigos():
    cabos, outros = [{"ativo": "S04 3 100", "operacao": "*I"}], [{"ativo": "2-N1C", "operacao": "I"}, {"ativo": "1-T3", "operacao": "R"}]
    sem = calc.processar_calculo(cabos, outros, "", BASE)
    com = calc.processar_calculo(cabos, outros, "", BASE, com_entidades=True)
    assert "entidades" not in sem and com["resultado"] == sem["resultado"]
    e = {x["ativo"]: x for x in com["entidades"]}
    assert set(e) == {"S04", "N1C", "T3"}
    assert {(i["codigo"], i["qtd"]) for i in e["N1C"]["itens"]} == {("k1c", 2.0), ("k2c", 4.0)}     # o composto leva os itens dos ativos que chama
    assert e["S04"]["fases"] == 3.0 and e["S04"]["comprimento"] == 100.0 and e["S04"]["itens"][0]["qtd"] == 150.0
    assert e["T3"]["itens"][0]["operacao"] == "R"
    total = {}
    for x in com["entidades"]:
        for i in x["itens"]:
            total[(i["codigo"], i["operacao"])] = total.get((i["codigo"], i["operacao"]), 0) + i["qtd"]
    assert total == {(r["codigo"], r["operacao"]): r["total"] for r in com["resultado"]}


def test_entidade_com_parametros_resolvidos():
    r = calc.processar_calculo([], [{"ativo": "1-N1(C)", "operacao": "I"}], "", BASE, com_entidades=True)
    assert r["entidades"][0]["params"] == {"TIPO": "C"} and r["entidades"][0]["texto"] == "N1(C)"


# ── ICP: ODI ──
def bloco(mapa, aba):
    return next(b for b in mapa["blocos"] if b["aba"] == aba)


def test_n1_linha_viva_isoladores_no_fator():
    m = im.mapear_odi([N1_LV])
    b = bloco(m, "N1")
    assert b["celulas"] == [{"celula": "A4", "valor": 1.0}]
    assert [(a["celula"], a["valor"]) for a in b["ajustes"]] == [("G12", 3.0)]     # a ICP deixa o isolador para o projetista; LV já é o padrão
    assert not b["avisos"] and not b["avulsos"]
    assert m["linhas"][0]["modo"] == "LV" and m["linhas"][0]["parametros"] == "poste=12600D, cabo=S04"
    assert im.mapear_odi([N1_LV], com_parametros=False)["linhas"][0]["parametros"] == ""


def test_n1_linha_morta_troca_a_mao_de_obra():
    lm = ent("N1", "I", {"SDEMU3203II": 1, "3340014": 1, "3480305": 2, "3493315": 4}, {"POSTE": "12600D"})
    b = bloco(im.mapear_odi([lm]), "N1")
    assert ("G19", 1.0) in [(a["celula"], a["valor"]) for a in b["ajustes"]] and ("G20", "") in [(a["celula"], a["valor"]) for a in b["ajustes"]]


def test_poste_cobertura_e_distribuicao():
    b = bloco(im.mapear_odi([POSTE]), "PT DT")
    assert b["titulo"] == "12/600 - DT CONC" and b["celulas"] == [{"celula": "A32", "valor": 1.0}]
    assert [(a["celula"], a["valor"]) for a in b["ajustes"]] == [("G36", "")]        # a ICP põe cobertura de LV no poste mesmo em LM
    assert any("SDETU5011SI" in a and "calcula sozinha" in a for a in b["avisos"]) and not b["avulsos"]


def test_nome_desempata_blocos_parecidos():
    n4 = ent("N4", "I", {"3420090": 6, "3423030": 6, "3486040": 6, "2322005": 6, "SDEMU3206II": 1, "3340014": 2, "3490080": 4, "2314003": 3, "3428086": 3,
                         "2200001": 0.27, "2278000": 0.12, "3430140": 6, "2401005": 3, "3493315": 6, "3480330": 4}, {"POSTE": "11600D"})
    assert im.mapear_odi([n4])["linhas"][0]["aba"] == "N4"                         # só pelos códigos daria "N3 FIBRA"
    assert im.nomes_preferidos({"ativo": "N3", "params": {"POSTE": "111000R"}})[0] == "N3R"
    assert im.nomes_preferidos({"ativo": "N3", "params": {"POSTE": "9600F"}})[0] == "N3FIBRA"


def test_fator_travado_vira_aviso():
    fim = next(b for b in im.carregar()["blocos"] if b["aba"] == "CE-3 FIM")
    itens = {i["cod"]: i["g"] for i in fim["itens"] if isinstance(i["g"], float) and i["d"] == "GxA"}     # o que o bloco já dá…
    ce3 = ent("CE_3", "I", dict(itens, **{"3428085": 1}), {"POSTE": "11600D"})                         # …mais o 3428085, cujo fator é travado
    b = im.mapear_odi([ce3])["blocos"][0]
    assert b["aba"].startswith("CE-3")                                               # aba que começa com o nome do ativo
    assert any("travado" in a and "3428085" in a for a in b["avisos"])                # G13 é travado nas abas CE-3: avisa, não manda editar
    assert "G13" not in [a["celula"] for a in b["ajustes"]]


def test_cabos_em_km_e_em_metro():
    s04 = ent("S04", "*I", {"2202040": 32.05, "SDEVU1434II": 30.82}, qtd=360.0, filtro="2.CONDUTOR", origem="CABOS", fases=3.0, comprimento=120.0)
    a35 = ent("A35P", "I", {"2212022": 468, "SDEMU1402II": 450}, qtd=450.0, filtro="2.CONDUTOR", origem="CABOS", fases=3.0, comprimento=150.0)
    m = im.mapear_odi([s04, a35])
    assert bloco(m, "CABO NU")["celulas"] == [{"celula": "A5", "valor": 0.12}]       # LV = linha de baixo do título; km de linha
    sp = bloco(m, "CABO SPACE")
    assert sp["celulas"] == [{"celula": "A4", "valor": 150.0}] and any("3426163" in a for a in sp["avisos"])
    assert {x["ativo"]: x["qtd"] for x in m["linhas"]} == {"S04": 120.0, "A35P": 150.0}


# ── ICP: ODD ──
def test_desat2():
    assert im.altura_do_poste("12600D") == 12 and im.altura_do_poste("111000R") == 11 and im.altura_do_poste("75150F") == 7.5 and im.altura_do_poste("N1") is None
    so_sucata = im.mapear_odd([ent("14600D", "R", {"7930005": 1}, filtro="1.POSTE")])["linhas"][0]
    assert so_sucata["item"] == "PT_DT_14 METROS OU SUP"                              # mesmos códigos nos 3 itens de poste DT: a altura desempata
    r = im.mapear_odd([ent("12600D", "R", {"7930005": 1, "SDEMU1004RD": 1}, filtro="1.POSTE"),
                       ent("PB35", "R", {"7912005": 26.68, "SDEMU1405RD": 40}, qtd=40.0, origem="CABOS", fases=1.0, comprimento=40.0),
                       ent("N1", "*R", {"7927009": 6, "SDEVU3203RD": 2}, qtd=2.0)])
    linhas = {x["item"]: x for x in r["linhas"]}
    assert (linhas["PT_DT_9 A 14 METROS"]["categoria"], linhas["PT_DT_9 A 14 METROS"]["qtd"], linhas["PT_DT_9 A 14 METROS"]["modo"]) == ("POSTE_DT", 1.0, "LM")
    assert linhas["3X1X35+35 RC NI"]["qtd"] == 40.0                                 # multiplexado: a DESAT2 recebe metros
    assert (linhas["N1"]["tipo"], linhas["N1"]["qtd"], linhas["N1"]["modo"]) == ("ESTRUTURA", 2.0, "LV")
    assert not r["sem_item"]


# ── Excel ──
ODI = [{"mdo": "M", "codigo": "3300082", "desc": "POSTE", "qtd": 1}, {"mdo": "N", "codigo": "SDEMU1004II", "desc": "INSTALAR POSTE", "qtd": 1},
       {"mdo": "N", "codigo": "SDETU5011SI", "desc": "DISTRIBUICAO", "qtd": 1}]
ODD = [{"mdo": "M", "codigo": "7930005", "desc": "SUCATA", "qtd": 1}]
CALC = {"entidades": [POSTE, ent("12600D", "R", {"7930005": 1}, filtro="1.POSTE")], "nao_encontrados": ["XYZ", "12600D CE4"], "avisos": []}


def abrir(b):
    return load_workbook(io.BytesIO(b))


TABELAS = {"cabos": [{"operacao": "I", "ativo": "3xA35P(7,94)-13,8kV 50 m"}, {"operacao": "*I", "ativo": "3xA35P(7,94)-13,8kV 60 m"},
                      {"operacao": "M", "ativo": "3xC35-13,8kV 80 m"}, {"operacao": "*M", "ativo": "3xC25-13,8kV 60 m"},
                      {"operacao": "R", "ativo": "3xS04-13,8kV 30 m"}],
           "outros": [{"operacao": "I", "ativo": "12600D, CE4, FLABIT"}, {"operacao": "M", "ativo": "LD"}, {"operacao": "M", "ativo": "11600D, N1"},
                      {"operacao": "*I", "ativo": "12600D CE4, FLBIT, IT-R"}, {"operacao": "*I", "ativo": "12600 CE2, FLABIT, IT-R"},
                      {"operacao": "R", "ativo": "12400D"}, {"operacao": "F", "ativo": "N3"}]}


def test_relatorio_odi_totaliza_as_tabelas_como_digitadas():
    t = totalizar_tabelas(TABELAS)
    assert [(x["ativo"], x["qtd"], x["modo"]) for x in t["CABOS MT"]] == [("3xA35P(7,94)-13,8kV", 50, "LM"), ("3xA35P(7,94)-13,8kV", 60, "LV")]
    assert [(x["ativo"], x["qtd"], x["modo"], x["obs"]) for x in t["CABOS REAPLICADOS"]] == [
        ("3xC35-13,8kV", 80, "LM", "CABO REAPLICADO"), ("3xC25-13,8kV", 60, "LV", "CABO REAPLICADO")]
    outros = {(x["ativo"], x["modo"], x["obs"]): x["qtd"] for sec, ls in t.items() if not sec.startswith("CABOS") for x in ls}
    assert outros == {("12600D", "LM", ""): 1, ("CE4", "LM", ""): 1, ("FLABIT", "LM", ""): 1,
                      ("LD", "LM", "ITEM REAPLICADO"): 1, ("N1", "LM", "ITEM REAPLICADO"): 1,          # poste em linha M não conta (como no cálculo)
                      ("12600D CE4", "LV", ""): 1, ("FLBIT", "LV", ""): 1, ("IT-R", "LV", ""): 2,       # separados como o cálculo separa: sem vírgula é um item só
                      ("CE2", "LV", ""): 12600, ("FLABIT", "LV", ""): 1}
    assert [x["ativo"] for x in t["POSTES"]] == ["12600D"]                                    # poste sem base: reconhecido pela notação compacta


def test_abas_e_relatorios():
    cab = {"titulo": "OBRA X", "nota": "5040035", "bairro": "VASCO DA GAMA", "area": "URBANO", "id_investimento": "INV-1"}
    wb = abrir(gerar_relatorio_xlsx(ODI, ODD, cab, CALC, tabelas=TABELAS))
    assert wb.sheetnames == ["Título", "ODI", "ODD", "Relatório ODI", "Relatório ODD", "Relatório unificado"]
    assert [c.value for c in wb["ODI"][1]] == ["TIPO MDO", "CÓDIGO", "QUANTIDADE", "CENTRO", "DESCRIÇÃO"]       # layout SAP de sempre
    t = wb["Título"]
    assert [t.cell(i, 1).value for i in range(1, 10)] == ["Nº da nota", "Título", "Nº SAP", "Bairro", "Município", "UTD", "UTEP", "Projetista", "Data"]
    assert t.max_row == 9 and t["B1"].value == "5040035"                                              # só o cabeçalho, sem área/ICP/explicações
    r = wb["Relatório ODI"]
    assert [c.value for c in r[1]] == ["ATIVO", "QTD", "UN", "MODO", "OBSERVAÇÃO"] and r["A2"].value == "CABOS MT"
    assert [r.cell(3, j).value for j in range(1, 5)] == ["3xA35P(7,94)-13,8kV", 50, "m", "LM"]
    col_a = [row[0] for row in r.iter_rows(values_only=True)]
    assert [x for x in col_a if x in ("CABOS MT", "CABOS REAPLICADOS", "POSTES", "DEMAIS")] == ["CABOS MT", "CABOS REAPLICADOS", "POSTES", "DEMAIS"]
    linhas = {row[0]: row for row in r.iter_rows(min_row=1, values_only=True)}
    assert linhas["12600D"][2] == "UN"
    assert linhas["CE2"][4] == "QUANTIDADE FORA DO COMUM" and r.cell(col_a.index("CE2") + 1, 1).fill.fgColor.rgb.endswith("FFC7CE")
    assert linhas["12600D CE4"][4] == "NÃO ENCONTRADO NA BASE"                                      # vem do nao_encontrados do cálculo
    assert linhas["LD"][4] == "ITEM REAPLICADO" and not r.cell(3, 1).fill.fgColor.rgb.endswith("FFC7CE")
    d = wb["Relatório ODD"]
    assert [d.cell(2, j).value for j in range(1, 6)] == ["POSTE", "POSTE_DT", "PT_DT_9 A 14 METROS", 1, "LM"]
    assert d.max_row == 2 and d.max_column == 5                                                       # sem explicações nem colunas extras
    u = wb["Relatório unificado"]
    assert u["A1"].value == "TÍTULO:" and u["B1"].value.startswith("=IF('Título'!$B$")
    assert u["B8"].value == "='ODI'!B2" and u["C10"].value == "='ODI'!C4"
    assert u["F2"].value == "ID INVESTIMENTO - INV-1"                                                  # campo fora do Título: o valor do cabeçalho


def test_sem_tabelas_usa_os_ativos_do_calculo():
    wb = abrir(gerar_relatorio_xlsx(ODI, [], None, CALC, nomes={"12600D": "POSTE 12/600"}))
    r = wb["Relatório ODI"]
    assert (r["A2"].value, r["A3"].value, r["B3"].value, r["C3"].value, r["D3"].value) == ("POSTES", "POSTE 12/600", 1, "UN", "LM")
    wb = abrir(gerar_relatorio_xlsx(ODI, [], None, None))
    assert wb["Relatório ODD"].max_row == 1


# ── rota ──
@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "teste.db"))
    database.init_db()
    import app as appmod
    import routers.orcamento as ro
    monkeypatch.setattr(ro, "get_merged_orcamento", lambda _uid: BASE)
    return TestClient(appmod.app)


def test_rota_simples_e_detalhado(client):
    h = {"Authorization": f"Bearer {create_jwt_token('u', 'u@x.com', 'operador')}"}
    corpo = {"odi": [{"mdo": "M", "codigo": "k1c", "desc": "x", "qtd": 2}], "odd": [], "cabecalho": {"titulo": "T"},
             "pedido": {"cabos": [], "outros": [{"ativo": "2-N1(C)", "operacao": "I"}], "projeto": "",
                        "tabelas": {"cabos": [], "outros": [{"operacao": "I", "ativo": "2 N1(C)"}, {"operacao": "I", "ativo": "N1(D)"}]}}}
    exp = lambda **k: client.post("/api/orcamento/exportar-xlsx", json=dict(corpo, **k), headers=h)
    assert abrir(exp(formato="simples").content).sheetnames == ["ODI", "ODD"]
    r = abrir(exp(formato="detalhado").content)["Relatório ODI"]
    assert (r["A2"].value, r["A3"].value, r["B3"].value) == ("ESTRUTURA MT", "N1", 3)               # parênteses = parâmetros: fora do nome, quantidades somadas
    r = abrir(exp(formato="detalhado", parametros=True).content)["Relatório ODI"]
    assert [c.value for c in r[1]][:2] == ["ATIVO", "PARÂMETROS"]
    assert [(r.cell(i, 1).value, r.cell(i, 2).value, r.cell(i, 3).value) for i in (3, 4)] == [("N1", "C", 2), ("N1", "D", 1)]
    assert exp(formato="outro").status_code == 400
    assert exp(formato="detalhado", pedido="x").status_code == 400
    assert exp(formato="detalhado", cabecalho="x").status_code == 400


def test_rota_nomes_do_projeto(client):
    h = {"Authorization": f"Bearer {create_jwt_token('u', 'u@x.com', 'operador')}"}
    url = "/api/vinculacao-config/nomes-relatorio"
    assert client.get(url + "?projeto_codigo=XYZ", headers=h).json()["nomes"] == []
    r = client.post(url, json={"projeto_codigo": "XYZ", "nomes": [{"ativo": "n1", "nome": "ESTRUTURA N1"}, {"ativo": "LD", "nome": ""}, {"ativo": " ", "nome": "x"}]}, headers=h)
    assert r.status_code == 200 and r.json()["nomes"] == [{"ativo": "N1", "nome": "ESTRUTURA N1"}, {"ativo": "LD", "nome": ""}]
    assert client.get(url + "?projeto_codigo=XYZ", headers=h).json()["nomes"][0] == {"ativo": "N1", "nome": "ESTRUTURA N1"}
    from routers.vinculacao_config import nomes_relatorio_do_projeto
    assert nomes_relatorio_do_projeto("XYZ") == {"N1": "ESTRUTURA N1"}                               # NOME vazio = fica o ativo
    corpo = {"odi": [], "odd": [], "formato": "detalhado", "projeto": "XYZ",
             "pedido": {"cabos": [], "outros": [], "projeto": "XYZ", "tabelas": {"cabos": [], "outros": [{"operacao": "I", "ativo": "N1(C), LD"}]}}}
    r = abrir(client.post("/api/orcamento/exportar-xlsx", json=corpo, headers=h).content)["Relatório ODI"]
    assert {row[0] for row in r.iter_rows(min_row=3, values_only=True)} >= {"ESTRUTURA N1", "LD"}


def test_quantidade_pedida_e_respeitada():
    # o valor na ICP é a quantidade da tabela (2 postes), não um número deduzido dos códigos
    dois = ent("12600D", "I", {"3300082": 2, "SDEMU1004II": 2}, {"FASES": "TRI"}, qtd=2.0, filtro="1.POSTE")
    assert bloco(im.mapear_odi([dois]), "PT DT")["celulas"] == [{"celula": "A32", "valor": 2.0}]
    # 1 CFU pedida (3 chaves): na DESAT2 "1F" e "3F" têm os mesmos códigos; com a quantidade pedida (1) o total só fecha no 3F
    cfu = ent("CFU", "R", {"7942038": 3, "SDEMU3601RD": 3}, {"CABO": "S04"}, filtro="6.CHAVE")
    linha = im.mapear_odd([cfu])["linhas"][0]
    assert (linha["item"], linha["qtd"]) == ("CHAVE FUSIVEL 3F", 1.0)


def test_obra_guarda_o_pedido_do_resultado():
    from services import projeto_obra as po
    ped = {"cabos": [{"ativo": "S04 3 120", "operacao": "*I", "qtdAtivos": 3, "lixo": {"x": 1}}], "outros": [{"ativo": "1-N1(C)", "operacao": "I"}, "x"],
           "projeto": "229", "obra": {"municipio": "RECIFE", "x": [1]}, "tabelas": {"cabos": [{"operacao": "I", "ativo": "3xS04 10 m"}], "outros": "x"}}
    r = po.resultado_limpo({"assinatura": "a", "linhas": [], "pedido": ped})
    assert r["pedido"] == {"cabos": [{"ativo": "S04 3 120", "operacao": "*I", "qtdAtivos": 3}], "outros": [{"ativo": "1-N1(C)", "operacao": "I"}],
                           "projeto": "229", "obra": {"municipio": "RECIFE"}, "tabelas": {"cabos": [{"operacao": "I", "ativo": "3xS04 10 m"}]}}
    assert "pedido" not in po.resultado_limpo({"assinatura": "a", "linhas": []})        # .obra antigo continua valendo
    assert "pedido" not in po.resultado_limpo({"assinatura": "a", "linhas": [], "pedido": {"cabos": "x"}})
