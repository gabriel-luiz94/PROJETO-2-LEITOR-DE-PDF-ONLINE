"""TASK-273 — Conferir com a ICP: diferenças estruturadas (código a código, com os ativos de origem), rota /api/orcamento/conferir-icp (JSON, sem gerar o
.xlsb) e o arquivo exportado idêntico. Usa a mini-ICP e o mapeamento falso de test_icp_preencher_266."""
import json
import time

from middleware.auth_middleware import create_jwt_token
from services.icp_preencher import _ativos_por_codigo, _diferencas, preencher_icp

from test_icp_preencher_266 import CAB, ODD, ODI, client, mapa_falso, mini_icp  # noqa: F401  (fixtures e dados da TASK-266)

ENTIDADES = [
    {"ativo": "N1", "texto": "N1(POSTE=11300D)", "operacao": "I", "qtd": 1, "itens": [{"codigo": "3428086", "mdo": "MATERIAL", "operacao": "I", "qtd": 3.0},
                                                                                    {"codigo": "SDEMU3203II", "mdo": "MAO-DE-OBRA", "operacao": "I", "qtd": 1.0}]},
    {"ativo": "N3", "texto": "N3", "operacao": "I", "qtd": 2, "itens": [{"codigo": "3428086", "mdo": "MATERIAL", "operacao": "I", "qtd": 1.0}]},
    {"ativo": "11300D", "texto": "11300D", "operacao": "R", "qtd": 1, "itens": [{"codigo": "7901004", "mdo": "MATERIAL", "operacao": "R", "qtd": 0.6}]},
]


def test_ativos_de_origem_por_codigo_e_operacao():
    odi = _ativos_por_codigo(ENTIDADES, "I")
    assert [a["ativo"] for a in odi["3428086"]] == ["N1(POSTE=11300D)", "N3"] and odi["3428086"][1]["contribuicao"] == 1.0
    assert "7901004" not in odi and [a["ativo"] for a in _ativos_por_codigo(ENTIDADES, "R")["7901004"]] == ["11300D"]


def test_diferencas_os_4_tipos_com_a_tolerancia_do_ajuste():
    orc = {"2202040": {"tipo": "M", "qtd": 32.05, "desc": ""}, "SDETU5011SI": {"tipo": "N", "qtd": 1, "desc": "D"}, "3428086": {"tipo": "M", "qtd": 2, "desc": "P"}}
    icp = [["M", 400057.0, 3.0, 1600.0, "PARA-RAIOS"], ["M", 2202040.0, 32.0486, 1600.0, "CABO"], ["M", 3428086.0, 5.0, 1600.0, "PAR"], ["M", 3428086.0, 1.0, 1600.0, "PAR"]]
    ativos = {"3428086": [{"ativo": "N3", "operacao": "I", "qtd": 2, "contribuicao": 2.0}]}
    difs = _diferencas(orc, icp, "ODI", ativos)
    assert [(d["tipo"], d["codigo"], d["icp"], d["orcacore"]) for d in difs] == [
        ("so_na_icp", "400057", 3.0, None), ("qtd_diferente", "3428086", 5.0, 2.0), ("linha_repetida", "3428086", 1.0, 2.0), ("so_no_orcacore", "SDETU5011SI", None, 1)]
    assert all(d["lista"] == "ODI" for d in difs) and difs[1]["ativos"] == ativos["3428086"] and difs[1]["desc"] == "PAR"      # 2202040: só arredondamento, fora


def test_preencher_icp_devolve_diferencas_com_ativos_e_o_arquivo_nao_muda(mapa_falso):
    r = preencher_icp(mini_icp(), ENTIDADES, ODI, ODD, CAB)
    d = {(x["lista"], x["codigo"], x["tipo"]): x for x in r["diferencas"]}
    qd = d[("ODI", "3428086", "qtd_diferente")]                                              # a ICP deu 3, o orçamento tem 4
    assert (qd["icp"], qd["orcacore"]) == (3.0, 4.0) and [a["ativo"] for a in qd["ativos"]] == ["N1(POSTE=11300D)", "N3"]
    assert ("ODI", "2402002", "so_no_orcacore") in d and d[("ODI", "2402002", "so_no_orcacore")]["ativos"] == []              # sem ativo no pedido de teste
    assert ("ODD", "7901004", "so_no_orcacore") in d and [a["ativo"] for a in d[("ODD", "7901004", "so_no_orcacore")]["ativos"]] == ["11300D"]
    assert not any(x["codigo"] == "SDEMU3203II" for x in r["diferencas"])                    # igual à ICP: não é diferença
    sem = preencher_icp(mini_icp(), ENTIDADES, ODI, ODD, CAB, salvar=False)
    assert sem["arquivo"] is None and sem["diferencas"] == r["diferencas"] and sem["avisos"] == r["avisos"]
    assert preencher_icp(mini_icp(), ENTIDADES, ODI, ODD, CAB)["arquivo"] == r["arquivo"]    # o .xlsb continua byte a byte igual


def test_rota_conferir_icp(client):
    h = {"Authorization": f"Bearer {create_jwt_token('u', 'u@x.com', 'operador')}"}
    dados = {"odi": ODI, "odd": ODD, "cabecalho": {"nota": "1"}, "pedido": {"cabos": [], "outros": [], "obra": {"municipio": "RECIFE", "bairro": "BOA VIAGEM"}}}
    t0 = time.perf_counter()
    r = client.post("/api/orcamento/conferir-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    tempo = time.perf_counter() - t0
    assert r.status_code == 200 and r.headers["content-type"].startswith("application/json") and "X-ICP-Avisos" not in r.headers
    j = r.json()
    assert j["resumo"]["diferencas"] == len(j["diferencas"]) >= 2 and j["resumo"]["por_tipo"]["so_no_orcacore"] >= 1 and j["passos"][0] == "LIMPAR TUDO"
    assert {"lista", "codigo", "desc", "icp", "orcacore", "tipo", "ativos"} <= set(j["diferencas"][0])
    assert tempo < 5                                                                          # mini-ICP; a ICP real é medida à parte (ver a TASK)
    exp = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    exp2 = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    import io, zipfile
    def icp_de(resp):                                                  # TASK-281: a ICP vai dentro do .zip; compara o CONTEÚDO de cada parte do .xlsb
        x = zipfile.ZipFile(io.BytesIO(zipfile.ZipFile(io.BytesIO(resp.content)).read("ORCAMENTO_ICP.xlsb")))   # (a data das partes vem da mini-ICP,
        return {n: x.read(n) for n in x.namelist()}                    # montada a cada chamada)
    assert exp.status_code == 200 and icp_de(exp) == icp_de(exp2)                             # ICP idêntica para a mesma entrada
    assert client.post("/api/orcamento/conferir-icp", headers=h, files={"file": ("ICP.xlsx", b"x")}, data={"dados": json.dumps(dados)}).status_code == 400
    assert client.post("/api/orcamento/conferir-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps({"odi": ODI})}).status_code == 400


def test_tela_conferir_com_a_icp_estatica():
    """Botão (só no 081), ICP guardada por projeto no IndexedDB, tabela agrupada por tipo com os ativos de origem, TSV e CSV (BOM, «;»)."""
    import os
    html = open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "static", "resultado_orcamento.html"), encoding="utf-8").read()
    for exigido in ('id="btn-conferir-icp"', 'id="modal-conferir-icp"', "/api/orcamento/conferir-icp", "indexedDB.open(ICP_BD", "async function icpGuardada", "async function icpGuardar",
                    "Igual à ICP", "Trocar ICP", "Ativos de origem", "Copiar (TSV)", "Baixar CSV", r"'\ufeff'", ".join(';')", "projetoDaTela() === '081'",
                    "conferirComIcp(arquivo, { icp, aposExportar: true })"):      # TASK-279: o botão do modal muda de nome depois do Exportar
        assert exigido in html, exigido
    assert "alert(`ICP preenchida, com" not in html                      # o alert com 12 linhas deu lugar à tabela

