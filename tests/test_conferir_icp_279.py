"""TASK-279 — «Conferir com a ICP» no modo comparação do Resultado: a rota devolve as listas da ICP (referência), a tolerância do Comparar acompanha a da
conferência e a tela (resultado_orcamento.html) liga as duas. Usa a mini-ICP e o mapeamento falso de test_icp_preencher_266."""
import json
import os
import subprocess

import pytest

import config
from middleware.auth_middleware import create_jwt_token
from services.icp_preencher import listas_da_icp, preencher_icp
from tests import oraculo_tela as o

from test_conferir_icp_273 import ENTIDADES  # noqa: F401
from test_icp_preencher_266 import CAB, ODD, ODI, client, mapa_falso, mini_icp  # noqa: F401

MOD = os.path.join(config.STATIC_DIR, "orcamento_comparar.js")


def test_listas_da_icp_repetido_vale_a_primeira_linha_e_traduz_o_tipo():
    lista = [["M", 3428086.0, 3.0, 1600.0, "PAR"], ["M", 3428086.0, 1.5, 1600.0, "PAR"], ["N", "SDEMU3203II", 1.0, 1600.0, "MONTAGEM"], ["M", 99.0, 0.0, 1600.0, "ZERO"]]
    r = listas_da_icp(lista)
    assert [(x["codigo"], x["mdo"], x["qtd"], x["desc"]) for x in r] == [("3428086", "M", 3.0, "PAR"), ("SDEMU3203II", "N", 1.0, "MONTAGEM")]      # zero some; TASK-291: repetido = 1ª linha
    assert listas_da_icp([]) == [] and listas_da_icp(None) == []


def test_preencher_icp_expoe_as_listas_antes_dos_ajustes(mapa_falso):
    r = preencher_icp(mini_icp(), ENTIDADES, ODI, ODD, CAB, salvar=False)
    assert set(r["listas"]) == {"odi", "odd"}
    icp_odi = {x["codigo"]: x for x in r["listas"]["odi"]}
    d = {(x["lista"], x["codigo"], x["tipo"]): x for x in r["diferencas"]}
    qd = d[("ODI", "3428086", "qtd_diferente")]
    assert icp_odi["3428086"]["qtd"] == qd["icp"] == 3.0                                        # a lista é a que a ICP gerou (3), não o orçamento (4)
    assert all(x["mdo"] in ("M", "N") and x["qtd"] > 0 for x in r["listas"]["odi"] + r["listas"]["odd"])


def test_rota_conferir_icp_devolve_listas(client):
    h = {"Authorization": f"Bearer {create_jwt_token('u', 'u@x.com', 'operador')}"}
    dados = {"odi": ODI, "odd": ODD, "cabecalho": {"nota": "1"}, "pedido": {"cabos": [], "outros": [], "obra": {"municipio": "RECIFE", "bairro": "BOA VIAGEM"}}}
    r = client.post("/api/orcamento/conferir-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    assert r.status_code == 200, r.text
    j = r.json()
    assert set(j) >= {"resumo", "diferencas", "avisos", "passos", "listas"} and set(j["listas"]) == {"odi", "odd"}
    assert all({"codigo", "mdo", "qtd", "desc"} <= set(x) for x in j["listas"]["odi"] + j["listas"]["odd"])


def _js(expr, **entrada):
    if not o.NODE:
        pytest.skip("node não instalado")
    codigo = f"const C=require({json.dumps(MOD)});const e=JSON.parse(require('fs').readFileSync(0,'utf8'));console.log(JSON.stringify({expr}));"
    r = subprocess.run([o.NODE, "-e", codigo], input=json.dumps(entrada), capture_output=True, text=True, timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def test_tolerancia_icp_do_comparar_igual_a_da_conferencia():
    atual = [{"operacao": "I", "mdo": "M", "codigo": "A", "qtd": 32.05}, {"operacao": "I", "mdo": "M", "codigo": "B", "qtd": 1000.0},
             {"operacao": "I", "mdo": "M", "codigo": "C", "qtd": 2.0}]
    ref = [{"operacao": "I", "mdo": "MATERIAL", "codigo": "A", "qtd": 32.0486}, {"operacao": "I", "mdo": "MATERIAL", "codigo": "B", "qtd": 1000.9},
           {"operacao": "I", "mdo": "MATERIAL", "codigo": "C", "qtd": 2.02}]
    padrao = _js("C.comparar(e.a, e.r).linhas.map(l=>l.status)", a=atual, r=ref)
    icp = _js("C.comparar(e.a, e.r, {tolerancia:'icp'}).linhas.map(l=>l.status)", a=atual, r=ref)
    assert padrao == ["igual", "diferente", "diferente"]                                        # 2 casas: 1000 × 1000,9 e 2 × 2,02 diferem
    assert icp == ["igual", "igual", "diferente"]                                               # ICP: max(0,01; 0,1 %) → 1000 ± 1 vale; 2 ± 0,01 não


def test_comparar_sem_opcao_segue_como_antes():
    r = _js("C.comparar(e.a, e.r)", a=[{"operacao": "I", "mdo": "M", "codigo": "A", "qtd": 1}], r=[{"operacao": "I", "mdo": "MATERIAL", "codigo": "A", "qtd": 1}, {"operacao": "R", "mdo": "MATERIAL", "codigo": "Z", "qtd": 2}])
    assert r["contagem"] == {"igual": 1, "diferente": 0, "so_atual": 0, "so_referencia": 1}


def test_mdo_n_vira_servico_e_m_material():
    r = _js("C.itensDeLinhas(e.l).map(i=>[i.operacao,i.mdo,i.codigo])", l=[{"operacao": "I", "mdo": "N", "codigo": "S1", "qtd": 1}, {"operacao": "R", "mdo": "M", "codigo": "M1", "qtd": 1}])
    assert r == [["I", "MAO-DE-OBRA", "S1"], ["R", "MATERIAL", "M1"]]


def test_tela_liga_a_conferencia_ao_modo_comparacao():
    html = open(os.path.join(config.STATIC_DIR, "resultado_orcamento.html"), encoding="utf-8").read()
    for exigido in ('id="cf-comparar"', "compararIcpNoResultado()", "listas: j.listas", "{ tolerancia: 'icp', origem }", "ICP (V1.62 · ",
                    "CMP.comparar(linhas, cmp.ref.itens, { tolerancia: cmp.ref.tolerancia })", "function marcarOrigemIcp(", "gerado por: ", "limparOrigemIcp();",
                    "Ver no Resultado (modo comparação)", "aposExportar: true", "extras || {}"):
        assert exigido in html, exigido
    # o tooltip é só atributo da linha: nenhuma célula ganha texto (getRowsData/Copiar/Excel/REC seguem iguais)
    corpo = html[html.index("function marcarOrigemIcp("):html.index("function marcarOrigemIcp(") + 2200]
    assert "tr.title" in corpo and "textContent" not in corpo and "innerHTML" not in corpo
