"""TASK-288: nome/apelido com hífen no formato antigo ("1-ATR-CERCA-TR(8F)") e a cerca na ICP (bloco certo + tipo do arame e nº de fios)."""
import json
import os
import subprocess

import config
from services import icp_mapa
from services.anotacao_outros import proteger_hifens

CTX = {"nomes": {"CERCA_TR", "N3", "CE_4_SHU"}, "apelidos": {"ATR-CERCA-TR": "CERCA_TR", "CERCA-TR": "CERCA_TR", "CE-4_SHU": "CE_4_SHU",
                                                            "X-Y": "Z-W"}}
CASOS = ["1-ATR-CERCA-TR(8F)", "2-CERCA-TR(5L) 1-N3", "2-CE-4_SHU", "*1-ATR-CERCA-TR", "1-U3-XX", "2-N3 1-T3", "2-N3-1-T3", "1-X-Y",
         "N3(poste=CC, cabo=COBRE)"]


def test_proteger_hifens():
    assert proteger_hifens("1-ATR-CERCA-TR(8F)", CTX) == "1-CERCA_TR(8F)"
    assert proteger_hifens("2-CERCA-TR(5L) 1-N3", CTX) == "2-CERCA_TR(5L) 1-N3"
    assert proteger_hifens("2-CE-4_SHU", CTX) == "2-CE_4_SHU"
    assert proteger_hifens("1-U3-XX", CTX) == "1-U3-XX"                   # desconhecido: fica como está (e o aviso continua)
    assert proteger_hifens("2-N3-1-T3", CTX) == "2-N3-1-T3"
    assert proteger_hifens("1-X-Y", CTX) == "1-[Z-W]"                     # oficial com hífen: nome literal
    assert proteger_hifens("1-ATR-CERCA-TR", None) == "1-ATR-CERCA-TR"


def test_js_igual_ao_python():
    js = os.path.join(config.STATIC_DIR, "anotacao_outros.js")
    prog = ("const A=require(%s); const c=JSON.parse(process.argv[1]); c.nomes=new Set(c.nomes);"
            "const cl=t=>t.split(/\\s+/).filter(Boolean).map(x=>({ativo:x,qtd:1}));"
            "console.log(JSON.stringify(JSON.parse(process.argv[2]).map(t=>A.interpretarLinha(t,'I',x=>[{ativo:x,qtd:1}],c).itens.map(i=>i.ativo))))") % json.dumps(js)
    ctx = dict(CTX, nomes=sorted(CTX["nomes"]))
    out = subprocess.run(["node", "-e", prog, json.dumps(ctx), json.dumps(CASOS)], capture_output=True, text=True, check=True).stdout
    vistos = json.loads(out)
    from services.anotacao_outros import interpretar_linha
    py = [[i["ativo"] for i in interpretar_linha(t, "I", lambda x: [{"ativo": x, "qtd": 1}], CTX)["itens"]] for t in CASOS]
    assert vistos == py


def _e(ativo, params, qtd=1.0):
    return {"ativo": ativo, "params": params, "qtd": qtd, "operacao": "I"}


def test_cerca_vai_para_o_bloco_certo_com_arame_e_fios():
    for ativo, params, aba, arame, fios in (("CERCA_PL", {"DESCR": "5L"}, "ATERRA PARAL", "LISO", 5),
                                            ("CERCA_TR", {"DESCR": "8F"}, "ATERRA TRANS", "FARPADO", 8),
                                            ("CERCA_POR", {"DESCR": "6L"}, "ATERRA PORT", "LISO", 6),
                                            ("CERCA", {"DESCR": "8F", "TIPO": "T"}, "ATERRA TRANS", "FARPADO", 8),
                                            ("CERCA", {"DESCR": "5L", "TIPO": "PA"}, "ATERRA PARAL", "LISO", 5)):
        m = icp_mapa._cerca_odi(_e(ativo, params, 2.0))
        assert m["bloco"]["aba"] == aba and m["valor"] == 2.0 and m["extras"] == {"G12": arame, "G13": fios}, ativo
    assert icp_mapa._cerca_odi(_e("N3", {})) is None


def test_mapear_odi_escreve_g12_e_g13():
    ent = [{"ativo": "CERCA_TR", "params": {"DESCR": "8F"}, "qtd": 1.0, "operacao": "I", "origem": "OUTROS", "filtro": "8.ATERRAMENTO",
            "itens": [{"codigo": "3471009", "mdo": "MATERIAL", "operacao": "I", "qtd": 3.0}]}]
    b = icp_mapa.mapear_odi(ent)["blocos"][0]
    assert b["aba"] == "ATERRA TRANS"
    assert {c["celula"]: c["valor"] for c in b["celulas"]} == {"A4": 1.0, "G12": "FARPADO", "G13": 8}
