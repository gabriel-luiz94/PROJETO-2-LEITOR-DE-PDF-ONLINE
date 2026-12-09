"""TASK-300: o Leitor anota a cerca com os fios no fim do nome ("ATR-CERCA-PL-5FF"): vira CERCA_PL(DESCR=5F), em Python e em JS."""
import json
import os
import subprocess

import config
from services.anotacao_outros import interpretar_linha, proteger_hifens

SIG = {"nomes": ["DESCR"]}
CTX = {"nomes": {"CERCA_PL", "CERCA_TR", "CERCA_POR", "N3"},
       "apelidos": {"ATR-CERCA-PL": "CERCA_PL", "CERCA-PL": "CERCA_PL", "ATR-CERCA-TR": "CERCA_TR", "ATR-CERCA-POR": "CERCA_POR"},
       "assinaturas": {"CERCA_PL": SIG, "CERCA_TR": SIG, "CERCA_POR": SIG, "N3": {"nomes": ["POSTE", "CABO"]}}}
CASOS = ["ATR-CERCA-PL-5FF", "ATR-CERCA-TR-4FL", "ATR-CERCA-POR-6F", "CERCA-PL-5L", "1-ATR-CERCA-PL-5FF", "2-ATR-CERCA-TR-8FF 1-N3",
         "ATR-CERCA-PL-5FF(DESCR=7L)", "ATR-CERCA-PL", "N3-5F", "ATR-CERCA-XX-5FF", "ATR-CERCA-PL-FF"]


def _itens(t, ctx=CTX):
    return [(i["ativo"], i["qtd"]) for i in interpretar_linha(t, "I", lambda x: [{"ativo": a.split("-", 1)[1] if "-" in a and a.split("-", 1)[0].isdigit() else a,
                                                                                       "qtd": float(a.split("-", 1)[0]) if "-" in a and a.split("-", 1)[0].isdigit() else 1.0}
                                                                                      for a in x.split()], ctx)["itens"]]


def test_fios_viram_descr():
    assert _itens("ATR-CERCA-PL-5FF") == [("CERCA_PL(DESCR=5F)", 1.0)]
    assert _itens("ATR-CERCA-TR-4FL") == [("CERCA_TR(DESCR=4L)", 1.0)]
    assert _itens("ATR-CERCA-POR-6F") == [("CERCA_POR(DESCR=6F)", 1.0)]
    assert _itens("ATR-CERCA-PL-5FF(DESCR=7L)") == [("CERCA_PL(DESCR=7L)", 1.0)]          # o DESCR escrito vale
    assert _itens("N3-5F") == [("N3-5F", 1.0)]                                          # sem parâmetro DESCR: não mexe
    assert _itens("ATR-CERCA-XX-5FF") == [("ATR-CERCA-XX-5FF", 1.0)]                    # desconhecido: o aviso continua


def test_formato_antigo_com_quantidade():
    assert proteger_hifens("1-ATR-CERCA-PL-5FF", CTX) == "1-CERCA_PL(DESCR=5F)"
    assert proteger_hifens("2-ATR-CERCA-TR-8FF 1-N3", CTX) == "2-CERCA_TR(DESCR=8F) 1-N3"


def test_js_igual_ao_python():
    js = os.path.join(config.STATIC_DIR, "anotacao_outros.js")
    prog = ("const A=require(%s); const c=JSON.parse(process.argv[1]); c.nomes=new Set(c.nomes);"
            "console.log(JSON.stringify(JSON.parse(process.argv[2]).map(t=>[A.interpretarLinha(t,'I',x=>[{ativo:x,qtd:1}],c).itens.map(i=>i.ativo),"
            "A.protegerHifens(t,c)])))") % json.dumps(js)
    ctx = dict(CTX, nomes=sorted(CTX["nomes"]))
    out = subprocess.run(["node", "-e", prog, json.dumps(ctx), json.dumps(CASOS)], capture_output=True, text=True, check=True).stdout
    py = [[[i["ativo"] for i in interpretar_linha(t, "I", lambda x: [{"ativo": x, "qtd": 1}], CTX)["itens"]], proteger_hifens(t, CTX)] for t in CASOS]
    assert json.loads(out) == py
