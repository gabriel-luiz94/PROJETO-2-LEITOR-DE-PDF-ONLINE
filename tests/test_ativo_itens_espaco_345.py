"""TASK-345 — parâmetros na escrita separada por espaço ("DT11/300 1-SI3 1-RA2", Paraíba): o balão separa como o cálculo e regrava na mesma escrita."""
import json
import os
import re
import shutil
import subprocess

import pytest

import config
from services import anotacao_outros as ao

NODE = shutil.which("node")
pytestmark = pytest.mark.skipif(not NODE, reason="node indisponível")
MOD = {k: os.path.join(config.STATIC_DIR, f) for k, f in {"A": "ativo_itens.js", "D": "ativo_dica.js"}.items()}


def _node(js, entrada):
    pre = "".join(f"const {k} = require({json.dumps(v)}); " for k, v in MOD.items())
    r = subprocess.run([NODE, "-e", pre + "const e = JSON.parse(require('fs').readFileSync(0, 'utf8')); " + js], input=json.dumps(entrada), capture_output=True, text=True, timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def _classico(texto):
    saida = []
    for p in ao.dividir_tokens(texto):
        m = re.match(r"^([*-]?\d+(?:[.,]\d+)?)[Xx-](.+)$", p)
        saida.append({"ativo": (m.group(2) if m else p).upper(), "qtd": 1.0})
    return saida


LINHAS = ["DT11/300 1-SI3 1-RA2", "DT11/300 1-SI3(A, B) 2-RA2", "1-N3 2XRA2", "0,5-CAVA 1-N3", "1-N3", "DT11/300 1-[CAZ 7,94] 1-N1",
          "12600D, N1(XLPE,D), N4", "12600D, 2 N1, N4", "CE3 PR"]


@pytest.mark.parametrize("linha", LINHAS)
def test_separa_como_o_calculo(linha):
    itens = _node("console.log(JSON.stringify(A.itens(e).map(i => i.base + i.params)));", linha)
    assert [i.upper() for i in itens] == [n.upper() for n, _ in ao.dividir_linha(linha, _classico)]


@pytest.mark.parametrize("linha", LINHAS)
def test_remonta_na_mesma_escrita(linha):
    assert _node("console.log(JSON.stringify(A.juntar(A.itens(e), A.separador(e))));", linha) == linha


BASE = [{"projeto": "PB", "ativo": a, "componente": "", "codigo": ""} for a in ("SI3=SI3(cabo,alca=N)", "SI3(cabo=CAA2|CAA4)", "SI3(alca=N|S)", "RA2", "DT11/300")]
GRAVAR = "const c = D.construirContexto(e.b, 'PB'); console.log(JSON.stringify(A.gravarParametro(e.t, e.i, e.p, e.v, n => D.dica(n, c), D.aplicarValor)));"


def test_grava_parametro_sem_virgulas():
    r = _node(GRAVAR, {"b": BASE, "t": "DT11/300 1-SI3 1-RA2", "i": 1, "p": "CABO", "v": "CAA2"})
    assert re.fullmatch(r"DT11/300 1-SI3\((CABO=)?CAA2\) 1-RA2", r, re.I), r
    s = _node(GRAVAR, {"b": BASE, "t": r, "i": 1, "p": "ALCA", "v": "S"})
    assert s.startswith("DT11/300 1-SI3(") and s.endswith(") 1-RA2") and "S)" in s


def test_linha_com_virgula_continua_com_virgula():
    r = _node(GRAVAR, {"b": BASE, "t": "DT11/300, SI3, RA2", "i": 1, "p": "CABO", "v": "CAA2"})
    assert re.fullmatch(r"DT11/300, SI3\((CABO=)?CAA2\), RA2", r, re.I), r


def test_ocultar_parametros_mantem_cada_item():
    js = "const it = A.itens(e.t); console.log(JSON.stringify([A.compacto(e.t), A.aplicarEdicao(it, A.compacto(e.t), e.novo, e.c).texto]));"
    cheio = "DT11/300 1-N3(D,CAA2) 1-RA2"
    assert _node(js, {"t": cheio, "novo": "DT11/300 1-N3 1-RA2 1-SI1", "c": 25}) == ["DT11/300 1-N3 1-RA2", "DT11/300 1-N3(D,CAA2) 1-RA2 1-SI1"]
    assert _node(js, {"t": cheio, "novo": "DT11/300 1-N3", "c": 13})[1] == "DT11/300 1-N3(D,CAA2)"
