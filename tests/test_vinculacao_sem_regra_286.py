"""TASK-286: estrutura sem regra na Vinculação recebe o TIPO do cabo no parâmetro único (CE_4_TR → cabo=X): agora sai um aviso. Python = JS."""
import copy
import json
import os
import subprocess

import pytest

import config
from services import vinculacao_regras as vr
from tests.test_vinculacao_170 import CFG, NODE, _JS, cabo, cod_est, codigos, poste, primeiro


def _a(linha):
    cabos, outros = [cabo("A35P", 0, 100, [0])], [poste(100, linha)]
    return cabos, outros, vr.analisar(copy.deepcopy(cabos), copy.deepcopy(outros), CFG, primeiro, cod_est, codigos)


def test_sem_regra_avisa_que_o_cabo_recebeu_o_tipo():
    _c, _o, a = _a("12600D, CE_4_TR")
    r = a["estruturas"][0]
    assert r["regra"] is None and r["valor_cabo"] == "P"
    assert any("CE_4_TR: sem regra na Vinculação" in x and "tipo do cabo (P)" in x for x in r["avisos"])


def test_com_regra_nao_avisa():
    _c, _o, a = _a("12600D, N3")
    assert not any("sem regra na Vinculação" in x for x in a["estruturas"][0]["avisos"])


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_js_igual():
    casos = [{"vincular": False, "cabos": [cabo("A35P", 0, 100, [0])], "outros": [poste(100, "12600D, CE_4_TR")]}]
    rr = subprocess.run([NODE, "-e", _JS % {"v": json.dumps(os.path.join(config.STATIC_DIR, "vinculacao_regras.js"))}],
                        input=json.dumps({"casos": casos, "cfg": CFG}), capture_output=True, text=True, timeout=30)
    assert rr.returncode == 0, rr.stderr
    got = json.loads(rr.stdout)[0]["a"]["estruturas"]
    _c, _o, a = _a("12600D, CE_4_TR")
    assert {float(k): v for k, v in got.items()} == {float(k): v for k, v in a["estruturas"].items()}


_JS_SR = """
const v = require(%(v)s); const e = JSON.parse(require('fs').readFileSync(0, 'utf8'));
const primeiro = t => (String(t || '').trim() ? String(t).replace(/,/g, ' ').trim().split(/\s+/)[0].toUpperCase() : '');
const codigos = a => String(a || '').split(',').map(x => x.trim().toUpperCase()).slice(1);
const codEst = (a) => { const c = codigos(a); return c.length ? c[0] : primeiro(a); };
console.log(JSON.stringify(v.estruturasSemRegra(e.cabos, e.outros, e.cfg, primeiro, codEst, codigos)));
"""


def test_estruturas_sem_regra_por_linha_python_igual_js():
    cabos = [cabo("A35P", 0, 100, [0]), cabo("A35P", 200, 300, [1])]
    outros = [poste(100, "12600D, CE_4_TR"), poste(300, "12600D, N3")]
    py = vr.estruturas_sem_regra(copy.deepcopy(cabos), copy.deepcopy(outros), CFG, primeiro, cod_est, codigos)
    assert py == {0: ["CE_4_TR"]}
    if NODE:
        rr = subprocess.run([NODE, "-e", _JS_SR % {"v": json.dumps(os.path.join(config.STATIC_DIR, "vinculacao_regras.js"))}],
                            input=json.dumps({"cabos": cabos, "outros": outros, "cfg": CFG}), capture_output=True, text=True, timeout=30)
        assert rr.returncode == 0, rr.stderr
        assert {int(k): v for k, v in json.loads(rr.stdout).items()} == py


def test_tela_marca_o_parametro_do_vinculo_como_invalido():
    js = open(os.path.join(config.STATIC_DIR, "resumo.js"), encoding="utf-8").read()
    i = js.index("function _statusParametrosDaLinha(")
    assert "_marcarSemRegra(lista, item);" in js[i:i + 1500]
    assert "p.origem !== 'vinculo'" in js and "a estrutura não tem regra na Vinculação" in js and "sr: undefined" in js
