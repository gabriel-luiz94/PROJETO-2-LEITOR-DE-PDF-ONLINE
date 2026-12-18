"""TASK-337 — Resumo detalhado: postes, média, baixa e equipamentos por item, instalando/removendo/mantendo, com e sem linha viva."""
import json
import shutil
import subprocess

import pytest

import config

NODE = shutil.which("node")
pytestmark = pytest.mark.skipif(not NODE, reason="node indisponível")
S = config.STATIC_DIR

ROTEIRO = r"""
const fs = require('fs'), path = require('path');
const S = %(static)s;
const AnotacaoOutros = require(path.join(S, 'anotacao_outros.js')), AnotacaoCabos = require(path.join(S, 'anotacao_cabos.js')), RR = require(path.join(S, 'resumo_rede.js'));
const src = fs.readFileSync(path.join(S, 'resumo.js'), 'utf8');
const pegar = nome => { const i = src.indexOf('function ' + nome + '('); let j = src.indexOf('{', i), n = 0; for (let k = j; k < src.length; k++) { if (src[k] === '{') n++; else if (src[k] === '}' && --n === 0) return src.slice(i, k + 1); } };
eval(['extrairParesQtdAtivoOutros', 'extrairPrefixoEComprimentoCabo', 'extrairPrefixoCaboSemComprimento'].map(pegar).join('\n'));
const e = JSON.parse(fs.readFileSync(0, 'utf8'));
const ctxOutros = AnotacaoOutros.contextoDaBase([], 'PERNAMBUCO', undefined);
const d = { cabos: e.cabos || [], outros: e.outros || [], ctxOutros, convencaoPostes: undefined, AnotacaoOutros, AnotacaoCabos, extrairPares: extrairParesQtdAtivoOutros,
            extrairPrefixoEComprimento: extrairPrefixoEComprimentoCabo, extrairPrefixoSemComprimento: extrairPrefixoCaboSemComprimento };
console.log(JSON.stringify({ det: RR.detalhar(d), simples: RR.calcular(d) }));
"""


def _det(entrada):
    r = subprocess.run([NODE, "-e", ROTEIRO % {"static": json.dumps(S)}], input=json.dumps(entrada), capture_output=True, text=True, timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def _o(op, ativo):
    return {"operacao": op, "ativo": ativo}


def _linha(sec, item):
    return next(l for l in sec["linhas"] if l["item"] == item)


def test_cabos_por_operacao_e_linha_viva():
    r = _det({"cabos": [
        _o("I", "3xA185P(7,94)-13,8kV 80 m"), _o("*I", "3XA185P-13,8KV 20 m"),
        _o("R", "3xS04-13,8kV 20 m"), _o("*R", "3XS1/0-13,8KV 667 m"), _o("*R", "3XS04-13,8KV 13 m"),
        _o("*M", "3XS04-13,8KV 94 m"), _o("F", "3xS04-13,8kV 69 m"), _o("I", "3xC16(16) 20 m")]})
    det, media = r["det"], r["det"]["redeMedia"]
    a = _linha(media, "A185P")
    assert a["valores"]["instalando"] == 80 and a["valores"]["instalando_lv"] == 20 and a["condutor"]["instalando"] == 240
    s04 = _linha(media, "S04")
    assert s04["valores"]["removendo"] == 20 and s04["valores"]["removendo_lv"] == 13 and s04["valores"]["mantendo_lv"] == 94
    assert _linha(media, "S1/0")["valores"]["removendo_lv"] == 667
    assert media["total"]["removendo"] + media["total"]["removendo_lv"] == 20 + 667 + 13          # o F (existente) não entra
    assert det["redeBaixa"]["total"]["instalando"] == 40                                           # C16 + neutro, como no resumo simples
    assert media["total"]["instalando"] + media["total"]["instalando_lv"] == r["simples"]["redeMedia"]


def test_postes_e_equipamentos_por_operacao():
    r = _det({"outros": [
        _o("I", "12600D, CEJ2, TR"), _o("I", "2 12600D, N4, CFU"), _o("*I", "11600D, N3"), _o("I", "121000R, CE4"),
        _o("R", "11300D, N1, CFU"), _o("*R", "10300D, N3"), _o("M", "9600R"), _o("*M", "11300D"), _o("F", "12600D, N3")]})["det"]
    p = r["postes"]
    assert _linha(p, "12600D")["valores"]["instalando"] == 3 and _linha(p, "11600D")["valores"]["instalando_lv"] == 1
    assert _linha(p, "11300D")["valores"]["removendo"] == 1 and _linha(p, "11300D")["valores"]["mantendo_lv"] == 1
    assert _linha(p, "10300D")["valores"]["removendo_lv"] == 1 and _linha(p, "9600R")["valores"]["mantendo"] == 1
    assert p["total"]["instalando"] == 4                                                           # 12600D ×3 + 121000R (o F não entra)
    eq = r["equipamentos"]
    assert _linha(eq, "CFU")["valores"]["instalando"] == 1 and _linha(eq, "CFU")["valores"]["removendo"] == 1
    assert _linha(eq, "TR")["valores"]["instalando"] == 1


def test_obra_vazia():
    r = _det({})["det"]
    assert all(r[k]["linhas"] == [] for k in ("postes", "redeMedia", "redeBaixa", "equipamentos"))
