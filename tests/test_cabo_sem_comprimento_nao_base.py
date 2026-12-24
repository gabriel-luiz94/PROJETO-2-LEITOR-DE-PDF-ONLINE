"""Cabo digitado sem o comprimento («3XS04-13,8KV») que NÃO existe na base também fica vermelho (antes só ficava com «… 50 m»)."""
import os
import re
import shutil
import subprocess

import pytest

import config

NODE = shutil.which("node")
pytestmark = pytest.mark.skipif(not NODE, reason="node não instalado")


def _resultado(textos):
    js = open(os.path.join(config.STATIC_DIR, "resumo.js"), encoding="utf-8").read()
    i = js.index("    function _ativosPedidosDaLinha(")
    fim = js.index("        const sem = AnotacaoOutros.interpretarLinha", i)
    corpo = js[i:fim] + "        return [];\n    }\n"
    codigo = ("const AnotacaoCabos = require(%r);\nconst _prefixoCaboVinculo = t => null;\n" % os.path.join(config.STATIC_DIR, "anotacao_cabos.js")
              + corpo + "const AN = require(%r);\n" % os.path.join(config.STATIC_DIR, "ativo_na_base.js")
              + "const nomes = new Set(['PB35']);\n"
              + "console.log(JSON.stringify(%s.map(t => { const p = _ativosPedidosDaLinha('cabos', { ativo: t }, null); return [t, p, AN.foraDaBase(nomes, p)]; })));" % repr(textos))
    r = subprocess.run([NODE, "-e", codigo], capture_output=True, text=True, timeout=30)
    assert r.returncode == 0, r.stderr
    import json
    return json.loads(r.stdout)


def test_cabo_sem_comprimento_e_conferido_na_base():
    r = {t: (p, f) for t, p, f in _resultado(["3XS04-13,8KV", "3XS04-13,8KV 50 M", "PB35", "PB35 50 M"])}
    assert r["3XS04-13,8KV"] == (["S04"], ["S04"])                 # sem comprimento: ainda é o S04, que não está na base → vermelho
    assert r["3XS04-13,8KV 50 M"] == (["S04"], ["S04"])            # com comprimento: igual a antes
    assert r["PB35"] == (["PB35"], []) and r["PB35 50 M"] == (["PB35"], [])      # existe na base: não fica vermelho


def test_outro_erro_de_notacao_continua_sem_chutar_ativo():
    js = open(os.path.join(config.STATIC_DIR, "resumo.js"), encoding="utf-8").read()
    assert "r.erros.every(e => /^falta o comprimento/i.test(String(e)))" in js and "r.erros.length && !soFaltaComprimento ? []" in js
