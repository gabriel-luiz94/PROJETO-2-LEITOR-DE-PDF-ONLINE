"""TASK-335 — instalando (I, *I) com ativo que não gera nada em instalação: vermelho-escuro no Resumo.
Hierarquia: não cadastrado (vermelho) > sem fator I (vermelho-escuro) > falta parâmetro (laranja)."""
import json
import os
import shutil
import subprocess

import pytest

import config

NODE = shutil.which("node")
pytestmark = pytest.mark.skipif(not NODE, reason="node não instalado")


def _js(corpo):
    js = "const N = require(process.argv[1]);\n" + corpo
    r = subprocess.run([NODE, "-e", js, os.path.join(config.STATIC_DIR, "ativo_na_base.js")], capture_output=True, text=True, check=True)
    return json.loads(r.stdout)


def test_ativo_so_de_retirada_nao_tem_instalacao():
    out = _js("""
const base = [
  { ativo: 'B3_2, B32, B3-2', fator_i: 0, fator_r: 0 },
  { ativo: 'B3_2', fator_i: 0, fator_r: 1, codigo: 'X' },
  { ativo: 'N3', fator_i: 1, fator_r: 1, codigo: 'Y' },
  { ativo: 'PR(tipo=1F)', fator_i: 0, fator_r: 0, formula_i: '2*cabo', codigo: 'Z' },
  { ativo: 'OUTRO', fator_i: 0, fator_r: 1, codigo: 'W', projeto: 'RONDONIA' },
];
const m = N.instalacaoPorNome(base, 'PERNAMBUCO', 'OUTROS');
process.stdout.write(JSON.stringify(N.semInstalacao(m, ['B3_2', 'B3-2(cabo=S04)', 'N3(cabo=S04)', 'PR(tipo=1F)', 'NAO_EXISTE', 'OUTRO'])));""")
    assert out == ["B3_2", "B3-2(cabo=S04)"]


def test_resumo_usa_a_hierarquia_e_so_em_instalando():
    s = open(os.path.join(config.STATIC_DIR, "resumo.js"), encoding="utf-8").read()
    i = s.index("TASK-335: hierarquia")
    trecho = s[i:i + 900]
    assert trecho.index("par-nao-base") < trecho.index("par-sem-inst")       # não cadastrado vence
    assert "_ehInstalando(row)" in trecho
    assert "['I', '*I']" in s
    css = open(os.path.join(config.STATIC_DIR, "resumo.html"), encoding="utf-8").read()
    assert ".par-sem-inst" in css


def test_declaracao_com_itens_em_linhas_de_ativo_em_branco_nao_e_sem_instalacao():
    """Formato real da base: o ATIVO só na 1ª linha (declaração, fatores 0) e os itens abaixo com ATIVO em branco e o mesmo COMPONENTE."""
    out = _js("""
const base = [
  { ativo: 'S04, 3XS04', componente: 'S04', projeto: 'PERNAMBUCO', fator_i: 0, fator_r: 0 },
  { ativo: '', componente: 'S04', projeto: 'PERNAMBUCO', codigo: 'A1', fator_i: 1, fator_r: 1 },
  { ativo: '', componente: 'S04', projeto: 'PERNAMBUCO', codigo: 'A2', fator_i: 2, fator_r: 0 },
  { ativo: 'PB35', componente: 'PB35', projeto: 'PERNAMBUCO', fator_i: 0, fator_r: 0 },
  { ativo: '', componente: 'PB35', projeto: 'PERNAMBUCO', codigo: 'B1', fator_i: 1, fator_r: 1 },
  { ativo: 'SO_RETIRA', componente: 'SR', projeto: 'PERNAMBUCO', fator_i: 0, fator_r: 0 },
  { ativo: '', componente: 'SR', projeto: 'PERNAMBUCO', codigo: 'C1', fator_i: 0, fator_r: 1 },
];
const m = N.instalacaoPorNome(base, 'PERNAMBUCO', 'CABOS');
process.stdout.write(JSON.stringify([N.semInstalacao(m, ['S04', '3XS04', 'PB35', 'SO_RETIRA']), m.get('S04'), m.get('3XS04')]));""")
    assert out == [["SO_RETIRA"], True, True]                 # só o ativo que de fato só retira continua vermelho-escuro; apelido herda


def test_itens_achados_pelo_componente_mesmo_com_outro_ativo_escrito_na_linha():
    out = _js("""
const base = [
  { ativo: 'X1', componente: 'COMP', projeto: 'PERNAMBUCO', fator_i: 0, fator_r: 0 },
  { ativo: 'OUTRO_NOME', componente: 'COMP', projeto: 'PERNAMBUCO', codigo: 'Q', fator_i: 1, fator_r: 0 },
  { ativo: 'Y1', componente: 'COMP2', projeto: 'PERNAMBUCO', fator_i: 0, fator_r: 1 },
  { ativo: 'Z1', componente: 'COMP', projeto: 'RONDONIA', fator_i: 0, fator_r: 0 },
];
const m = N.instalacaoPorNome(base, 'PERNAMBUCO', 'OUTROS');
process.stdout.write(JSON.stringify(N.semInstalacao(m, ['X1', 'Y1', 'Z1'])));""")
    assert out == ["Y1"]                                      # X1 gera pelo COMPONENTE; Z1 é de outro projeto (não conhecido aqui: quem decide é foraDaBase)
