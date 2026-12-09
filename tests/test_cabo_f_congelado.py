"""Linhas com operação F (fictício) que chegam de fora (plugin do nanoCAD, projeto salvo, obra importada) SEM a marca de congelada: sem ela a linha aparecia normal
na tabela de Cabos e o Montar Orçamento recusava a operação F. Agora ficam congeladas (como o F digitado), na tela, no servidor e na saída do plugin."""
import os
import re
import shutil
import subprocess

import pytest

from services import obras_arquivo

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NODE = shutil.which("node")


def _linhas(dados):
    nome = next(n for n in ("limpar_dados", "linhas_do_dados", "normalizar_dados", "dados_limpos") if hasattr(obras_arquivo, n)) if any(
        hasattr(obras_arquivo, n) for n in ("limpar_dados", "linhas_do_dados", "normalizar_dados", "dados_limpos")) else None
    assert nome, "função de limpeza do dados_json não encontrada"
    return getattr(obras_arquivo, nome)(dados)


def test_servidor_congela_a_linha_f_que_chegou_sem_a_marca():
    dados = {"cabos": [{"operacao": "F", "ativo": "3XA35P 40 m", "entidade": "CABO"}, {"operacao": "I", "ativo": "CAA2 35 m", "entidade": "CABO"}],
             "outros": [{"operacao": "f", "ativo": "N1"}, {"operacao": "F", "ativo": "@P1", "grupoDecl": True, "gid": "g"}, {"operacao": "F", "ativo": "#nota", "comentario": True}]}
    r = _linhas(dados)
    f, i = r["cabos"]
    assert f["congelada"] is True and f["_congeladaPorF"] is True and "congelada" not in i and "_congeladaPorF" not in i
    assert r["outros"][0]["congelada"] is True and r["outros"][0].get("_congeladaPorF") is True
    assert "_congeladaPorF" not in r["outros"][1] and r["outros"][2]["congelada"] is True and "_congeladaPorF" not in r["outros"][2]       # grupo e comentário: tratamento próprio


def test_tela_congela_f_sem_marca_ao_abrir_e_ao_mesclar():
    js = open(os.path.join(RAIZ, "static", "resumo.js"), encoding="utf-8").read()
    assert "function congelarFicticias(linhas)" in js
    assert "congelarFicticias(tableStates.cabos.data); congelarFicticias(tableStates.outros.data);" in js          # abrir/carregar (restoreObraSnapshot)
    assert "const novas = linhas.map(row => JSON.parse(JSON.stringify(row)));\n            congelarFicticias(novas);" in js      # mesclar (adicionarObraAoProjeto)


@pytest.mark.skipif(not NODE, reason="node não instalado")
def test_funcao_da_tela_so_congela_f_comum():
    js = open(os.path.join(RAIZ, "static", "resumo.js"), encoding="utf-8").read()
    m = re.search(r"function congelarFicticias\(linhas\) \{.*?\n    \}\n", js, re.S)
    codigo = m.group(0) + """
const l = [{operacao:'F', ativo:'A'}, {operacao:'I', ativo:'B'}, {operacao:'F', ativo:'#c', comentario:true}, {operacao:'F', ativo:'@g', grupoDecl:true}, {operacao:'F', ativo:'D', congelada:true, bloqueada:true}, {operacao:' f ', ativo:'E'}];
congelarFicticias(l); console.log(JSON.stringify(l.map(r => [!!r.congelada, !!r._congeladaPorF])));"""
    r = subprocess.run([NODE, "-e", codigo], capture_output=True, text=True, timeout=20)
    assert r.returncode == 0, r.stderr
    assert r.stdout.strip() == '[[true,true],[false,false],[false,false],[false,false],[true,false],[true,true]]'


def test_plugin_grava_f_sempre_congelado_e_dll_atualizada():
    src = open(os.path.join(RAIZ, "plugin_nanocad", "src", "Nucleo", "ObraArquivo.cs"), encoding="utf-8").read()
    assert 'else if (e.Operacao == "F") { o.Set("congelada", true); o.Set("_congeladaPorF", true); }' in src
    for pasta in ("nanoCAD26", "nanoCAD5"):
        with open(os.path.join(RAIZ, "plugin_nanocad", "appload", pasta, "versao.json"), encoding="utf-8") as f:
            versao = re.search(r'"versao": "(\d+)\.(\d+)\.(\d+)"', f.read())
            assert tuple(int(x) for x in versao.groups()) >= (0, 19, 15)             # 0.19.15 ou mais nova


# ───────── correções restantes: F na linha em branco, F colado, aspecto na hora, «Ocultar fictícios» em Cabos ─────────
def _g(expr):
    import json as _j
    if not NODE:
        pytest.skip("node não instalado")
    cod = f"const G=require({_j.dumps(os.path.join(RAIZ, 'static', 'grade_tabela.js'))});console.log(JSON.stringify({expr}));"
    r = subprocess.run([NODE, "-e", cod], capture_output=True, text=True, timeout=20)
    assert r.returncode == 0, r.stderr
    return _j.loads(r.stdout)


def test_colar_aceita_f_em_cabos_e_outros_e_continua_recusando_lixo():
    for tipo in ("cabos", "outros"):
        r = _g(f"(()=>{{const d=[{{operacao:'I',ativo:'X'}}];const r=G.aplicarColagem(d,'F\\tCAA2 A 5 m\\nR\\tN1\\nZ\\tN2',{{tipo:'{tipo}',linha:0,coluna:0}});return [d.map(x=>x.operacao),r.opsInvalidas]}})()")
        assert r == [["F", "R", "R"], 1], (tipo, r)                    # F e R valem; «Z» é inválida: a linha nova herda a operação de cima (R)
    assert _g("[G.operacaoValida('F'), G.operacaoValidaLinha('f'), G.operacaoHerdada([{operacao:'F',ativo:'A'}], 1)]") == [False, True, "I"]   # a herdada nunca é F


def test_tela_aceita_f_na_linha_em_branco_e_atualiza_o_aspecto_na_hora():
    js = open(os.path.join(RAIZ, "static", "resumo.js"), encoding="utf-8").read()
    assert "selOpVz.dataset.aceitaF = '1';" in js
    assert "congelarFicticias([row]);                                // F escolhido na linha em branco" in js
    assert "function atualizarMarcasDaLinha(tr, row)" in js and "atualizarMarcasDaLinha(tr, row);" in js
    assert "sincronizarCongeladaPorF(r.alteradas.map(i => dados[i]));" in js                 # colar F congela; sair de F descongela


def test_ocultar_ficticios_e_comentarios_tambem_em_cabos():
    html = open(os.path.join(RAIZ, "static", "resumo.html"), encoding="utf-8").read()
    assert "body.oculta-ficticios #table-cabos tr.linha-ficticia" in html and "body.oculta-comentarios #table-cabos tr.linha-comentario" in html
    assert "body.oculta-grupos #table-cabos" not in html                                    # grupos (@) só existem em Demais ativos
