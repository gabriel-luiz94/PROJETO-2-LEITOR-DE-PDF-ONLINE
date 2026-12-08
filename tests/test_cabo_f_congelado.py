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
            assert '"versao": "0.19.15"' in f.read()
