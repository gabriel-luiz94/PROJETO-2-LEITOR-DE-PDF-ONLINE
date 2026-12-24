"""Nome do projeto aberto («Sem título» no default) centralizado no topo do Resumo; a barra nativa da janela leva só «OrçaCore vX»."""
import os

import config
from services import projeto_desktop as pd


def _ler(nome):
    with open(os.path.join(config.STATIC_DIR, nome), encoding="utf-8") as f:
        return f.read()


class _Janela:
    def __init__(self):
        self.titulo = None

    def set_title(self, t):
        self.titulo = t


def test_barra_nativa_so_leva_o_nome_do_programa():
    api = pd.ApiProjeto()
    api._janela = _Janela()
    for nome in ("", "Rua das Flores", "x" * 300):
        assert api.janela_titulo(nome) == {"ok": True}
        assert api._janela.titulo == f"OrçaCore v{config.APP_VERSION}"           # o nome do projeto não vai mais para a barra nativa
    api._janela = None
    assert api.janela_titulo("a") == {"ok": False}


def test_resumo_tem_o_titulo_centralizado_acima_da_barra():
    html = _ler("resumo.html")
    assert 'id="titulo-projeto"' in html and html.index('id="titulo-projeto"') < html.index('<header class="titlebar" id="titlebar">')
    css = _ler("resumo_layout.css")
    assert ".titulo-projeto {" in css and "text-align: center" in css.split(".titulo-projeto {")[1].split("}")[0]
    assert ".titlebar, .titulo-projeto, .barra-modais" in css                      # some na impressão como o resto da barra


def test_js_atualiza_o_titulo_da_pagina_e_o_default_e_sem_titulo():
    js = _ler("projeto.js")
    assert "doc.getElementById('titulo-projeto')" in js and "el.textContent = nome" in js
    assert "const e = estado(), nome = e ? e.nome : 'Sem título';" in js
    assert "el.classList.toggle('sem-titulo', !e)" in js
