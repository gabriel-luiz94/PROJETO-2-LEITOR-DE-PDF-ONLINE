"""TASK-276 — exportar o PDF ORIGINAL com as notas de correção como anotações do PDF (pdf-lib, MIT). Os dois PDFs de `tests/fixtures/orcaview_notas_*.pdf` foram
gerados DE VERDADE no OrçaView (Chromium): o PDF de 3 páginas e o exportado depois de criar 5 notas nas páginas 1, 2 e 3."""
import os
import shutil
import subprocess

import pytest

fitz = pytest.importorskip("fitz")

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(RAIZ, "tests", "fixtures")
NODE = shutil.which("node")


@pytest.fixture(scope="module")
def pdfs():
    return fitz.open(os.path.join(FIX, "orcaview_notas_original.pdf")), fitz.open(os.path.join(FIX, "orcaview_notas_correcoes.pdf"))


def test_anotacoes_nas_paginas_certas(pdfs):
    _, novo = pdfs
    assert len(novo) == 3
    tipos = [[a.type[1] for a in p.annots()] for p in novo]
    assert tipos == [["Line", "Square", "PolyLine"], ["Ink", "FreeText"], ["FreeText"]]


def test_conteudo_e_autor(pdfs):
    _, novo = pdfs
    notas = [a for p in novo for a in p.annots()]
    assert all(a.info["title"] and a.info["content"] for a in notas)
    assert "Trocar N1 por N3" in novo[1].get_text("text") + " ".join(a.info["content"] for a in novo[1].annots())


def test_pagina_original_intacta(pdfs):
    orig, novo = pdfs
    for i in range(len(orig)):
        assert orig[i].rect == novo[i].rect
        assert orig[i].get_pixmap(dpi=60).samples == novo[i].get_pixmap(dpi=60, annots=False).samples      # sem as anotações, é o mesmo desenho
        assert orig[i].get_pixmap(dpi=60).samples != novo[i].get_pixmap(dpi=60).samples                      # com elas, as notas aparecem (têm AP próprio)


def test_script_embutido_e_licenca():
    html = open(os.path.join(RAIZ, "static", "orcaview", "orcaview.html"), encoding="utf-8").read()
    notas = open(os.path.join(RAIZ, "tools", "orcaview", "notas.js"), encoding="utf-8").read()
    lic = open(os.path.join(RAIZ, "tools", "orcaview", "vendor", "pdf-lib.LICENSE.md"), encoding="utf-8").read()
    assert lic.startswith("MIT License")
    assert 'type="text/plain" id="pdfLib260"' in html and 'id="pdfLibLicenca260"' in html
    assert html.index('id="pdfLib260"') < html.index('id="orcacore-notas"')
    for exigido in ("exportarPdf", "Exportar PDF com correções", "PDFDocument.load", "addAnnot", "__pdfOrigem260"):
        assert exigido in notas or exigido in html, exigido
    if NODE:
        assert subprocess.run([NODE, "--check", os.path.join(RAIZ, "tools", "orcaview", "notas.js")], capture_output=True, text=True).returncode == 0
