"""TASK-275 — notas de correção do OrçaView (balão com seta, linha, polilinha, retângulo, mão livre) exportadas num DXF: o desenho original + as notas na layer
OC_CORRECAO, cada uma com XDATA ORCACORE. Os dois arquivos de `tests/fixtures/orcaview_notas_*.dxf` foram gerados DE VERDADE no OrçaView (Chromium): o original e o
exportado depois de criar uma nota de cada ferramenta."""
import collections
import os
import re
import shutil
import subprocess

import pytest

ezdxf = pytest.importorskip("ezdxf")

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(RAIZ, "tests", "fixtures")
NODE = shutil.which("node")


@pytest.fixture(scope="module")
def docs():
    return ezdxf.readfile(os.path.join(FIX, "orcaview_notas_original.dxf")), ezdxf.readfile(os.path.join(FIX, "orcaview_notas_correcoes.dxf"))


def test_notas_na_layer_propria_com_marca_e_cor(docs):
    _, novo = docs
    assert "OC_CORRECAO" in novo.layers and "ORCACORE" in novo.appids
    notas = [e for e in novo.modelspace() if e.dxf.layer == "OC_CORRECAO"]
    assert collections.Counter(e.dxftype() for e in notas) == {"LWPOLYLINE": 6, "LINE": 1, "MTEXT": 1}      # linha, retângulo, polilinha, mão livre, balão (caixa + seta + ponta + texto)
    ids, tipos = set(), set()
    for e in notas:
        assert e.dxf.true_color == 0xFF2A2A and e.dxf.lineweight > 0                                          # vermelho de revisão
        x = {t.value.split("=")[0]: t.value.split("=", 1)[1] for t in e.get_xdata("ORCACORE") if t.code == 1000}
        assert x["autor"] == "Revisor Teste" and re.match(r"\d{4}-\d\d-\d\dT", x["data"])
        ids.add(x["id"]); tipos.add(x["tipo"])
    assert len(ids) == 5 and tipos == {"linha", "retangulo", "polilinha", "livre", "balao"}
    texto = next(e for e in notas if e.dxftype() == "MTEXT").text
    assert texto == "Trocar N1 por N3\\Pconferir poste existente: ação"                                       # várias linhas (\P) e acentos
    mao_livre = next(e for e in notas if e.dxftype() == "LWPOLYLINE" and any(t.value == "tipo=livre" for t in e.get_xdata("ORCACORE")))
    assert 2 <= len(list(mao_livre.get_points("xy"))) <= 500                                                  # simplificada
    ret = next(e for e in notas if e.dxftype() == "LWPOLYLINE" and any(t.value == "tipo=retangulo" for t in e.get_xdata("ORCACORE")))
    assert ret.closed and len(list(ret.get_points("xy"))) == 4


def test_original_sai_identico_e_handles_unicos(docs):
    original, novo = docs
    antes = [(e.dxftype(), e.dxf.handle, e.dxf.layer, tuple(round(v, 4) for v in (e.dxf.insert if e.dxf.hasattr("insert") else (0, 0, 0)))) for e in original.modelspace()]
    depois = [(e.dxftype(), e.dxf.handle, e.dxf.layer, tuple(round(v, 4) for v in (e.dxf.insert if e.dxf.hasattr("insert") else (0, 0, 0)))) for e in novo.modelspace() if e.dxf.layer != "OC_CORRECAO"]
    assert antes == depois                                                                                   # as entidades originais, na mesma ordem, handle, layer e posição
    handles = [e.dxf.handle for e in novo.modelspace()]
    assert len(handles) == len(set(handles))
    assert {l.dxf.name for l in original.layers} <= {l.dxf.name for l in novo.layers}


def test_script_embutido_e_contrato():
    notas = open(os.path.join(RAIZ, "tools", "orcaview", "notas.js"), encoding="utf-8").read()
    html = open(os.path.join(RAIZ, "static", "orcaview", "orcaview.html"), encoding="utf-8").read()
    assert notas in html and html.index('id="orcacore-auditar"') < html.index('id="orcacore-notas"') < html.index('id="orcacore-ponte"')
    for exigido in ("Balão com seta", "'Mão livre'", "Polilinha", "Retângulo", "function simplificar", "Douglas-Peucker", "OC_CORRECAO", "ORCACORE", "Exportar DXF com correções", "structuredClone(data)",
                    "orcaview-notas-autor", "orcaview-notas-v1:", "proximo = parseInt(freshHandle(), 16)", "Seu nome (aparece nas suas notas"):
        assert exigido in notas, exigido
    if NODE:
        assert subprocess.run([NODE, "--check", os.path.join(RAIZ, "tools", "orcaview", "notas.js")], capture_output=True, text=True).returncode == 0
