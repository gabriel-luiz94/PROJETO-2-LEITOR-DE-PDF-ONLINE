"""TASK-277 — o DXF que o OrçaView grava do que está na tela (a partir de um PDF) é lido como o PDF seria: escala 1:500/1:1000, rede pela cor do traço, postes nas
pontas, metros e páginas lado a lado. O teste monta um PDF (pymupdf) e o DXF equivalente (como o OrçaView o grava: layer PDF_FOLHAS, traços com cor verdadeira, textos
em PDF_TEXTOS) e compara os dois caminhos de leitura."""
import io

import pytest

ezdxf = pytest.importorskip("ezdxf")
pymupdf = pytest.importorskip("pymupdf")

from routers.upload import _extrair_de_bytes_dxf_completo  # noqa: E402
from services.pdf_geometria import extrair_pdf_com_geometria  # noqa: E402

CORPO = 8.0
VAO = 72.0


def _pdf(paginas):
    """paginas = [(largura, altura, [(cor_rgb, [(x,y)…])], [(texto, x, y)…])] — y para baixo (como o pymupdf)."""
    doc = pymupdf.open()
    for larg, alt, tracos, textos in paginas:
        pg = doc.new_page(width=larg, height=alt)
        for cor, pts in tracos:
            for a, b in zip(pts, pts[1:]):
                pg.draw_line(a, b, color=tuple(c / 255 for c in cor), width=1)
        for t, x, y in textos:
            pg.insert_text((x, y), t, fontsize=CORPO, color=(0, 0, 0))
    return doc


def _dxf_da_tela(paginas):
    """O que o OrçaView grava: pontos da folha com y para cima, folhas lado a lado com 72 pt de vão, traços com cor verdadeira, textos TEXT (altura = 0,7164 do corpo)."""
    doc = ezdxf.new("R2010")
    msp = doc.modelspace()
    for nome in ("PDF_FOLHAS", "PDF_GEOMETRIA", "PDF_TEXTOS"):
        doc.layers.add(nome)
    dx = 0.0
    for larg, alt, tracos, textos in paginas:
        msp.add_lwpolyline([(dx, 0), (dx + larg, 0), (dx + larg, alt), (dx, alt)], close=True, dxfattribs={"layer": "PDF_FOLHAS"})
        for cor, pts in tracos:
            msp.add_lwpolyline([(dx + x, alt - y) for x, y in pts], dxfattribs={"layer": "PDF_GEOMETRIA", "true_color": ezdxf.colors.rgb2int(cor)})
        for t, x, y in textos:
            msp.add_text(t, height=CORPO * 0.7164, dxfattribs={"layer": "PDF_TEXTOS", "insert": (dx + x, alt - y), "true_color": 0})
        dx += larg + VAO
    buf = io.StringIO()
    doc.write(buf)
    return buf.getvalue().encode("utf-8")


# 2 folhas: rede MT (vermelho) com cabo de 100 m → 1:500 (1 pt = 0,17639 m ⇒ vão de ~567 pt?) usa a anotação «38 m» ≈ 215 pt de linha
PAGINAS = [
    (800, 600, [((255, 0, 0), [(100, 300), (315, 300)]), ((0, 200, 0), [(315, 300), (315, 100)]), ((120, 120, 120), [(50, 50), (60, 50)])],
     [("CAA 2 ABC 38 m", 160, 290), ("9200D, N1", 322, 305), ("RUA SEM REDE", 400, 500)]),
    (595, 842, [((255, 0, 0), [(80, 400), (295, 400)])], [("CAA 2 ABC 38 m", 120, 390), ("12600D", 300, 405)]),
]


def test_dxf_da_tela_de_pdf_le_como_o_pdf():
    doc = _pdf(PAGINAS)
    itens_pdf, geo_pdf, escala_pdf = extrair_pdf_com_geometria(doc, None)
    linhas, geo_dxf, escala_dxf = _extrair_de_bytes_dxf_completo(_dxf_da_tela(PAGINAS), None)
    assert escala_dxf is not None and escala_dxf["denominador"] == escala_pdf["denominador"] == 500       # a escala sai igual
    assert escala_dxf["metros_por_pt"] == pytest.approx(escala_pdf["metros_por_pt"]) and escala_dxf["confirmada"] == escala_pdf["confirmada"]
    por_texto = {(i["pagina"], i["texto"]): i for i in linhas}
    assert {(i["pagina"], i["texto"]) for i in itens_pdf} == set(por_texto)                                # os mesmos textos, nas mesmas folhas
    for i in itens_pdf:
        j = por_texto[(i["pagina"], i["texto"])]
        assert j.get("_geoTipo") == i.get("_geoTipo"), i["texto"]
        for chave in ("_geo", "_poste", "_posteAprox"):                                                    # rede, poste e posição em METROS, iguais (tolerância de arredondamento)
            if chave in i or chave in j:
                a, b = i[chave], j[chave]
                assert len(a) == len(b) and all(abs(x - y) <= 1.5 for p, q in zip(a if chave == "_geo" else [a], b if chave == "_geo" else [b]) for x, y in zip(p, q)), (i["texto"], chave, a, b)
    assert any("_geo" in i for i in linhas) and any(i.get("_geoTipo") == "MT" for i in linhas)
    assert len(geo_dxf["redes"]) == len(geo_pdf["redes"]) == 3                                              # 3 traços de rede (2 MT + 1 BT), o cinza não é rede
    assert "RUA SEM REDE" in {i["texto"] for i in linhas} and "_geo" not in por_texto[(1, "RUA SEM REDE")]


def test_dxf_comum_nao_muda():
    """Um DXF sem a layer PDF_FOLHAS segue o caminho de sempre (sem escala, sem reinterpretar)."""
    doc = ezdxf.new("R2010")
    doc.modelspace().add_text("N3", height=1, dxfattribs={"insert": (0, 0)})
    buf = io.StringIO()
    doc.write(buf)
    linhas, geo, escala = _extrair_de_bytes_dxf_completo(buf.getvalue().encode("utf-8"), None)
    assert escala is None and [i["texto"] for i in linhas] == ["N3"]
