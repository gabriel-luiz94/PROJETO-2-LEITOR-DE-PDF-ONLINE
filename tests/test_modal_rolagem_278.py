"""TASK-278: as janelas (modal) do resultado do orçamento cabem na tela — o corpo rola e o rodapé com Exportar/Cancelar fica sempre visível."""
import os

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _html():
    with open(os.path.join(RAIZ, "static", "resultado_orcamento.html"), encoding="utf-8") as f:
        return f.read()


def test_modal_cabe_na_tela_e_corpo_rola():
    s = _html()
    card = s[s.index(".modal-card {"):s.index("}", s.index(".modal-card {"))]
    assert "max-height: calc(100vh - 32px)" in card and "max-height: calc(100dvh - 32px)" in card
    corpo = s[s.index(".modal-body {"):s.index("}", s.index(".modal-body {"))]
    assert "overflow-y: auto" in corpo and "min-height: 0" in corpo
    assert ".modal-header, .modal-footer { flex-shrink: 0; }" in s


def test_campos_da_icp_em_grade():
    s = _html()
    i = s.index('<div class="xl-icp-grade">')
    bloco = s[i:s.index("</div>", i)]
    for rotulo in ("xl-icp-area-rotulo", "xl-icp-tipo-rotulo", "xl-icp-plano-rotulo", "xl-icp-placa-rotulo"):
        assert rotulo in bloco
