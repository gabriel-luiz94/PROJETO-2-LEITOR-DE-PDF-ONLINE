"""TASK-057 (plugin 0.19.16): vão pela linha guia, HANDLE do XData, aviso com o motivo e pareamento «NN m» por posição. A lógica roda nos testes do núcleo
(VaoPelaGuiaTests.cs); aqui o contrato no código-fonte e nas DLLs."""
import os
import re

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PLUGIN = os.path.join(RAIZ, "plugin_nanocad")


def _src(*p):
    with open(os.path.join(PLUGIN, "src", *p), encoding="utf-8") as f:
        return f.read()


def test_handle_do_xdata_e_guardado_pelo_extrator():
    nucleo = _src("Nucleo", "LeituraCadSuite.cs")
    campos = nucleo[nucleo.index("CamposXData"):nucleo.index("};", nucleo.index("CamposXData"))]
    assert '"HANDLE"' in campos
    extrator = _src("Plugin", "ExtratorDesenho.cs")
    assert "LeituraCadSuite.CamposXData.Contains(chave)" in extrator                                   # o filtro continua: só os campos da lista


def test_vao_pela_guia_e_motivo_e_pareamento_por_posicao():
    s = _src("Nucleo", "LeitorProjeto.cs")
    assert "private static Candidato VaoPelaGuia(TextoLido tl, Contexto ctx, out string motivo)" in s
    assert "Lista(por, pela.E).Add(pela); continue;" in s                                                   # só onde antes ficaria um avulso
    assert '". Motivo: " + motivo' in s and "vão criado pela linha guia" in s
    assert "CorrigirComprimentosPelaPosicao(ordem, itens, saida, regras);" in s
    for motivo in ("o texto não tem linha guia ligada a ele", "nenhuma ponta dela está em poste", "(anotado ", "a nota é de "):
        assert motivo in s, motivo


def test_versao_e_dlls():
    assert re.search(r"<Version>0\.19\.(1[6-9]|[2-9]\d)</Version>", _src("Versao.props")) or "<Version>0.20" in _src("Versao.props")
    for pasta in ("nanoCAD26", "nanoCAD5"):
        with open(os.path.join(PLUGIN, "appload", pasta, "OrcamentoNanoCAD.dll"), "rb") as f:
            dados = f.read()
        assert "vão criado pela linha guia".encode("utf-16-le") in dados, pasta                          # a DLL leva a regra nova
