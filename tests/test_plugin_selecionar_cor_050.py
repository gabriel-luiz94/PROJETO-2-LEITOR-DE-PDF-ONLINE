"""TASK-050 e TASK-051: botão «Selecionar» (decide poste ou cabo pelo objeto), atalhos P/C/S no painel e validação por cor (liga/desliga).
O CAD não roda aqui: confere o contrato no código-fonte e nas DLLs compiladas (a lógica pura está em MapaManualTests, no núcleo)."""
import hashlib
import json
import os
import re

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PLUGIN = os.path.join(RAIZ, "plugin_nanocad")


def _src(*p):
    with open(os.path.join(PLUGIN, "src", *p), encoding="utf-8") as f:
        return f.read()


def test_versao_e_hash_conferem_com_as_dlls():
    versao = re.search(r"<Version>([^<]+)</Version>", _src("Versao.props")).group(1)
    assert f'VersaoPlugin = "{versao}"' in _src("Nucleo", "ObraArquivo.cs")
    for pasta in ("nanoCAD26", "nanoCAD5"):
        destino = os.path.join(PLUGIN, "appload", pasta)
        with open(os.path.join(destino, "versao.json"), encoding="utf-8") as f:
            manifesto = json.load(f)
        assert manifesto["versao"] == versao
        with open(os.path.join(destino, manifesto["arquivo"]), "rb") as f:
            assert manifesto["sha256"] == hashlib.sha256(f.read()).hexdigest()


def test_selecionar_decide_pelo_objeto_e_reaproveita_os_dois_fluxos():
    src = _src("Plugin", "ComandosMapa.cs")
    i = src.index('[CommandMethod("ORC_SELECIONAR_MAPA")]')
    corpo = src[i:src.index("// ── 0.19.0: validação por cor", i)]
    assert "PosteDoObjeto(s, r.ObjectId" in corpo and "LinhaDoObjeto(s, r.ObjectId, r.PickedPoint" in corpo
    assert "ColetarPonto(s, null" in corpo and "ColetarCabo(s, linha" in corpo           # Enter = poste sem símbolo
    # os dois comandos de antes seguem existindo e usam as MESMAS funções de coleta
    assert src.count("ColetarPonto(") >= 3 and src.count("ColetarCabo(") >= 2
    assert '[CommandMethod("ORC_PONTO_MAPA")]' in src and '[CommandMethod("ORC_CABO_MAPA")]' in src


def test_painel_tem_o_botao_e_os_atalhos_p_c_s():
    src = _src("Plugin", "PainelObra.cs")
    assert 'Visual.Botao("Selecionar (S)"' in src and "ORC_SELECIONAR_MAPA" in src
    assert 'Visual.Botao("Selecionar poste (P)"' in src and 'Visual.Botao("Selecionar cabo (C)"' in src
    assert re.search(r"case Keys\.P: return \"ORC_PONTO_MAPA\"", src)
    assert re.search(r"case Keys\.C: return \"ORC_CABO_MAPA\"", src)
    assert re.search(r"case Keys\.S: return \"ORC_SELECIONAR_MAPA\"", src)
    i = src.index("protected override bool ProcessCmdKey")
    corpo = src[i:src.index("internal static string ComandoDoAtalho", i)]
    assert 'Modo == "construir"' in corpo and "!Digitando()" in corpo and "base.ProcessCmdKey" in corpo   # só na montagem e fora de campo de texto


def test_validacao_por_cor_ligada_desligada_e_so_visual():
    cor = _src("Plugin", "ValidacaoPorCor.cs")
    assert "DrawableOverrule" in cor and "traits as SubEntityTraits" in cor and "Branco = 7" in cor
    assert "#if NANOCAD5" in cor and "return false;" in cor                                  # nanoCAD 5: indisponível, sem quebrar
    for op, aci in (("I", "Vermelho"), ("R", "Magenta"), ("M", "Azul"), ("*I", "VermelhoEscuro"), ("*R", "MagentaEscuro"), ("*M", "AzulEscuro")):
        assert 'case "%s": return %s;' % (op, aci) in cor
    mapa = _src("Plugin", "ComandosMapa.cs")
    assert '[CommandMethod("ORC_VALIDAR_COR")]' in mapa and "s.ValidacaoCor = !s.ValidacaoCor;" in mapa
    assert "ValidacaoCor;" in _src("Plugin", "Aplicacao.cs") and "Comandos.AplicarValidacaoCor(this)" in _src("Plugin", "Aplicacao.cs")
    painel = _src("Plugin", "PainelObra.cs")
    assert '"Validar por cor"' in painel and "ORC_VALIDAR_COR" in painel
    # padrão DESLIGADO e nada gravado no desenho: não há transação nem alteração de cor de entidade no módulo
    assert "public bool ValidacaoCor;" in _src("Plugin", "Aplicacao.cs")
    assert "StartTransaction" not in cor and "UpgradeOpen" not in cor


def test_dlls_trazem_os_comandos_novos():
    for pasta in ("nanoCAD26", "nanoCAD5"):
        with open(os.path.join(PLUGIN, "appload", pasta, "OrcamentoNanoCAD.dll"), "rb") as f:
            dados = f.read()
        assert all(comando in dados for comando in (b"ORC_SELECIONAR_MAPA", b"ORC_VALIDAR_COR", b"ORC_NOTA_COMPLETA")), pasta
    with open(os.path.join(PLUGIN, "appload", "nanoCAD5", "OrcamentoNanoCAD.dll"), "rb") as f:
        assert b"Recolorir" not in f.read()                                                   # o overrule só existe no 26


def test_comprimento_anotado_e_o_padrao_do_cabo_e_o_medido_e_alternativa():
    mapa = _src("Plugin", "ComandosMapa.cs")
    assert "MapaManual.MetrosAnotados(textos, () => TextosDoDesenhoDoComando(s))" in mapa and "false, anotado))" in mapa
    tela = _src("Plugin", "TelaCamposMapa.cs")
    assert "usado ?? anotado ?? MapaManual.UsadoPadrao(medido)" in tela                     # anotado primeiro; sem ele, o medido
    assert '"Usar o anotado (' in tela and '"Usar o medido (' in tela and "Anotado no texto: " in tela
    nuc = _src("Nucleo", "MapaManual.cs")
    assert "public static double? MetrosAnotados(" in nuc and "Construtor.ComprimentoVizinho(rotulo, ordem, desenho())" in nuc


def test_zoom_centra_pelo_target_e_nao_pelo_centro_em_coordenadas_do_desenho():
    src = _src("Plugin", "Comandos.cs")
    i = src.index("private static void ZoomVista(")
    corpo = src[i:src.index("[CommandMethod(\"ORC_ZOOM\")]", i)]
    assert "vista.Target = new Point3d((minX + maxX) / 2, (minY + maxY) / 2, vista.Target.Z);" in corpo
    assert "vista.CenterPoint = new Point2d(0, 0);" in corpo


def test_nota_completa_usa_pre_selecao_antes_de_pedir_o_alvo():
    src = _src("Plugin", "ComandosMapa.cs")
    i = src.index('[CommandMethod("ORC_NOTA_COMPLETA", CommandFlags.UsePickSet)]')
    corpo = src[i:src.index("// ── 0.19.0: validação por cor", i)]
    assert corpo.index("ed.SelectImplied()") < corpo.index("ed.GetSelection(") < corpo.index("ed.GetEntity(")
    assert "ColetarPonto(s, poste, ref ultimaOp, nota)" in corpo
    assert "ColetarCabo(s, linha, pontos, segmento, ref ultimaOp, nota)" in corpo
    assert 'Visual.Botao("Selecionar nota completa"' in _src("Plugin", "PainelObra.cs")
