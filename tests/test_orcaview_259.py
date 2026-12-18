"""TASK-259 — OrçaView (o CADSuite Web v29.29 renomeado) dentro do OrçaCore: arquivo único servido em /orcaview e baixável em /orcaview/baixar, ponte
com o OrçaCore (regras do projeto, «Ler com o OrçaCore», «Enviar ao OrçaCore»), botões «Baixar OrçaView» (ao lado do Plugin nanoCAD) e «Visualizador»
(Leitor e Resumo). O OrçaView continua funcionando sozinho (celular/offline). A parte de navegador (Chromium) foi conferida à mão: ver a TASK."""
import importlib.util
import json
import os
import re
import shutil
import subprocess

import pytest
from fastapi.testclient import TestClient

import config

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATIC = config.STATIC_DIR
HTML = os.path.join(STATIC, "orcaview", "orcaview.html")
NODE = shutil.which("node")


def _ler(*p):
    with open(os.path.join(*p), encoding="utf-8") as f:
        return f.read()


@pytest.fixture(scope="module")
def orcaview():
    return _ler(HTML)


def _gerador():
    spec = importlib.util.spec_from_file_location("gerar_orcaview", os.path.join(RAIZ, "tools", "gerar_orcaview.py"))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def test_nome_novo_e_identificadores_internos_preservados(orcaview):
    assert "<title>OrçaView</title>" in orcaview and "<header><strong>OrçaView</strong>" in orcaview
    assert "CADSuite Web v" not in orcaview and "CADSuite v29" not in orcaview               # nenhum nome antigo visível
    assert "Projeto OrçaView JSON" in orcaview and "OrçaView RN" in orcaview
    for interno in ("cadsuiteFile", "cadsuitePatch", "CADSUITE_REDE", "cadsuite.leitor.081.v1"):
        assert interno in orcaview, interno                                                   # arquivos já gravados continuam abrindo
    assert "projeto:(window.__orcaviewProjeto||'081')" in orcaview


def test_motores_e_licencas_continuam_embutidos(orcaview):
    for id_ in ("dwgWasm49", "dwgLicenca49", "pdfApi48", "pdfWorker48", "pdfLicencas48", "motores-leitura-cad"):
        assert f'id="{id_}"' in orcaview, id_
    assert "GNU LibreDWG" in orcaview and "GPL-3.0-or-later" in orcaview and "Apache License" in orcaview
    assert orcaview.count('id="orcacore-ponte"') == 1 and orcaview.rstrip().endswith("</script>")


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_scripts_do_orcaview_e_do_orcacore_com_sintaxe_valida(orcaview, tmp_path):
    ponte = re.search(r'<script id="orcacore-ponte">\n(.*)</script>\s*$', orcaview, re.S).group(1)
    assert ponte == _ler(RAIZ, "tools", "orcaview", "ponte.js")                                # o arquivo servido leva a ponte do repositório
    arq = tmp_path / "ponte.js"
    arq.write_text(ponte, encoding="utf-8")
    for caminho in (str(arq), os.path.join(STATIC, "orcaview_app.js")):
        r = subprocess.run([NODE, "--check", caminho], capture_output=True, text=True)
        assert r.returncode == 0, r.stderr


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_pdf_melhorado_260_embutido_e_valido(orcaview, tmp_path):
    """TASK-260: texto com largura/altura reais, cor de texto de fonte CID e áreas preenchidas como HATCH."""
    pdf = re.search(r'<script id="orcacore-pdf">\n(.*?)</script>', orcaview, re.S).group(1)
    assert pdf == _ler(RAIZ, "tools", "orcaview", "pdf.js")
    assert orcaview.index('id="orcacore-pdf"') < orcaview.index('id="orcacore-ponte"')
    assert "vetores.push({pontos:pts,fecha,cor,fundo:fundo&&!contorno})" in orcaview
    arq = tmp_path / "pdf.js"
    arq.write_text(pdf, encoding="utf-8")
    r = subprocess.run([NODE, "--check", str(arq)], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    assert "'HATCH'" in pdf and "SOLID" in pdf and "[41," in pdf and "fluxoDeCores" in pdf
    assert "function trechosPorCor" in pdf and "function posDoTexto" in pdf          # item com trechos de cores diferentes é dividido (não herda a cor do vizinho)


def test_montar_projeto_260_embutido_cores_e_contrato(orcaview, tmp_path):
    """TASK-260: «Montar projeto» (pontos, cabos, I/R/M e linha viva) no OrçaView, saída no formato que o OrçaCore importa."""
    montar = re.search(r'<script id="orcacore-montar">\n(.*?)</script>', orcaview, re.S).group(1)
    assert montar == _ler(RAIZ, "tools", "orcaview", "montar.js")
    assert orcaview.index('id="orcacore-pdf"') < orcaview.index('id="orcacore-montar"') < orcaview.index('id="orcacore-ponte"')
    if NODE:
        arq = tmp_path / "montar.js"
        arq.write_text(montar, encoding="utf-8")
        r = subprocess.run([NODE, "--check", str(arq)], capture_output=True, text=True)
        assert r.returncode == 0, r.stderr
    # cores da AuditaLayers = as do comando AL do próprio OrçaView (instalar vermelho, remover magenta, reaplicar/manter azul; LV mais escuro)
    for layer, cor in (("POSTE_INSTALANDO", "#ff0000"), ("POSTE_INSTALANDO_LV", "#960000"), ("POSTE_REAPLICANDO", "#0000ff"),
                       ("POSTE_REAPLICANDO_LV", "#000096"), ("POSTE_REMOVENDO", "#ff00ff"), ("POSTE_REMOVENDO_LV", "#8c008c")):
        assert f"{layer}:'{cor}'" in orcaview.split('id="orcacore-montar"')[0], layer                  # tabela do CADSuite
        assert f"{layer}: '{cor}'" in montar, layer                                                    # a mesma no Montar projeto
    assert "'F': '#ffffff'" in montar and "return POR_LAYER[l] || (/INSTALANDO/.test(l)" in montar            # o resto é branco
    for op in ("'I'", "'*I'", "'R'", "'*R'", "'M'", "'*M'", "'F'"):
        assert op in montar
    for exigido in ("prepararExportacao41(modo, true)", "prepararExportacao41(modo, false)", "montarObraCad(base,", "orcaview_montagem", "grupoDecl", "grupoDe: gid"):
        assert exigido in montar, exigido
    # modos do plugin («Selecionar poste / cabo»): só texto, texto + ponto/cabo (Enter vai ao próximo) e digitar; texto escolhido fica colorido na hora
    for exigido in ("Só texto", "Texto + ponto/cabo", "'texto-p'", "'texto-c'", "'pt-p'", "'pt-c'", "function marcarTexto", "function clicarPt",
                    "function concluirAtual", "aplicarCores", "Pré-montar pela leitura", "definirOp"):
        assert exigido in montar, exigido
    ponte = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    assert "window.OrcaViewPonte = {" in ponte and "enviar: enviarAoOrcaCore" in ponte                                 # «Enviar ao OrçaCore» do Montar projeto


def test_obra_montada_no_orcaview_e_importavel_no_orcacore():
    """Arquivo gerado de verdade pelo Montar projeto (Chromium, leitura Leitor + RN de um desenho com postes I/R/*I e dois cabos)."""
    from services import obras_arquivo as oa
    env = json.loads(_ler(RAIZ, "tests", "fixtures", "orcaview_montagem.obra"))
    assert env["origem"] == "OrçaView · Montar projeto" and env["orcaview_montagem"]["versao"] == 1
    pronta = oa.validar_importacao(env, "081")
    for chave in ("cabos", "outros"):
        assert pronta["dados"][chave] == env["dados"][chave], f"{chave}: a importação descartou campos"
    outros, cabos = env["dados"]["outros"], env["dados"]["cabos"]
    decl = [r for r in outros if r.get("grupoDecl")]
    assert [r["ativo"] for r in decl] == ["@P1", "@P2", "@P3"] and all(r["congelada"] for r in decl)
    gids = {r["gid"] for r in decl}
    membros = [r for r in outros if not r.get("grupoDecl")]
    assert all(r["grupoDe"] in gids and ("_poste" in r or "_posteAprox" in r) for r in membros)
    assert {r["operacao"] for r in membros} == {"I", "R", "*I"}                                         # instalar, remover e linha viva
    assert all(r["entidade"] == "CABO" and len(r["_geo"]) >= 2 and r["_geoTipo"] == "MT" and r["ativo"].endswith(" m") for r in cabos)
    assert any(c.get("vinculoEstruturas") for c in cabos)                                               # vínculo cabo ↔ estrutura calculado pelas regras


def test_obra_montada_por_texto_e_poste_no_orcaview_e_importavel():
    """Fluxo «Texto + ponto/cabo» (clica no poste, nos textos, Enter; depois no cabo): gerado de verdade no Chromium."""
    from services import obras_arquivo as oa
    env = json.loads(_ler(RAIZ, "tests", "fixtures", "orcaview_montagem_texto.obra"))
    pronta = oa.validar_importacao(env, "081")
    assert pronta["dados"]["outros"] == env["dados"]["outros"] and pronta["dados"]["cabos"] == env["dados"]["cabos"]
    outros, (cabo,) = env["dados"]["outros"], env["dados"]["cabos"]
    membros = [r for r in outros if not r.get("grupoDecl")]
    assert [(r["ativo"], r["operacao"], r["entidade"]) for r in membros] == [("9200D, N1", "I", "POSTE"), ("12600D", "R", "POSTE"), ("N3", "R", "ESTRUTURA")]
    assert cabo["_geo"] == [[1000, 2000], [1040, 2000]] and cabo["ativo"] == "3xA35P(7,94)-13,8kV 40 m" and cabo["vinculoEstruturas"]


def test_rotas_orcaview_e_baixar():
    cli = TestClient(__import__("app").app)
    r = cli.get("/orcaview")
    assert r.status_code == 200 and "text/html" in r.headers["content-type"] and r.headers["cache-control"] == "no-cache" and b"<title>" in r.content[:400]
    d = cli.get("/orcaview/baixar")
    assert d.status_code == 200 and "attachment" in d.headers["content-disposition"] and "Or%C3%A7aView.html" in d.headers["content-disposition"]
    assert len(d.content) == len(r.content) == os.path.getsize(HTML)
    j = cli.get("/static/orcaview_app.js")
    assert j.status_code == 200 and "no-cache" in j.headers.get("cache-control", "").lower()


def test_botoes_no_leitor_e_no_resumo():
    idx, res, sc = _ler(STATIC, "index.html"), _ler(STATIC, "resumo.html"), _ler(STATIC, "script.js")
    i = idx.index('id="btn-plugin-nanocad"')
    assert 'id="btn-baixar-orcaview"' in idx[i:i + 1400] and "OrcaViewApp.baixar()" in idx and "Baixar OrçaView</button>" in idx             # ao lado do Plugin nanoCAD
    assert 'id="btn-orcaview"' in idx and 'id="visualizar-orcaview"' in idx and "/static/orcaview_app.js" in idx
    assert "OrcaViewApp.abrir(currentFile)" in sc and "visualizarBtn.classList.remove('hidden')" in sc and "visualizarBtn.classList.add('hidden')" in sc
    assert 'id="btn-visualizar-orcaview"' in res and "OrcaViewApp.escolherEAbrir()" in res and "/static/orcaview_app.js" in res
    assert res.index('id="btn-visualizar-orcaview"') > res.index('id="cfg-ferramentas"')                                                   # TASK-338: no painel Configurações (Ferramentas)


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_preparar_arquivo_para_o_orcaview():
    script = """
globalThis.window = globalThis; globalThis.showToast = () => {}; globalThis.addEventListener = () => {};
require(process.argv[1]);
const A = window.OrcaViewApp;
const f = (n, c) => new File([c || 'x'], n);
(async () => {
  const out = {};
  for (const n of ['a.dxf', 'a.json', 'a.obra', 'a.pdf', 'a.txt']) { const m = await A.prepararMensagem(f(n)); out[n] = [m.formato, m.nome || null, !!m.aviso]; }
  out.dwgSemConversor = (await A.prepararMensagem(f('a.dwg'))).formato;
  window.DwgLocal = { converter: async a => new File(['dxf'], a.name.replace(/\\.dwg$/i, '.dxf')) };
  const d = await A.prepararMensagem(f('Obra.DWG'));
  out.dwg = [d.formato, d.nome, d.nomeOriginal, d.bytes.byteLength];
  out.nenhum = await A.prepararMensagem(null);
  process.stdout.write(JSON.stringify(out));
})();
"""
    r = subprocess.run([NODE, "-e", script, os.path.join(STATIC, "orcaview_app.js")], capture_output=True, text=True, timeout=60)
    assert r.returncode == 0, r.stderr
    assert json.loads(r.stdout) == {"a.dxf": ["dxf", "a.dxf", False], "a.json": ["json", "a.json", False], "a.obra": ["json", "a.obra", False], "a.pdf": ["pdf", "a.pdf", False],
                                    "a.txt": ["aviso", None, True], "dwgSemConversor": "aviso", "dwg": ["dwg-convertido", "Obra.dxf", "Obra.DWG", 3], "nenhum": None}


def test_pdf_abre_no_orcaview_e_ir_para_o_orcacore_263():
    """TASK-263: PDF do «Visualizador» chega ao OrçaView (que pergunta a página); «Ir para o OrçaCore» enche o Resumo com a montagem."""
    ponte = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    assert "d.formato === 'pdf'" in ponte and "$('arquivoPdf48')" in ponte and "entrada.files = dt.files" in ponte
    assert "ir: (nomeArquivo, texto)" in ponte and "ir: true" in ponte
    assert "text: 'Ir para o OrçaCore'" in ponte and "oc-ir-exportacao" in ponte and "window.OrcaViewPonte.ir(obra.nome_arquivo" in ponte   # «Ler com o OrçaCore» e Exportar .obra
    montar = _ler(RAIZ, "tools", "orcaview", "montar.js")
    assert "'Ir para o OrçaCore'" in montar and "exportar('ir')" in montar
    app = _ler(STATIC, "orcaview_app.js")
    assert "function irParaOrcaCore" in app and "orcaview_obra_pendente" in app and "if (d.ir) return irParaOrcaCore(d)" in app
    resumo = _ler(STATIC, "resumo.js")
    assert "window.carregarObraDoOrcaView = carregarObraDoOrcaView" in resumo
    assert "restoreObraSnapshot(d.dados)" in resumo.split("async function carregarObraDoOrcaView")[1].split("window.carregarObraDoOrcaView")[0]
    assert "localStorage.getItem('orcaview_obra_pendente')" in resumo and "localStorage.removeItem('orcaview_obra_pendente')" in resumo


def test_ponte_so_age_integrada_e_usa_as_rotas_do_orcacore():
    p = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    assert "if (!http) return;" in p and "location.protocol === 'http:'" in p                    # arquivo local/celular: não faz nada
    assert "/api/plugin/regras?projeto=" in p and "'/upload?projeto='" in p and "orcaview-obra" in p and "orcaview-arquivo" in p and "orcaview-pronto" in p
    assert "e.origin !== location.origin" in p                                                   # só mensagens da mesma origem
    a = _ler(STATIC, "orcaview_app.js")
    assert "e.origin !== raiz.location.origin" in a and "input-importar-json" in a and "DwgLocal.converter" in a


def test_gerador_confere_o_original_e_aplica_as_trocas(tmp_path):
    g = _gerador()
    fake = "<!doctype html>" + "".join(antes + "\n" for antes, _d, n in g.TROCAS for _ in range(n))
    origem = tmp_path / "cadsuite.html"
    origem.write_text(fake, encoding="utf-8")
    saida = tmp_path / "orcaview.html"
    g.gerar(str(origem), str(saida))
    novo = saida.read_text(encoding="utf-8")
    assert "<title>OrçaView</title>" in novo and "CADSuite Web v29.29" not in novo and novo.count('id="orcacore-ponte"') == 1
    origem.write_text(fake.replace("<title>CADSuite Web v29.29</title>", "<title>Outro</title>"), encoding="utf-8")       # o CADSuite mudou: o gerador recusa
    with pytest.raises(SystemExit):
        g.gerar(str(origem), str(saida))


def test_motores_embutidos_nao_ficam_para_tras_do_orcacore(orcaview):
    """O OrçaView leva cópias dos módulos de regras do OrçaCore. Estes estão idênticos hoje; se um deles mudar no OrçaCore, regenere o OrçaView
    (tools/gerar_orcaview.py com a versão nova do CADSuite) em vez de deixar o OrçaView ler diferente. Divergências conhecidas ficam limitadas."""
    H = re.sub(r"\s+", "", orcaview)

    def faltando(modulo):
        n = re.sub(r"\s+", "", _ler(STATIC, modulo))
        janelas = [n[i:i + 400] for i in range(0, max(1, len(n) - 400), 400)]
        return sum(1 for j in janelas if j not in H), len(janelas)
    for modulo in ("regras_arquivo.js", "anotacao_cabos.js", "ativo_parametros.js", "anotacao_outros.js", "convencao_postes.js", "dicionario_cabos.js"):
        assert faltando(modulo)[0] == 0, modulo + " mudou no OrçaCore: o OrçaView embutido está desatualizado"
    assert faltando("vinculacao_regras.js")[0] <= 1                  # só `nomes_relatorio` (TASK-257, relatório Excel), que não afeta a leitura
    assert faltando("regras_leitor_engine.js")[0] <= 5               # o motor do OrçaView tem os ganchos das notas RN


def test_qualidade_do_desenho_e_cabecalho_compacto_no_orcacore():
    """Dentro do OrçaCore: modo «Completo» por padrão (o arquivo baixado mantém o «Equilibrado» do original), sem sobrescrever a escolha do usuário;
    o chip e o botão da ponte ficam na linha do nome (antes quebravam linha e tiravam altura do desenho)."""
    pt = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    assert "if (!lerLocal('cad-perf29') && typeof perf29 !== 'undefined') perf29.mode = 'full';" in pt
    assert "marca.after(grupo)" in pt and "display:inline-flex" in pt and "flex:0 0 auto" in pt
    assert pt.index("perf29.mode = 'full'") < pt.index("ativo = await carregarRegras()")        # antes do primeiro desenho
    assert "perf29={mode:'balanced'" in _ler(HTML)                                                # o padrão do arquivo baixado não mudou


def test_al_e_montar_colorem_pela_layer_com_o_nome_269(orcaview, tmp_path):
    """TASK-269: AL (AuditaLayer), operação da nota e «Montar projeto» também reconhecem layers pelo NOME (01_INSTALANDO, MT_REMOVENDO_LV…)."""
    import re as _re
    f1 = _re.search(r"function corLayerPorNome\(layer\)\{.*?\}\n", orcaview).group(0)
    f2 = _re.search(r"function operacaoLayer52\(layer\)\{.*?\n\}\n", orcaview, _re.S).group(0)
    assert "a.col=coresAuditarLayer[String(val(a.r,8)||'').trim().toUpperCase()]||corLayerPorNome(val(a.r,8));" in orcaview
    from tools.gerar_orcaview import TROCAS
    assert sum(1 for a, b, n in TROCAS if "corLayerPorNome" in b or "REALOCANDO|REAPLICANDO" in b) == 3          # o gerador refaz as mesmas trocas
    if NODE:
        arq = tmp_path / "al.js"
        arq.write_text(f1 + f2 + "console.log(JSON.stringify(['POSTE_INSTALANDO','01_INSTALANDO','rede_instalando_lv','MT_REMOVENDO','POSTE_REMOVENDO_LV',"
                       "'BT_REALOCANDO','X_REAPLICANDO_LV','TXT_RUAS'].map(l=>[corLayerPorNome(l),operacaoLayer52(l)])))", encoding="utf-8")
        r = subprocess.run([NODE, str(arq)], capture_output=True, text=True)
        assert json.loads(r.stdout) == [["#ff0000", "i"], ["#ff0000", "i"], ["#960000", "i"], ["#ff00ff", "r"], ["#8c008c", "r"],
                                        ["#0000ff", "a"], ["#000096", "a"], ["#ffffff", ""]]


def test_montar_como_plugin_e_auxiliar_layers_271(orcaview, tmp_path):
    """TASK-271: «Poste + textos» monta como o «montar do zero» do plugin (seleciona o poste e as anotações, Enter lê pelas regras e abre a janela
    de campos L/texto/operação) e o painel «Layers (AL)» move textos para as layers de instalando/removendo/reaplicando (e LV) do projeto."""
    montar = _ler(RAIZ, "tools", "orcaview", "montar.js")
    auditar = re.search(r'<script id="orcacore-auditar">\n(.*?)</script>', orcaview, re.S).group(1)
    assert auditar == _ler(RAIZ, "tools", "orcaview", "auditar.js")
    assert orcaview.index('id="orcacore-montar"') < orcaview.index('id="orcacore-auditar"') < orcaview.index('id="orcacore-ponte"')
    for exigido in ("async function camposDosTextos", "function janelaCampos", "function escolherTexto", "async function confirmarPoste",
                    "async function editarPonto", "lerObraCad(", "Confirmar ponto (Ctrl+Enter)", "+ Novo campo", "+ Nova linha", "Todos:"):
        assert exigido in montar, exigido
    for exigido in ("'Instalando'", "'Removendo'", "'Reaplicando'", "'Fora'", "Mover selecionados", "Alternar LV", "Apontar no desenho",
                    "POSTE_INSTALANDO_LV", "POSTE_REMOVENDO_LV", "POSTE_REAPLICANDO_LV", "setTag(r, 8, alvo)", "snapshot()", "window.OrcaViewLayers"):
        assert exigido in auditar, exigido
    if NODE:
        for nome, src in (("montar.js", montar), ("auditar.js", auditar)):
            arq = tmp_path / nome
            arq.write_text(src, encoding="utf-8")
            r = subprocess.run([NODE, "--check", str(arq)], capture_output=True, text=True)
            assert r.returncode == 0, r.stderr


def test_layers_suspeitos_272_embutido_e_contrato(orcaview, tmp_path):
    """TASK-272: aba «Suspeitos» no Layers (AL): 4 motivos, aceitar/ignorar, aceitar todas num só Ctrl+Z, aviso (que nunca bloqueia) antes de ler/enviar/exportar."""
    auditar = _ler(RAIZ, "tools", "orcaview", "auditar.js")
    assert auditar in orcaview
    for exigido in ("'Suspeitos'", "Anotação de poste fora de operação", "Operação diferente das outras notas do poste", "Cor do texto contradiz a layer",
                    "Em layer de operação, mas sem regra", "Aceitar todas as sugestões", "'Ignorar'", "semSnapshot", "function detectar", "async function analisar",
                    "orcaview-suspeitos-v1", "abrirSuspeitos", "suspeitos,", "Layers (AL)' + (n"):
        assert exigido in auditar, exigido
    ponte = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    for exigido in ("async function conferirSuspeitos", "Há ' + n + ' anotações suspeitas de layer. Revisar antes?", "'Enviar assim'", "L.abrirSuspeitos()",
                    "if (!(await conferirSuspeitos())) return;", "formExportacao47"):
        assert exigido in ponte, exigido
    assert ponte.count("await conferirSuspeitos()") >= 4                                              # Ler, Enviar, Ir (Exportar) e o Baixar .obra
    if NODE:
        arq = tmp_path / "auditar.js"
        arq.write_text(auditar, encoding="utf-8")
        assert subprocess.run([NODE, "--check", str(arq)], capture_output=True, text=True).returncode == 0


def test_ler_com_orcacore_le_a_tela_e_pergunta_ir_ou_criar_obra_274(orcaview):
    """TASK-274: «Ler com o OrçaCore» lê o que está NA TELA (PDF, DXF ou DWG, com as edições) — não o arquivo original — e pergunta: Ir para o OrçaCore
    (fecha o OrçaView e abre o Resumo preenchido) ou Criar .obra. Todas as folhas do PDF podem abrir lado a lado."""
    ponte = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    for exigido in ("async function dxfDaTela", "outputDxf27(veioDePdf() ? copiaDeLeituraDePdf() : data,", "const temDesenho", "Ir para o OrçaCore? Ou criar um arquivo .obra.", "text: 'Criar .obra'",
                    "Leitura pelo OrçaCore", "window.close()"):
        assert exigido in ponte, exigido
    assert "source27.original" not in ponte                                                     # não lê mais o arquivo original
    app = _ler(STATIC, "orcaview_app.js")
    assert "fecharVisualizacaoDe(CHAVE)" in app and "AbrirNaApp.fechar()" in app
    assert "fecharVisualizacaoDe" in _ler(STATIC, "abrir_na_app.js")
    pdf = _ler(RAIZ, "tools", "orcaview", "pdf.js")
    for exigido in ("window.importarTodasPdf260 = async function", "LIMITE = 60", "VAO = 72", "lado a lado"):
        assert exigido in pdf, exigido
    assert 'name="todas"> Abrir todas as folhas lado a lado' in orcaview and "importarTodasPdf260(pdf,motor,arquivo,f,info,d,()=>cancelado" in orcaview


def test_dxf_da_tela_de_pdf_leva_rede_folhas_e_cores_originais_277(orcaview):
    """TASK-277: o DXF de «Ler com o OrçaCore» a partir de um PDF leva layers de rede pela cor, a tabela de folhas (PDF_FOLHAS) e as cores originais dos textos."""
    ponte = _ler(RAIZ, "tools", "orcaview", "ponte.js")
    for exigido in ("function copiaDeLeituraDePdf", "const veioDePdf", "'REDE_' + tipo", "'PDF_FOLHAS'", "cor_mt != null ? cfg.cor_mt : COR_REDE.MT", "structuredClone(data)", "dxfDaTela: () => dxfDaTela()"):
        assert exigido in ponte, exigido
    pdf = _ler(RAIZ, "tools", "orcaview", "pdf.js")
    for exigido in ("window.__folhasPdfPendente", "j.folhasPdf = pendente", "VAO = 72", "[420, '0']", "cor ORIGINAL do PDF", "layer !== 'PDF_TEXTOS'"):
        assert exigido in pdf, exigido
    assert "clarear(r.c)" not in pdf and "clarear(cor)" not in pdf.split("window.importarTodasPdf260")[0]      # a cor original vai para o DXF; clarear() é só da tela
    pg = _ler(RAIZ, "services", "pdf_geometria.py")
    assert "def extrair_dxf_de_pdf" in pg and "LAYER_FOLHAS" in pg and "def enriquecer_paginas" in pg

