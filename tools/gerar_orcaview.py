"""
tools/gerar_orcaview.py — gera static/orcaview/orcaview.html (OrçaView) a partir do HTML do CADSuite Web (v29.29) (TASK-259).

    python tools/gerar_orcaview.py caminho/CADSuite_v29_29.html

O que muda no arquivo original (nada além disto):
  1. Nome visível: «CADSuite» → «OrçaView» (título, cabeçalho, dicas, origem do .obra, diálogo de salvar). Identificadores internos — chaves de
     localStorage, `cadsuiteFile`/`cadsuitePatch` dos JSON, aplicativos XDATA (CADSUITE_*) — ficam como estão: os arquivos já gravados continuam abrindo.
  2. O .obra exportado leva o código do projeto do OrçaCore quando integrado (`window.__orcaviewProjeto`), senão '081' como antes.
  3. tools/orcaview/ponte.js é colocada num <script> no fim: ponte com o OrçaCore (regras do projeto, «Ler com o OrçaCore», «Enviar ao OrçaCore»).
     Fora do OrçaCore ela não faz nada.
O motor DWG (GNU LibreDWG/WASM, GPL-3.0-or-later) e o pdf.js (Apache-2.0) seguem embutidos, com as licenças do original.
"""
import os
import sys

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SAIDA = os.path.join(RAIZ, "static", "orcaview", "orcaview.html")           # fora de static/*.html: é um arquivo avulso (distribuível), não uma tela do OrçaCore
PONTE = os.path.join(RAIZ, "tools", "orcaview", "ponte.js")
PDF = os.path.join(RAIZ, "tools", "orcaview", "pdf.js")
MONTAR = os.path.join(RAIZ, "tools", "orcaview", "montar.js")
AUDITAR = os.path.join(RAIZ, "tools", "orcaview", "auditar.js")
NOTAS = os.path.join(RAIZ, "tools", "orcaview", "notas.js")
PDFLIB = os.path.join(RAIZ, "tools", "orcaview", "vendor", "pdf-lib.min.js")
PDFLIB_LICENCA = os.path.join(RAIZ, "tools", "orcaview", "vendor", "pdf-lib.LICENSE.md")

# (antes, depois, quantas vezes aparece) — conferido: se o original mudar, o gerador para em vez de gerar um arquivo diferente do esperado
TROCAS = [
    ("<title>CADSuite Web v29.29</title>", "<title>OrçaView</title>", 1),
    ("<header><strong>CADSuite v29</strong>", "<header><strong>OrçaView</strong>", 1),
    ("brand.textContent='CADSuite';brand.title='CADSuite Web v26.2';", "brand.textContent='OrçaView';brand.title='OrçaView';", 1),
    ("brand.title='CADSuite Web v29.29';", "brand.title='OrçaView';", 1),
    ("querySelector('strong').title='CADSuite Web v29.29';", "querySelector('strong').title='OrçaView';", 1),
    ("description:'Projeto CADSuite JSON'", "description:'Projeto OrçaView JSON'", 1),
    ("arquivo.origem='CADSuite RN'", "arquivo.origem='OrçaView RN'", 1),
    ("obra.arquivo.origem='CADSuite Leitor + RN'", "obra.arquivo.origem='OrçaView Leitor + RN'", 1),
    ("pacote de Pernambuco incluído no CADSuite", "pacote de Pernambuco incluído no OrçaView", 1),
    # TASK-276: guarda o PDF original (e a página importada) para «Exportar PDF com correções»
    ("loadProject27(j,arquivo.name.replace(/\\.pdf$/i,'')+(pdf.numPages>1?'-p'+pagina:'')+'.json');",
     "window.__pdfOrigem260={arquivo,pagina};loadProject27(j,arquivo.name.replace(/\\.pdf$/i,'')+(pdf.numPages>1?'-p'+pagina:'')+'.json');", 1),
    # TASK-274: «Abrir todas as folhas do PDF lado a lado» (a importação em si é a importarTodasPdf260 de tools/orcaview/pdf.js)
    ("""'<p><label><input type="checkbox" name="imagem"> Incluir a página como fundo visual</label></p>'+""",
     """'<p data-todas hidden><label><input type="checkbox" name="todas"> Abrir todas as folhas lado a lado</label></p>'+\n   '<p><label><input type="checkbox" name="imagem"> Incluir a página como fundo visual</label></p>'+""", 1),
    ("f.pagina.max=pdf.numPages;q('[data-total]').textContent=pdf.numPages;",
     "f.pagina.max=pdf.numPages;q('[data-total]').textContent=pdf.numPages;q('[data-todas]').hidden=pdf.numPages<2;f.todas.onchange=()=>{f.pagina.disabled=f.todas.checked};", 1),
    ("    info.textContent='Importando a página '+pagina+'…';\n    try{\n     const pag=await pdf.getPage(pagina),vp=pag.getViewport({scale:1});",
     "    info.textContent='Importando a página '+pagina+'…';\n    if(f.todas&&f.todas.checked&&typeof importarTodasPdf260==='function'){\n     f.todas.disabled=true;\n     try{await importarTodasPdf260(pdf,motor,arquivo,f,info,d,()=>cancelado,r=>{render=r});}\n     catch(e){if(cancelado)return;info.textContent='Não foi possível importar as folhas. '+e.message;bt.disabled=f.pagina.disabled=f.imagem.disabled=f.todas.disabled=false;f.pagina.disabled=f.todas.checked;}\n     return;\n    }\n    try{\n     const pag=await pdf.getPage(pagina),vp=pag.getViewport({scale:1});", 1),
    ("vetores.push({pontos:pts,fecha,cor});pontosTotais+=pts.length;continue;",
     "vetores.push({pontos:pts,fecha,cor,fundo:fundo&&!contorno});pontosTotais+=pts.length;continue;", 1),
    ("projeto:'081',nome,exportado_em", "projeto:(window.__orcaviewProjeto||'081'),nome,exportado_em", 1),
    # TASK-269: AL e operação da nota também pela layer COM o nome (INSTALANDO, REMOVENDO, REALOCANDO/REAPLICANDO; _LV = linha viva)
    ('const coresAuditarLayer={', "function corLayerPorNome(layer){const l=String(layer||'').trim().toUpperCase(),lv=/_LV$/.test(l);return /INSTALANDO/.test(l)?(lv?'#960000':'#ff0000'):/REMOVENDO/.test(l)?(lv?'#8c008c':'#ff00ff'):/REALOCANDO|REAPLICANDO/.test(l)?(lv?'#000096':'#0000ff'):'#ffffff'}\nconst coresAuditarLayer={", 1),
    ("a.col=coresAuditarLayer[val(a.r,8)]||'#ffffff';", "a.col=coresAuditarLayer[String(val(a.r,8)||'').trim().toUpperCase()]||corLayerPorNome(val(a.r,8));", 1),
    ("POSTE_EXISTENTE:'m',POSTE_MANTENDO:'m','01_INSTALANDO':'i','01_REMOVER':'r','01_REAPLICANDO':'a'})[l]||'';", "POSTE_EXISTENTE:'m',POSTE_MANTENDO:'m','01_INSTALANDO':'i','01_REMOVER':'r','01_REAPLICANDO':'a'})[l]||(/INSTALANDO/.test(l)?'i':/REMOVENDO/.test(l)?'r':/REALOCANDO|REAPLICANDO/.test(l)?'a':/EXISTENTE|MANTENDO/.test(l)?'m':'');", 1),
]


def gerar(origem: str, saida: str = SAIDA) -> str:
    with open(origem, encoding="utf-8") as f:
        html = f.read()
    for antes, depois, n in TROCAS:
        achou = html.count(antes)
        if achou != n:
            raise SystemExit(f"O CADSuite mudou: «{antes[:60]}…» aparece {achou}x (esperado {n}x). Revise tools/gerar_orcaview.py.")
        html = html.replace(antes, depois)
    with open(PONTE, encoding="utf-8") as f:
        ponte = f.read()
    if "</script>" in ponte:
        raise SystemExit("A ponte não pode conter </script>.")
    with open(PDF, encoding="utf-8") as f:
        pdf = f.read()
    if "</script>" in pdf:
        raise SystemExit("O script de PDF não pode conter </script>.")
    with open(MONTAR, encoding="utf-8") as f:
        montar = f.read()
    if "</script>" in montar:
        raise SystemExit("O script de Montar projeto não pode conter </script>.")
    with open(AUDITAR, encoding="utf-8") as f:
        auditar = f.read()
    if "</script>" in auditar:
        raise SystemExit("O script de Layers (AL) não pode conter </script>.")
    with open(NOTAS, encoding="utf-8") as f:
        notas = f.read()
    if "</script>" in notas:
        raise SystemExit("O script de Notas não pode conter </script>.")
    with open(PDFLIB, encoding="utf-8") as f:
        pdflib = f.read()
    with open(PDFLIB_LICENCA, encoding="utf-8") as f:
        pdflib_licenca = f.read()
    if "</script" in pdflib.lower() or "</script" in pdflib_licenca.lower():
        raise SystemExit("A pdf-lib não pode conter </script>.")
    html = (html.rstrip("\n") + '\n<script id="orcacore-pdf">\n' + pdf + "</script>\n"
            + '<script id="orcacore-montar">\n' + montar + "</script>\n"
            + '<script id="orcacore-auditar">\n' + auditar + "</script>\n"
            + '<script type="text/plain" id="pdfLib260">' + pdflib + "</script>\n"                    # TASK-276: pdf-lib 1.17.1 (MIT), só avaliada na 1ª exportação de PDF
            + '<script type="text/plain" id="pdfLibLicenca260">\n' + pdflib_licenca + "</script>\n"
            + '<script id="orcacore-notas">\n' + notas + "</script>\n"
            + '<script id="orcacore-ponte">\n' + ponte + "</script>\n")
    with open(saida, "w", encoding="utf-8", newline="\n") as f:
        f.write(html)
    return saida


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    print(gerar(sys.argv[1]))
