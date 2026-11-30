"""services/exportar_relatorio_xlsx.py — "Exportar Excel" DETALHADO do Resultado do Orçamento (TASK-256); o SIMPLES é o services/exportar_xlsx.py (só ODI e ODD).

Abas: Título (o cabeçalho) · ODI e ODD (layout SAP de sempre, com as linhas da tela) · Relatório ODI (totalizador dos ativos instalando das tabelas Cabos e
Demais Ativos, por nome e LM/LV, com a unidade; reaplicados marcados; em vermelho o não encontrado na base e a quantidade fora do comum) · Relatório ODD (lista da DESAT2 da ICP) · Relatório unificado (formato do PDF da nota, com fórmulas que
leem as abas ODI e ODD).
"""
import io

from services import icp_mapa
from services import perfil_exportacao as pe
from services.exportar_xlsx import ErroExportacao, _planilha, _validar

FONTE = "Arial"
AZUL, CINZA_CLARO, CINZA_TXT = "305496", "D9E1F2", "7F7F7F"


def _estilos():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    fina = Side(style="thin", color="BFBFBF")
    return {"Font": Font, "Fill": PatternFill, "Al": Alignment, "borda": Border(left=fina, right=fina, top=fina, bottom=fina), "Border": Border, "Side": Side}


def _cab(ws, linha, nomes, s, cor=AZUL):
    for j, h in enumerate(nomes, 1):
        c = ws.cell(linha, j, h)
        c.font = s["Font"](name=FONTE, bold=True, color="FFFFFF")
        c.fill = s["Fill"]("solid", fgColor=cor)
        c.border = s["borda"]
        c.alignment = s["Al"](horizontal="center", vertical="center", wrap_text=True)


def _linha(ws, linha, valores, s, centro=(), negrito=False, cor=None):
    for j, v in enumerate(valores, 1):
        c = ws.cell(linha, j, v)
        if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
            c.data_type = "s"
        c.font = s["Font"](name=FONTE, bold=negrito, color=cor or "000000")
        c.border = s["borda"]
        c.alignment = s["Al"](horizontal="center" if j in centro else "left", vertical="top", wrap_text=True)


def _nota(ws, linha, texto, col=1):
    from openpyxl.styles import Font
    c = ws.cell(linha, col, texto)
    c.font = Font(name=FONTE, italic=True, color=CINZA_TXT)


def _larguras(ws, larguras):
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _num(v):
    try:
        f = round(float(v), 4)
    except (TypeError, ValueError):
        return v
    return int(f) if f == int(f) else f


# ─────────────────────────── Título ───────────────────────────

CAMPOS_TITULO = ("nota", "titulo", "sap", "bairro", "municipio", "utd", "utep", "projetista", "data")


def _aba_titulo(wb, cab, perfil, s):
    """Só o cabeçalho do relatório: nº da nota, título, nº SAP, bairro, município, UTD, UTEP, projetista e data (rótulos do perfil)."""
    ws = wb.active
    ws.title = "Título"
    rotulos = {x["chave"]: x["tela"] for x in perfil["cabecalho"]}
    refs = {}
    for l, chave in enumerate([c for c in CAMPOS_TITULO if c in rotulos], 1):
        a = ws.cell(l, 1, rotulos[chave])
        a.font = s["Font"](name=FONTE, bold=True)
        a.fill = s["Fill"]("solid", fgColor=CINZA_CLARO)
        a.border = s["borda"]
        b = ws.cell(l, 2, str(cab.get(chave) or "").strip())
        b.font = s["Font"](name=FONTE)
        b.border = s["borda"]
        refs[chave] = f"'Título'!$B${l}"
    _larguras(ws, [16, 44])
    return refs


# ─────────────────────────── Relatório ODI ───────────────────────────

OPS_ODI = {"I": ("LM", False), "*I": ("LV", False), "M": ("LM", True), "*M": ("LV", True)}


def _itens_da_linha_outros(texto, conv_postes=None):
    """Itens de uma linha de Demais Ativos com o nome COMO FOI DIGITADO e a quantidade, separados como o cálculo separa (services/anotacao_outros)."""
    from services.anotacao_outros import dividir_linha
    from services.orcamento_calc import _classico_outros
    return dividir_linha(texto, _classico_outros, conv_postes)


def totalizar_tabelas(tabelas, conv_postes=None) -> dict:
    """Relatório ODI a partir das tabelas Cabos e Demais Ativos: {"cabos": [...], "outros": [...]}, cada linha {ativo, qtd, modo, obs}, somando todas as
    ocorrências do mesmo nome no mesmo modo. I/M = LM, *I/*M = LV; M/*M = reaplicado (cabo: comprimento em m; poste em linha M não conta, como no cálculo)."""
    from services.anotacao_cabos import _RE_SEPARA
    from services.anotacao_outros import eh_poste
    saida = {"cabos": {}, "outros": {}}
    for tipo in ("cabos", "outros"):
        for row in (tabelas or {}).get(tipo) or []:
            if not isinstance(row, dict):
                continue
            op = str(row.get("operacao") or "").strip().upper()
            texto = str(row.get("ativo") or "").strip()
            if op not in OPS_ODI or not texto:
                continue
            modo_, reaplicado = OPS_ODI[op]
            if tipo == "cabos":
                m = _RE_SEPARA.match(texto)
                itens = [(m.group(1).strip(), float(m.group(2).replace(",", ".")))] if m else [(texto, 0.0)]
                obs = "CABO REAPLICADO" if reaplicado else ""
            else:
                itens = [(n, q) for n, q in _itens_da_linha_outros(texto, conv_postes) if not (reaplicado and eh_poste(n.upper(), conv_postes))]
                obs = "ITEM REAPLICADO" if reaplicado else ""
            for nome, q in itens:
                k = (nome.upper(), modo_, obs)
                x = saida[tipo].setdefault(k, {"ativo": nome, "qtd": 0.0, "modo": modo_, "obs": obs})
                x["qtd"] += q
    ordem = lambda x: (x["modo"] != "LM", x["obs"] != "")
    return {t: sorted(v.values(), key=ordem) for t, v in saida.items()}


def _totalizar_entidades(entidades) -> dict:
    """Sem as tabelas (pedido de um .obra antigo): o mesmo total, pelos ativos que o cálculo leu."""
    saida = {"cabos": {}, "outros": {}}
    for e in entidades or []:
        if not icp_mapa.instalando(e.get("operacao")):
            continue
        tipo = "cabos" if e.get("origem") == "CABOS" else "outros"
        modo_ = icp_mapa.modo(e.get("operacao"))
        q = float(e.get("comprimento") or 0) if tipo == "cabos" and e.get("comprimento") else float(e.get("qtd") or 0)
        x = saida[tipo].setdefault((e["ativo"], modo_), {"ativo": e["ativo"], "qtd": 0.0, "modo": modo_, "obs": ""})
        x["qtd"] += q
    return {t: sorted(v.values(), key=lambda x: x["modo"] != "LM") for t, v in saida.items()}


QTD_FORA_DO_COMUM = 100          # demais ativos: quantidade a partir disso numa linha é quase sempre erro de digitação (ex.: "12600 CE2" = 12600 × CE2)


def _alertas(x, tipo, nao_encontrados) -> list:
    """Avisos da linha do Relatório ODI: ativo que o cálculo não achou na base e quantidade fora do comum (demais ativos)."""
    saida = []
    if x["ativo"].strip().upper() in nao_encontrados:
        saida.append("NÃO ENCONTRADO NA BASE")
    if tipo == "outros" and x["qtd"] >= QTD_FORA_DO_COMUM:
        saida.append("QUANTIDADE FORA DO COMUM")
    return saida


def _aba_rel_odi(wb, total, s, nao_encontrados=()):
    """Totalizador dos ativos instalando: CABOS e DEMAIS ATIVOS, cada um com ATIVO · QTD · UN (m ou UN) · MODO · OBSERVAÇÃO.
    Linha em vermelho: ativo não encontrado na base ou quantidade fora do comum (erro de digitação na tabela)."""
    ws = wb.create_sheet("Relatório ODI")
    _cab(ws, 1, ["ATIVO", "QTD", "UN", "MODO", "OBSERVAÇÃO"], s)
    nao = {str(n).split(" (")[0].strip().upper() for n in nao_encontrados or ()}
    vermelho = s["Fill"]("solid", fgColor="FFC7CE")
    l = 2
    for tipo, titulo, un in (("cabos", "CABOS", "m"), ("outros", "DEMAIS ATIVOS", "UN")):
        linhas = (total or {}).get(tipo) or []
        if not linhas:
            continue
        ws.merge_cells(start_row=l, start_column=1, end_row=l, end_column=5)
        c = ws.cell(l, 1, titulo)
        c.font = s["Font"](name=FONTE, bold=True)
        c.fill = s["Fill"]("solid", fgColor=CINZA_CLARO)
        l += 1
        for x in linhas:
            alertas = _alertas(x, tipo, nao)
            obs = "; ".join([o for o in [x["obs"]] if o] + alertas)
            _linha(ws, l, [x["ativo"], _num(x["qtd"]), un, x["modo"], obs], s, centro=(2, 3, 4), cor="9C0006" if alertas else None)
            if alertas:
                for j in range(1, 6):
                    ws.cell(l, j).fill = vermelho
            l += 1
    ws.freeze_panes = "A2"
    _larguras(ws, [30, 9, 6, 8, 44])


# ─────────────────────────── Relatório ODD ───────────────────────────

def _aba_rel_odd(wb, mapa, s):
    """Lista da DESAT2 da ICP (TIPO · CATEGORIA · ITEM · QTD · TIPO SERVIÇO), pronta para colar em DESAT2!B2; abaixo, em vermelho, o que não tem item na lista."""
    ws = wb.create_sheet("Relatório ODD")
    verde = s["Fill"]("solid", fgColor="00B050")
    ponto = s["Side"](style="dotted", color="7F7F7F")
    borda = s["Border"](left=ponto, right=ponto, top=ponto, bottom=ponto)
    ws.merge_cells("A1:C1")
    for col, t in (("A", "INFORME TIPO DE ESTRUTURA"), ("D", "QTD"), ("E", "TIPO \nSERVIÇO")):
        ws[f"{col}1"] = t
    for col in "ABCDE":
        c = ws[f"{col}1"]
        c.fill, c.border = verde, borda
        c.font = s["Font"](name=FONTE, bold=True, color="FFFFFF")
        c.alignment = s["Al"](horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    l = 2

    def linha(valores, cor="000000"):
        for j, v in enumerate(valores, 1):
            c = ws.cell(l, j, v)
            c.font = s["Font"](name=FONTE, color=cor)
            c.alignment = s["Al"](horizontal="center")
            c.border = borda

    for x in (mapa or {}).get("linhas") or []:
        linha([x["tipo"], x["categoria"], x["item"], _num(x["qtd"]), x["modo"]])
        l += 1
    sem = (mapa or {}).get("sem_item") or []
    if sem:
        l += 1
        for x in sem:
            linha([x["tipo"], "", x["ativo"], _num(x["qtd"]), x["modo"]], cor="C00000")
            l += 1
    _larguras(ws, [16, 18, 34, 9, 12])


# ─────────────────────────── Relatório unificado ───────────────────────────

def _aba_unificado(wb, perfil, refs, n_odi, n_odd, s, cab=None):
    """Mesmo formato do PDF (services/exportar_sap_pdf.py): cabeçalho, tabela verde TIPO · CÓDIGO · QTD · CENTRO · DESCRIÇÃO, ODI e ODD em páginas separadas."""
    from openpyxl.worksheet.pagebreak import Break
    ws = wb.create_sheet("Relatório unificado")
    cal = "Calibri"
    verde = perfil["pdf"]["cor_titulo"].lstrip("#").upper()
    preta = s["Side"](style="thin", color="000000")
    grade = s["Border"](left=preta, right=preta, top=preta, bottom=preta)
    cols = perfil["xlsx"]["colunas"]
    col_de = {c: "ABCDE"[i] for i, c in enumerate(cols)}                 # coluna de cada campo nas abas ODI/ODD (perfil)
    _larguras(ws, [11, 15, 10, 13, 42, 26])
    esq = [x for x in perfil["cabecalho"] if x["coluna"] == "esq"][:5]
    meio = [x for x in perfil["cabecalho"] if x["coluna"] == "meio"][:4]

    cab = cab or {}

    def ref(ch):
        r = refs.get(ch)
        return f'=IF({r}="","",{r})' if r else str(cab.get(ch) or "").strip()          # campo fora da aba Título: o valor do cabeçalho

    def secao(tipo, origem, n, r0):
        for k, x in enumerate(esq):
            ws.cell(r0 + k, 1, x["rotulo"]).font = s["Font"](name=cal, bold=True, size=11)
            ws.cell(r0 + k, 2, ref(x["chave"])).font = s["Font"](name=cal, size=11)
        for k, x in enumerate(meio):
            ws.cell(r0 + 1 + k, 4, x["rotulo"]).font = s["Font"](name=cal, bold=True, size=11)
            ws.cell(r0 + 1 + k, 5, ref(x["chave"])).font = s["Font"](name=cal, size=11)
        id_odi, id_odd = refs.get("id_investimento"), refs.get("id_investimento_odd")
        if tipo == "ODD" and id_odd and id_odi:
            f_id = f'="{perfil["pdf"]["rotulo_id"]} - "&IF({id_odd}="",{id_odi},{id_odd})'
        elif id_odi:
            f_id = f'="{perfil["pdf"]["rotulo_id"]} - "&{id_odi}'
        else:
            v_id = str((cab.get("id_investimento_odd") if tipo == "ODD" else "") or cab.get("id_investimento") or "").strip()
            f_id = f'{perfil["pdf"]["rotulo_id"]} - {v_id}'
        ws.cell(r0 + 1, 6, f_id).font = s["Font"](name=cal, bold=True, size=11, color="404040")
        ws.cell(r0 + 2, 6, f'{perfil["pdf"]["rotulo_ordem"]}  -  {tipo}').font = s["Font"](name=cal, bold=True, size=11, color="404040")
        h = r0 + 6
        for j, t in enumerate(["TIPO", "CÓDIGO", "QTD", "CENTRO", "DESCRIÇÃO DO MATERIAL"], 1):
            c = ws.cell(h, j, t)
            c.font = s["Font"](name=cal, bold=True, size=11, color="FFFFFF")
            c.fill = s["Fill"]("solid", fgColor=verde)
            c.alignment = s["Al"](horizontal="center" if j <= 2 else "left", vertical="center")
        ws.merge_cells(start_row=h, start_column=5, end_row=h, end_column=6)
        ws.cell(h, 6).fill = s["Fill"]("solid", fgColor=verde)
        for j in range(1, 7):
            ws.cell(h, j).border = grade
        for i in range(n):
            r, k = h + 1 + i, 2 + i
            for j, campo in enumerate(("mdo", "codigo", "qtd", "centro", "desc"), 1):
                letra = col_de.get(campo)
                c = ws.cell(r, j, f"='{origem}'!{letra}{k}" if letra else "")
                c.font = s["Font"](name=cal, size=11)
                c.alignment = s["Al"](horizontal="left" if j == 5 else "center")
                c.border = grade
                if j == 3:
                    c.number_format = "#,##0.00"
            ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
            ws.cell(r, 6).border = grade
        return h + max(n, 0)

    fim, secoes = 0, [(t, o, n) for t, o, n in (("ODI", "ODI", n_odi), ("ODD", "ODD", n_odd)) if n]
    for i, (tipo, origem, n) in enumerate(secoes):
        r0 = 1 if i == 0 else fim + 3
        if i:
            ws.row_breaks.append(Break(id=r0 - 1))
        fim = secao(tipo, origem, n, r0)
    if not secoes:
        _nota(ws, 1, "Não há itens no ODI nem no ODD.")
        fim = 1
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:F{fim}"
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top, ws.page_margins.bottom, ws.page_margins.footer = 0.4, 0.9, 0.4
    rod = perfil["pdf"]["rodape"]
    ws.oddFooter.center.text, ws.oddFooter.center.size, ws.oddFooter.center.font, ws.oddFooter.center.color = rod, 12, "Calibri", "008000"


def gerar_relatorio_xlsx(odi, odd, cabecalho=None, calculo=None, perfil=None, tabelas=None, convencao_postes=None) -> bytes:
    """Bytes do .xlsx detalhado: Título · ODI · ODD · Relatório ODI · Relatório ODD · Relatório unificado.
    `tabelas` = linhas das tabelas Cabos e Demais Ativos ({cabos, outros}: {operacao, ativo}) para o Relatório ODI; sem elas, o total sai dos ativos do cálculo.
    `calculo` = saída do processar_calculo(com_entidades=True) do pedido (Relatório ODD)."""
    odi, odd = _validar("ODI", odi), _validar("ODD", odd)
    if cabecalho is not None and not isinstance(cabecalho, dict):
        raise ErroExportacao("cabecalho: precisa ser um objeto.")
    if tabelas is not None and not isinstance(tabelas, dict):
        raise ErroExportacao("tabelas: precisa ser {cabos: [...], outros: [...]}.")
    from openpyxl import Workbook
    s = _estilos()
    perfil_n = pe.normalizar(perfil)
    entidades = (calculo or {}).get("entidades") if calculo else None
    wb = Workbook()
    refs = _aba_titulo(wb, cabecalho or {}, perfil_n, s)
    _planilha(wb.create_sheet("ODI"), odi, perfil)
    _planilha(wb.create_sheet("ODD"), odd, perfil)
    _aba_rel_odi(wb, totalizar_tabelas(tabelas, convencao_postes) if tabelas else _totalizar_entidades(entidades), s, (calculo or {}).get("nao_encontrados") or ())
    _aba_rel_odd(wb, icp_mapa.mapear_odd(entidades) if entidades is not None else None, s)
    _aba_unificado(wb, perfil_n, refs, len(odi), len(odd), s, cabecalho or {})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
