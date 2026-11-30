"""services/exportar_relatorio_xlsx.py — "Exportar Excel" DETALHADO do Resultado do Orçamento (TASK-256); o SIMPLES é o services/exportar_xlsx.py (só ODI e ODD).

Abas: Título (cabeçalho, onde vai cada campo no DASHBORD da ICP, conferência e avisos) · ODI e ODD (layout SAP de sempre, services/exportar_xlsx.py) ·
Relatório ODI (ativos instalados e onde entram na ICP: bloco, célula, valor e ajustes) · Relatório ODD (lista da DESAT2 da ICP, pronta para colar) ·
Relatório unificado (mesmo formato do PDF da nota do SAP, com fórmulas que leem as abas ODI e ODD).
O ODI/ODD vêm da tela (o que o usuário vê, com as edições); os relatórios vêm do cálculo (`entidades` do processar_calculo).
"""
import io

from services import icp_mapa
from services import perfil_exportacao as pe
from services.exportar_xlsx import ErroExportacao, _planilha, _validar

FONTE = "Arial"
AZUL, AMARELO, CINZA_CLARO, CINZA_TXT = "305496", "FFF2CC", "D9E1F2", "7F7F7F"
DASHBORD = [("bairro", "Local (bairro)", "C4"), ("area", "Área", "H13"), ("tipo_nota", "Tipo da nota", "H14"), ("municipio", "Município", "H15"), ("plano", "Plano", "H17")]
EXTRAS = [("area", "Área (URBANO/RURAL)"), ("tipo_nota", "Tipo da nota"), ("plano", "Plano"), ("barramento", "Barramento")]
ORDEM_TIPO = ("POSTE", "ESTRUTURA", "EQUIPAMENTO", "CONDUTOR", "DIVERSOS")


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


def _titulo(ws, linha, texto, s, tam=12):
    c = ws.cell(linha, 1, texto)
    c.font = s["Font"](name=FONTE, bold=True, size=tam)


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

def _aba_titulo(wb, cab, perfil, conferencia, avisos, s):
    ws = wb.active
    ws.title = "Título"
    _titulo(ws, 1, "ORÇAMENTO – CONFERÊNCIA", s, 14)
    _nota(ws, 2, "Células amarelas: preencha se o projeto não trouxe o valor. A coluna C diz onde o campo vai no DASHBORD da ICP.")
    _cab(ws, 4, ["CAMPO", "VALOR", "NA ICP (DASHBORD)"], s)
    refs, l = {}, 5
    na_icp = {k: c for k, _r, c in DASHBORD}
    campos = [(x["chave"], x["tela"]) for x in perfil["cabecalho"]] + [(k, r) for k, r in EXTRAS if k not in {x["chave"] for x in perfil["cabecalho"]}]
    for chave, rotulo in campos:
        valor = str(cab.get(chave) or "").strip()
        _linha(ws, l, [rotulo, valor, na_icp.get(chave, "")], s, centro=(3,))
        if not valor:
            ws.cell(l, 2).fill = s["Fill"]("solid", fgColor=AMARELO)
            ws.cell(l, 2).font = s["Font"](name=FONTE, color="0000FF")
        refs[chave] = f"'Título'!$B${l}"
        l += 1
    l += 1
    _titulo(ws, l, "Conferência: o que foi exportado × o que o cálculo deu", s)
    l += 1
    if conferencia is None:
        _nota(ws, l, "Sem o pedido do cálculo: refaça o Montar Orçamento para conferir.")
        l += 1
    elif not conferencia:
        _nota(ws, l, "ODI e ODD exportados iguais ao cálculo (nenhuma quantidade editada na tela).")
        l += 1
    else:
        _cab(ws, l, ["ORDEM", "CÓDIGO", "CALCULADO", "EXPORTADO"], s)
        l += 1
        for x in conferencia:
            _linha(ws, l, [x["ordem"], x["codigo"], x["calculado"], x["exportado"]], s, centro=(1, 2, 3, 4))
            l += 1
        _nota(ws, l, "Diferença = quantidade editada na tela depois do cálculo. Os relatórios ODI/ODD (e a ICP) seguem o cálculo.")
        l += 1
    if avisos:
        l += 1
        _titulo(ws, l, "Avisos do cálculo", s)
        l += 1
        for a in avisos:
            _linha(ws, l, [a], s)
            ws.merge_cells(start_row=l, start_column=1, end_row=l, end_column=4)
            l += 1
    l += 1
    _titulo(ws, l, "Para preencher a ICP (V1.62)", s)
    l += 1
    for t in ("1. DASHBORD: os campos com célula na coluna C acima.",
              "2. Relatório ODI → tabela PREENCHIMENTO DA ICP: em cada aba, digite a quantidade na célula A e os fatores da coluna G indicados; os itens em vermelho vão à parte.",
              "3. Relatório ODD: copie A2 até a última linha da coluna E e cole em DESAT2!B2.",
              "A ICP ainda soma sozinha alguns itens fora dos blocos (ex.: cartucho das chaves fusíveis, transporte e distribuição de postes): confira esses no ODI dela."):
        _nota(ws, l, t)
        l += 1
    _larguras(ws, [26, 52, 22, 14])
    return refs


# ─────────────────────────── Relatório ODI ───────────────────────────

def _aba_rel_odi(wb, mapa, s, com_parametros=False):
    """Uma linha por ativo com a quantidade somada (por modo); com `com_parametros`, uma linha por combinação de parâmetros."""
    ws = wb.create_sheet("Relatório ODI")
    cols = ["TIPO", "ATIVO"] + (["PARÂMETROS"] if com_parametros else []) + ["MODO", "QTD", "UNID", "ABA NA ICP", "BLOCO NA ICP", "CÉLULA", "VALOR NA ICP", "OBSERVAÇÃO"]
    _cab(ws, 1, cols, s)
    l = 2
    if mapa is None:
        _nota(ws, l, "Sem o pedido do cálculo: refaça o Montar Orçamento e exporte de novo.")
        _larguras(ws, [13, 12, 34, 7, 9, 6, 14, 30, 9, 12, 40])
        return
    for m in ("LV", "LM"):
        linhas = [x for x in mapa["linhas"] if x["modo"] == m]
        if not linhas:
            continue
        ws.merge_cells(start_row=l, start_column=1, end_row=l, end_column=len(cols))
        c = ws.cell(l, 1, "LINHA VIVA (LV)" if m == "LV" else "LINHA MORTA (LM)")
        c.font = s["Font"](name=FONTE, bold=True)
        c.fill = s["Fill"]("solid", fgColor=CINZA_CLARO)
        l += 1
        k = 1 if com_parametros else 0
        for x in linhas:
            valor = _num(x["valor"].replace(",", ".")) if x["valor"] and ";" not in x["valor"] else x["valor"]
            _linha(ws, l, [x["tipo"], x["ativo"]] + ([x["parametros"]] if com_parametros else []) + [x["modo"], _num(x["qtd"]), x["unidade"], x["aba"], x["bloco"],
                           x["celula"], valor, x["obs"]], s, centro=tuple(c + k for c in (1, 3, 4, 5, 8, 9)))
            l += 1
    _nota(ws, l, ("Agrupado por modo, tipo, ativo e parâmetros" if com_parametros else "Quantidade somada de cada ativo, por modo")
          + " (linhas iguais somam a QTD). Cabos: QTD em metros de linha; na ICP o valor vai em km (o bloco multiplica pelas 3 fases).")
    l += 2

    _titulo(ws, l, "PREENCHIMENTO DA ICP (para a ICP dar o mesmo ODI)", s)
    l += 1
    _cab(ws, l, ["ABA", "BLOCO", "CÉLULA", "VALOR", "O QUE É", "ATIVOS"], s, cor="00A443")
    l += 1
    for b in mapa["blocos"]:
        ativos = ", ".join(b["ativos"])
        for c in b["celulas"]:
            linha_viva = b["cabo"] and c["celula"] != f"A{b['l']}"
            _linha(ws, l, [b["aba"], b["titulo"], c["celula"], _num(c["valor"]), "quantidade em linha viva" if linha_viva else "quantidade do bloco", ativos], s, centro=(3, 4))
            l += 1
        for a in b["ajustes"]:
            o_que = (f"fator do {a['codigo']}: " + (f"era {_num(a['de'])}" if a["de"] != "" else "estava vazio") + (" → apagar (deixar vazio)" if a["valor"] == "" else ""))
            _linha(ws, l, [b["aba"], b["titulo"], a["celula"], _num(a["valor"]) if a["valor"] != "" else "(vazio)", o_que, ativos], s, centro=(3, 4))
            l += 1
        for a in b["avisos"]:
            _linha(ws, l, [b["aba"], b["titulo"], "", "", "atenção: " + a, ativos], s, cor="C00000")
            l += 1
        for a in b["avulsos"]:
            _linha(ws, l, [b["aba"], b["titulo"], "", _num(a["qtd"]), f"{a['codigo']} ({a['mdo']}) não está no bloco: lançar à parte na ICP", ativos], s, centro=(4,), cor="C00000")
            l += 1
    if not mapa["blocos"]:
        _nota(ws, l, "Nenhum ativo instalado.")
        l += 1
    if mapa["sem_bloco"]:
        l += 1
        _titulo(ws, l, "SEM BLOCO NA ICP (lançar os códigos à parte)", s)
        l += 1
        _cab(ws, l, ["ATIVO", "MODO", "CÓDIGO", "MDO", "QTD"], s, cor="C00000")
        l += 1
        for x in mapa["sem_bloco"]:
            for cod, (mdo, q) in sorted(x["itens"].items()):
                _linha(ws, l, [x["ativo"], x["modo"], cod, mdo, _num(q)], s, centro=(2, 3, 4, 5))
                l += 1
    ws.freeze_panes = "A2"
    _larguras(ws, [16, 30, 34, 9, 34, 30, 14, 30, 9, 12, 44])


# ─────────────────────────── Relatório ODD ───────────────────────────

def _aba_rel_odd(wb, mapa, s):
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
    for col, t in (("G", "ATIVOS NO ORÇAMENTO"), ("H", "OBSERVAÇÃO")):
        ws[f"{col}1"] = t
        ws[f"{col}1"].font = s["Font"](name=FONTE, bold=True, color=CINZA_TXT)
    l = 2
    linhas = (mapa or {}).get("linhas") or []
    for x in linhas:
        for j, v in enumerate([x["tipo"], x["categoria"], x["item"], _num(x["qtd"]), x["modo"]], 1):
            c = ws.cell(l, j, v)
            c.font = s["Font"](name=FONTE)
            c.alignment = s["Al"](horizontal="center")
            c.border = borda
        ws.cell(l, 7, x["ativos"]).font = s["Font"](name=FONTE, color=CINZA_TXT)
        ws.cell(l, 8, x["obs"]).font = s["Font"](name=FONTE, color="C00000" if x["obs"] else CINZA_TXT)
        l += 1
    if not linhas:
        _nota(ws, l, "Sem o pedido do cálculo: refaça o Montar Orçamento." if mapa is None else "Nenhum item removido.")
        l += 1
    l += 1
    for t in ("Mesmo layout da lista de remoção da ICP (aba DESAT2, colunas B a F): copie de A2 até a última linha da coluna E e cole em DESAT2!B2.",
              "TIPO SERVIÇO: LM (linha morta, o padrão da ICP) ou LV (linha viva). Cabos: QTD em km de linha.",
              "OBSERVAÇÃO: códigos em que a ICP e o orçamento diferem para o mesmo item."):
        _nota(ws, l, t)
        l += 1
    sem = (mapa or {}).get("sem_item") or []
    if sem:
        l += 1
        _titulo(ws, l, "SEM ITEM NA LISTA DA ICP (lançar à parte)", s)
        l += 1
        _cab(ws, l, ["TIPO", "ATIVO", "PARÂMETROS", "QTD", "MODO", "", "CÓDIGOS"], s, cor="C00000")
        l += 1
        for x in sem:
            cods = ", ".join(f"{c} ×{_num(q)}" for c, (_m, q) in sorted(x["itens"].items()))
            _linha(ws, l, [x["tipo"], x["ativo"], x["parametros"], _num(x["qtd"]), x["modo"], "", cods], s, centro=(4, 5))
            l += 1
    _larguras(ws, [16, 18, 34, 9, 12, 3, 34, 60])


# ─────────────────────────── Relatório unificado ───────────────────────────

def _aba_unificado(wb, perfil, refs, n_odi, n_odd, s):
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

    def ref(ch):
        r = refs.get(ch)
        return f'=IF({r}="","",{r})' if r else ""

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
            f_id = f'{perfil["pdf"]["rotulo_id"]} - '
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


# ─────────────────────────── conferência ───────────────────────────

def conferir(odi, odd, entidades) -> list:
    """Diferenças entre o que a tela exportou e o que o cálculo deu, por ordem (ODI/ODD), código e MDO (edições feitas depois do cálculo)."""
    calc = {}
    for e in entidades or []:
        for it in e.get("itens") or []:
            k = ("ODI" if it["operacao"] == "I" else "ODD", str(it["codigo"]).strip().upper(), icp_mapa._mdo(it["mdo"]))
            calc[k] = calc.get(k, 0.0) + float(it["qtd"])
    tela = {}
    from services.exportar_xlsx import _MDO, _qtd, _texto
    for ordem, linhas in (("ODI", odi), ("ODD", odd)):
        for x in linhas:
            mdo = _MDO.get(_texto(x.get("mdo")).upper(), _texto(x.get("mdo")).upper()[:1] or "N")
            k = (ordem, _texto(x.get("codigo")).upper(), "M" if mdo == "M" else "N")
            tela[k] = tela.get(k, 0.0) + _qtd(x.get("qtd"))
    saida = []
    for k in sorted(set(calc) | set(tela)):
        a, b = round(calc.get(k, 0.0), 2), round(tela.get(k, 0.0), 2)
        if abs(a - b) > 0.005:
            saida.append({"ordem": k[0], "codigo": k[1], "calculado": a, "exportado": b})
    return saida


def gerar_relatorio_xlsx(odi, odd, cabecalho=None, calculo=None, perfil=None, com_parametros=False) -> bytes:
    """Bytes do .xlsx detalhado. `calculo` = saída do processar_calculo(com_entidades=True) para o pedido da tela (None: só ODI/ODD e o cabeçalho).
    `com_parametros`: o Relatório ODI separa o ativo por parâmetros (padrão: uma linha por ativo, quantidades somadas)."""
    odi, odd = _validar("ODI", odi), _validar("ODD", odd)
    if cabecalho is not None and not isinstance(cabecalho, dict):
        raise ErroExportacao("cabecalho: precisa ser um objeto.")
    from openpyxl import Workbook
    s = _estilos()
    perfil_n = pe.normalizar(perfil)
    entidades = (calculo or {}).get("entidades") if calculo else None
    avisos = []
    if calculo:
        avisos = [f"Não encontrado na base: {x}" for x in calculo.get("nao_encontrados") or []] + list(calculo.get("avisos") or [])
    wb = Workbook()
    refs = _aba_titulo(wb, cabecalho or {}, perfil_n, conferir(odi, odd, entidades) if entidades is not None else None, avisos, s)
    _planilha(wb.create_sheet("ODI"), odi, perfil)
    _planilha(wb.create_sheet("ODD"), odd, perfil)
    _aba_rel_odi(wb, icp_mapa.mapear_odi(entidades, com_parametros) if entidades is not None else None, s, com_parametros)
    _aba_rel_odd(wb, icp_mapa.mapear_odd(entidades) if entidades is not None else None, s)
    _aba_unificado(wb, perfil_n, refs, len(odi), len(odd), s)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
