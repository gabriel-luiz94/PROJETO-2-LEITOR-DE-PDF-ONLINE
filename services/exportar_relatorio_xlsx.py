"""services/exportar_relatorio_xlsx.py — "Exportar Excel" DETALHADO do Resultado do Orçamento (TASK-256); o SIMPLES é o services/exportar_xlsx.py (só ODI e ODD).

Abas: Título (o cabeçalho) · ODI e ODD (layout SAP de sempre, com as linhas da tela) · Relatório ODI (totalizador dos ativos instalando das tabelas Cabos e
Demais Ativos, por nome e LM/LV, com a unidade; reaplicados marcados; em vermelho o não encontrado na base e a quantidade fora do comum) · Relatório ODD (lista da DESAT2 da ICP) · Relatório unificado (formato do PDF da nota, com fórmulas que
leem as abas ODI e ODD).
"""
import io
import re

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
QTD_FORA_DO_COMUM = 100          # demais ativos: quantidade a partir disso numa linha é quase sempre erro de digitação (ex.: "12600 CE2" = 12600 × CE2)
SECOES_CABOS = ("CABOS MT", "CABOS BT", "CABOS REAPLICADOS")
SECOES_OUTROS = ("POSTES", "ESTRUTURA MT", "ESTRUTURA BT", "EQUIPAMENTOS", "ATERRAMENTO", "PARA-RAIOS", "DEMAIS")
SECAO_DO_FILTRO = {"1": "POSTES", "3": "ESTRUTURA MT", "4": "ESTRUTURA BT", "5": "EQUIPAMENTOS", "6": "EQUIPAMENTOS", "7": "PARA-RAIOS", "8": "ATERRAMENTO"}
_RE_PARAMS = re.compile(r"\(([^()]*)\)")
_RE_KV = re.compile(r"KV", re.I)


def separar_parametros(nome):
    """"CE4(cabot=544)" → ("CE4", "cabot=544"): o que está entre parênteses na tabela Demais Ativos é parâmetro, não nome."""
    nome = str(nome or "")
    params = [p.strip() for p in _RE_PARAMS.findall(nome) if p.strip()]
    return _RE_PARAMS.sub("", nome).strip(), ", ".join(params)


def secoes_da_base(base, projeto="", convencao_postes=None) -> dict:
    """{"ctx": contexto da notação (apelidos, nomes, postes), "secao": {NOME DO ATIVO: seção}} — a seção vem da FILTRO que a maioria das linhas do ativo tem."""
    if not base:
        return {"ctx": {"convencao_postes": convencao_postes}, "secao": {}}
    from services.anotacao_outros import contexto_da_base
    from services.ativo_parametros import nome_base
    contagem, com_lv = {}, set()
    for r in base:
        filtro = str(r.get("filtro") or "").split(".")[0].strip()
        if str(r.get("lv") or "").strip().upper() == "LV" and str(r.get("codigo") or "").strip():          # TASK-282: ativos com código de linha viva
            cab = str(r.get("ativo") or "").split("(")[0].split("=")[0]
            com_lv.update(x.strip().upper() for x in cab.split(",") if x.strip())
            com_lv.update({str(r.get("componente") or "").split(".")[0].strip().upper(), nome_base(str(r.get("ativo") or "").split("=")[0]).upper()} - {""})
        for chave in {str(r.get("componente") or "").split(".")[0].strip().upper(), nome_base(str(r.get("ativo") or "").split("=")[0]).upper()}:
            if chave and filtro:
                c = contagem.setdefault(chave, {})
                c[filtro] = c.get(filtro, 0) + 1
    secao = {k: SECAO_DO_FILTRO.get(max(v, key=v.get), "DEMAIS") for k, v in contagem.items()}
    return {"ctx": contexto_da_base(base, projeto, convencao_postes), "secao": secao, "com_lv": com_lv}


def _secao_outros(nome, info):
    """Seção de um item de Demais Ativos: pelo nome oficial na base (apelido e notação compacta de poste resolvidos); poste sem cadastro = POSTES; senão DEMAIS."""
    from services.anotacao_outros import _resolver_nome, eh_poste
    from services.ativo_parametros import nome_base
    ctx = info.get("ctx") or {}
    oficial = nome_base(_resolver_nome(nome, ctx)[0]).upper()
    for k in (nome.upper(), oficial):
        if k in info.get("secao", {}):
            return info["secao"][k], oficial
    return ("POSTES" if eh_poste(nome.upper(), ctx.get("convencao_postes")) else "DEMAIS"), oficial


def _nome_do_relatorio(nome, oficial, nomes):
    """Tabela ATIVO → NOME do projeto (Painel Admin): troca pelo NOME quando ele existe (procura o nome digitado e o oficial da base)."""
    for k in (nome.upper(), (oficial or "").upper()):
        if k and nomes.get(k):
            return nomes[k]
    return nome


def _codigo_do_cabo(rotulo) -> str:
    """Código do cabo principal de uma linha de Cabos ("3xA35P(7,94)-13,8kV" → A35P; formato antigo "S04 3" → S04)."""
    from services.anotacao_cabos import eh_notacao, interpretar
    t = str(rotulo or "").strip().upper()
    if eh_notacao(t + " 1"):
        it = [i for i in interpretar(t + " 1")["itens"] if not i["neutro"]]
        if it:
            return it[0]["ativo"].upper()
    return t.split()[0] if t.split() else t


def _sem_lv(info, nome, oficial) -> bool:
    """TASK-282: o ativo não tem nenhum código de linha viva na base → numa linha *I ele sai LM no relatório. Sem a base, nada muda."""
    com_lv = (info or {}).get("com_lv")
    if com_lv is None:
        return False
    return not ({str(nome or "").upper(), str(oficial or "").upper()} - {""}) & com_lv


def totalizar_tabelas(tabelas, info=None, nomes=None, com_parametros=False) -> dict:
    """Relatório ODI pelas tabelas Cabos e Demais Ativos: {seção: [linhas]}, cada linha {ativo, params, qtd, un, modo, obs, oficial}.
    Cabos: MT (com kV na anotação), BT e REAPLICADOS (M/*M). Demais: pela seção da base; parâmetros (entre parênteses) fora do nome — com `com_parametros`
    eles separam as linhas e saem na coluna própria. Soma as ocorrências do mesmo nome, seção e modo; I/M = LM, *I/*M = LV; poste em linha M não conta."""
    from services.anotacao_cabos import _RE_SEPARA
    from services.anotacao_outros import dividir_linha, eh_poste
    from services.orcamento_calc import _classico_outros
    info = info or {}
    conv = (info.get("ctx") or {}).get("convencao_postes")
    nomes = {str(k).strip().upper(): str(v).strip() for k, v in (nomes or {}).items() if str(k).strip()}
    saida = {}
    for tipo in ("cabos", "outros"):
        for row in (tabelas or {}).get(tipo) or []:
            if not isinstance(row, dict):
                continue
            op = str(row.get("operacao") or "").strip().upper()
            texto = str(row.get("ativo") or "").strip()
            if op not in OPS_ODI or not texto:
                continue
            modo_linha, reaplicado = OPS_ODI[op]
            if tipo == "cabos":
                m = _RE_SEPARA.match(texto)
                nome, q = (m.group(1).strip(), float(m.group(2).replace(",", "."))) if m else (texto, 0.0)
                secao = "CABOS REAPLICADOS" if reaplicado else ("CABOS MT" if _RE_KV.search(nome) else "CABOS BT")
                itens = [(secao, _nome_do_relatorio(nome, "", nomes), "", q, "m", "CABO REAPLICADO" if reaplicado else "", nome.upper())]
            else:
                itens = []
                for bruto, q in dividir_linha(texto, _classico_outros, conv):
                    nome, params = separar_parametros(bruto)
                    if reaplicado and eh_poste(nome.upper(), conv):
                        continue
                    secao, oficial = _secao_outros(nome, info)
                    itens.append((secao, _nome_do_relatorio(nome, oficial, nomes), params if com_parametros else "", q, "UN",
                                  "ITEM REAPLICADO" if reaplicado else "", oficial))
            for secao, nome, params, q, un, obs, oficial in itens:
                modo_ = modo_linha if modo_linha == "LM" or not _sem_lv(info, nome, _codigo_do_cabo(oficial) if tipo == "cabos" else oficial) else "LM"
                k = (secao, nome.upper(), params.upper(), modo_, obs)
                x = saida.setdefault(secao, {}).setdefault(k, {"ativo": nome, "params": params, "qtd": 0.0, "un": un, "modo": modo_, "obs": obs,
                                                                 "digitados": set()})
                x["qtd"] += q
                x["digitados"].update({nome.upper(), oficial})
    return {sec: sorted(v.values(), key=lambda x: x["modo"] != "LM") for sec, v in saida.items()}


def _totalizar_entidades(entidades, nomes=None) -> dict:
    """Sem as tabelas (pedido de um .obra antigo): o mesmo total, pelos ativos que o cálculo leu (seção pela FILTRO)."""
    nomes = {str(k).strip().upper(): str(v).strip() for k, v in (nomes or {}).items() if str(k).strip()}
    saida = {}
    for e in entidades or []:
        if not icp_mapa.instalando(e.get("operacao")):
            continue
        cabo = e.get("origem") == "CABOS"
        secao = "CABOS" if cabo else SECAO_DO_FILTRO.get(str(e.get("filtro") or "").split(".")[0].strip(), "DEMAIS")
        modo_ = icp_mapa.modo(e.get("operacao"), e)
        q = float(e.get("comprimento") or 0) if cabo and e.get("comprimento") else float(e.get("qtd") or 0)
        nome = nomes.get(e["ativo"].upper()) or e["ativo"]
        x = saida.setdefault(secao, {}).setdefault((nome, modo_), {"ativo": nome, "params": "", "qtd": 0.0, "un": "m" if cabo else "UN", "modo": modo_,
                                                                   "obs": "", "digitados": {e["ativo"].upper()}})
        x["qtd"] += q
    return {sec: sorted(v.values(), key=lambda x: x["modo"] != "LM") for sec, v in saida.items()}


def _alertas(x, nao_encontrados) -> list:
    """Avisos da linha: ativo que o cálculo não achou na base e quantidade fora do comum (demais ativos)."""
    saida = []
    if x["digitados"] & nao_encontrados:
        saida.append("NÃO ENCONTRADO NA BASE")
    if x["un"] == "UN" and x["qtd"] >= QTD_FORA_DO_COMUM:
        saida.append("QUANTIDADE FORA DO COMUM")
    return saida


def _aba_rel_odi(wb, total, s, nao_encontrados=(), com_parametros=False):
    """Totalizador dos ativos instalando, por seção (cabos MT/BT/reaplicados; postes, estruturas MT/BT, equipamentos, aterramento, para-raios, demais),
    LM antes de LV: ATIVO · [PARÂMETROS] · QTD · UN · MODO · OBSERVAÇÃO. Linha em vermelho: não encontrado na base ou quantidade fora do comum."""
    from services.ativo_parametros import nome_base
    ws = wb.create_sheet("Relatório ODI")
    cols = ["ATIVO"] + (["PARÂMETROS"] if com_parametros else []) + ["QTD", "UN", "MODO", "OBSERVAÇÃO"]
    _cab(ws, 1, cols, s)
    nao = set()
    for n in nao_encontrados or ():
        t = str(n).split(" (")[0].strip().upper()
        nao.update({t, nome_base(t).upper()})
    vermelho = s["Fill"]("solid", fgColor="FFC7CE")
    k = 1 if com_parametros else 0
    l = 2
    for secao in SECOES_CABOS + ("CABOS",) + SECOES_OUTROS:
        linhas = (total or {}).get(secao) or []
        if not linhas:
            continue
        ws.merge_cells(start_row=l, start_column=1, end_row=l, end_column=len(cols))
        c = ws.cell(l, 1, secao)
        c.font = s["Font"](name=FONTE, bold=True)
        c.fill = s["Fill"]("solid", fgColor=CINZA_CLARO)
        l += 1
        for x in linhas:
            alertas = _alertas(x, nao)
            obs = "; ".join([o for o in [x["obs"]] if o] + alertas)
            _linha(ws, l, [x["ativo"]] + ([x["params"]] if com_parametros else []) + [_num(x["qtd"]), x["un"], x["modo"], obs], s,
                   centro=tuple(c + k for c in (2, 3, 4)), cor="9C0006" if alertas else None)
            if alertas:
                for j in range(1, len(cols) + 1):
                    ws.cell(l, j).fill = vermelho
            l += 1
    ws.freeze_panes = "A2"
    _larguras(ws, [30] + ([28] if com_parametros else []) + [9, 6, 8, 44])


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


LISTA_REMOVIDA = ("linha apagada", "linha repetida apagada")
VERMELHO, LARANJA = "F8CBAD", "FCE4D6"


def por_que_icp(m) -> str:
    """TASK-285: o motivo de cada mudança na lista da ICP em frase simples, para quem confere a ICP (sem falar de sistema, ativo ou parâmetro)."""
    t, motivo = m.get("tipo"), str(m.get("motivo") or "").lower()
    gerado, final = float(m.get("qtd_icp") or 0), float(m.get("qtd_final") or 0)
    if t == "linha repetida apagada":
        return "Código repetido na lista: a quantidade toda ficou na outra linha deste código."
    if t in LISTA_REMOVIDA:
        if "religador" in motivo:
            return "Material do religador: sai desta linha e entra separado, nas linhas adicionadas."
        return "A ICP inclui este material no padrão dela, mas esta obra não usa."
    if t == "quantidade corrigida":
        if final > gerado:
            return "A obra usa mais do que o padrão da ICP para este material."
        return "A obra usa menos do que o padrão da ICP para este material."
    if t == "avulso":
        if "religador" in motivo:
            return "Material do religador: a ICP não tem estrutura de religador, então entra à parte."
        if "bt nua" in motivo:
            return "Estrutura de BT nua: a ICP não tem esse bloco, então entra à parte."
        return "A obra usa este material, mas nenhuma estrutura da ICP o gera."
    return ""


def _aba_mudancas_icp(wb, mudancas, s):
    """TASK-281: as mudanças nas listas ODI e ODD da ICP, no layout da própria lista (TIPO, CÓDIGO, QTD, CENTRO, DESCRIÇÃO DO MATERIAL) +
    VALOR GERADO PELA ICP, VALOR ALTERADO e POR QUÊ (TASK-285: explicação simples).
    Por lista: primeiro as linhas removidas (vermelho) e alteradas (laranja), depois as ADICIONADAS — um bloco que se copia e cola direto na
    ODI/ODD da ICP (colunas C:G a partir da primeira linha vazia). Sem nomes de ativos nem parâmetros."""
    from openpyxl.styles import PatternFill
    ws = wb.create_sheet("Mudanças ICP")
    cab = ["TIPO", "CÓDIGO", "QTD", "CENTRO", "DESCRIÇÃO DO MATERIAL", "VALOR GERADO PELA ICP", "VALOR ALTERADO", "POR QUÊ"]   # TASK-285
    linha = 1

    def escrever(valores, cor=None):
        nonlocal linha
        for j, v in enumerate(valores, 1):
            c = ws.cell(linha, j, v)
            if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
                c.data_type = "s"
            c.font = s["Font"](name=FONTE)
            c.border = s["borda"]
            c.alignment = s["Al"](horizontal="center" if j in (1, 3, 4) else "left", vertical="top")
            if cor:
                c.fill = PatternFill("solid", fgColor=cor)
        for j in (3, 6, 7):
            ws.cell(linha, j).number_format = "#,##0.00"
            ws.cell(linha, j).alignment = s["Al"](horizontal="center", vertical="top")
        linha += 1

    def codigo(c):
        c = str(c or "").strip()
        return int(c) if c.isdigit() else c

    def tipo(m):
        t = str(m.get("mdo") or "").strip().upper()[:1]
        return t if t in ("M", "N") else ("N" if str(m.get("codigo") or "").upper().startswith("SD") else "M")

    def centro(m):
        try:
            return int(float(m.get("centro")))
        except (TypeError, ValueError):
            return 1600 if tipo(m) == "M" else 1000

    for lista in ("ODI", "ODD"):
        da_lista = [m for m in mudancas or [] if m.get("lista") == lista]
        removidas = [m for m in da_lista if m.get("tipo") in LISTA_REMOVIDA]
        alteradas = [m for m in da_lista if m.get("tipo") == "quantidade corrigida"]
        adicionadas = [m for m in da_lista if m.get("tipo") == "avulso"]
        ws.cell(linha, 1, f"{lista}").font = s["Font"](name=FONTE, bold=True, size=13)
        linha += 1
        if not (removidas or alteradas or adicionadas):
            _nota(ws, linha, f"Sem mudanças na {lista}.")
            linha += 2
            continue
        if removidas or alteradas:
            _nota(ws, linha, "Removidas (vermelho) e alteradas (laranja): corrija estas linhas na lista da ICP.")
            linha += 1
            _cab(ws, linha, cab, s)
            linha += 1
            for m in removidas:
                escrever([tipo(m), codigo(m["codigo"]), _num(m.get("qtd_icp") or 0), centro(m), m.get("desc", ""), _num(m.get("qtd_icp") or 0), 0,
                          por_que_icp(m)], VERMELHO)
            for m in alteradas:
                escrever([tipo(m), codigo(m["codigo"]), _num(m.get("qtd_final") or 0), centro(m), m.get("desc", ""), _num(m.get("qtd_icp") or 0),
                          _num(m.get("qtd_final") or 0), por_que_icp(m)], LARANJA)
            linha += 1
        if adicionadas:
            _nota(ws, linha, f"Adicionadas: copie de TIPO até DESCRIÇÃO e cole na {lista} da ICP, na primeira linha vazia da lista (coluna C).")
            linha += 1
            _cab(ws, linha, cab, s, cor="1F4E78")
            linha += 1
            for m in adicionadas:
                escrever([tipo(m), codigo(m["codigo"]), _num(m.get("qtd_final") or 0), centro(m), m.get("desc", ""), 0, _num(m.get("qtd_final") or 0),
                          por_que_icp(m)])
        linha += 2
    _larguras(ws, [8, 14, 12, 10, 48, 14, 14, 60])


def gerar_relatorio_xlsx(odi, odd, cabecalho=None, calculo=None, perfil=None, tabelas=None, convencao_postes=None, base=None, projeto="", nomes=None,
                         com_parametros=False, mudancas_icp=None) -> bytes:
    """Bytes do .xlsx detalhado: Título · ODI · ODD · Relatório ODI · Relatório ODD · Relatório unificado.
    `tabelas` = linhas das tabelas Cabos e Demais Ativos ({cabos, outros}: {operacao, ativo}) para o Relatório ODI; sem elas, o total sai dos ativos do cálculo.
    `base` (+ `projeto`, `convencao_postes`) = a base técnica, para a seção de cada ativo; `nomes` = {ATIVO: NOME} do projeto (Painel Admin);
    `com_parametros` = os parâmetros saem em coluna própria. `mudancas_icp` (TASK-281) = aba «Mudanças ICP». `calculo` = saída do processar_calculo(com_entidades=True) do pedido (Relatório ODD)."""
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
    if tabelas:
        total = totalizar_tabelas(tabelas, secoes_da_base(base, projeto, convencao_postes), nomes, com_parametros)
    else:
        total = _totalizar_entidades(entidades, nomes)
    _aba_rel_odi(wb, total, s, (calculo or {}).get("nao_encontrados") or (), com_parametros and bool(tabelas))
    _aba_rel_odd(wb, icp_mapa.mapear_odd(entidades) if entidades is not None else None, s)
    _aba_unificado(wb, perfil_n, refs, len(odi), len(odd), s, cabecalho or {})
    if mudancas_icp is not None:                                       # TASK-281: sai junto com a ICP preenchida
        _aba_mudancas_icp(wb, mudancas_icp, s)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
