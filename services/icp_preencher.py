"""services/icp_preencher.py — Devolve a planilha ICP (.xlsb) preenchida com o orçamento do OrçaCore (TASK-266).

O que é preenchido, como faria o projetista:
- Título: DASHBORD!C4 (bairro/local da lista MUNICÍPIO_UTD), DASHBORD!H13 (área URBANO/RURAL), H14 (tipo da nota),
  H15 (município), H16 (placa/barramento) e H17 (plano); na ODI, Nº NOTA (D4), Nº SAP (G4), BAIRRO (D5), MUNICÍPIO (G5)
  e PROJETISTA (D7). O título do projeto (ODI!D3), a UTD e a UTEP são fórmulas da ICP e saem do local.
- Abas de estrutura e de cabo: a quantidade do bloco (coluna A) e os fatores da coluna G que mudam (services/icp_mapa.mapear_odi).
- DESAT2: tipo, categoria, item, quantidade e LM/LV de cada remoção (services/icp_mapa.mapear_odd).
- Listas ODI e ODD (a partir da linha 11, colunas C:G = TIPO, CÓDIGO, QTD, CENTRO, DESCRIÇÃO), como ficam depois das macros "Gerar lista" e
  "Enviar ODI"/"Gerar ODD": primeiro o que as abas reproduzem e, no fim, os itens AVULSOS (o que a ICP não gera pelas abas). O total de cada código
  é o do orçamento.

O arquivo é editado no próprio .xlsb (services/icp_xlsb.py): macros, botões e Power Pivot continuam lá; o Excel recalcula ao abrir.
Atenção para o usuário: rodar de novo "Enviar ODI"/"Gerar ODD" refaz as listas pelas abas e apaga os avulsos (é o comportamento da ICP).
"""
import re
import unicodedata

from services.icp_mapa import AUTOMATICOS, mapear_odd, mapear_odi
from services.icp_xlsb import XlsbEditor

LINHA_LISTA, FIM_LISTA = 11, 400                                       # as macros limpam C11:H400
LINHA_DESAT2, FIM_DESAT2 = 2, 100                                      # a TAB-DESAT soma DESAT2!D2:F100
CENTRO = {"M": 1600, "N": 1000}
_TOL = 0.0005


class ErroICP(ValueError):
    pass


def _sem_acento(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def _tipo_da_linha(linha):
    """M (material) ou N (serviço): pelo campo mdo e, na dúvida, pelo código (SD… é serviço)."""
    cod = str(linha.get("codigo") or "").strip().upper()
    mdo = str(linha.get("mdo") or "").strip().upper()
    if mdo in ("M", "MATERIAL") or mdo.startswith("MAT"):
        return "M"
    if mdo in ("N", "S") or mdo.startswith(("MAO", "MÃO", "SERV")):
        return "N"
    return "N" if cod.startswith("SD") else "M"


def _codigo_celula(cod):
    c = str(cod).strip()
    return float(c) if c.isdigit() else c                              # material: número (como a ICP); serviço: texto


def _somar(linhas):
    """{codigo: {"tipo", "qtd", "desc"}} na ordem em que os códigos aparecem."""
    tot = {}
    for l in linhas or []:
        cod = str(l.get("codigo") or "").strip()
        if not cod:
            continue
        try:
            q = float(str(l.get("qtd") if l.get("qtd") is not None else l.get("total", 0)).replace(",", "."))
        except ValueError:
            continue
        t = tot.setdefault(cod, {"tipo": _tipo_da_linha(l), "qtd": 0.0, "desc": str(l.get("desc") or l.get("desc_codigo") or "").strip()})
        t["qtd"] += q
    return tot


def _dividir(orcado, gerados):
    """Lista final: [(gerado|avulso, tipo, código, qtd, desc)] — primeiro o que a ICP reproduz pelas abas, depois os avulsos. Total = orçado."""
    gerada, avulsa, avisos = [], [], []
    for cod, t in orcado.items():
        q = round(t["qtd"], 6)
        if q <= _TOL:
            continue
        g = gerados.get(cod, 0.0) if not cod.upper().startswith(AUTOMATICOS) else 0.0
        g = min(g, q)
        if g and q - g <= max(0.01, 0.001 * q):                       # sobra de arredondamento (o total do orçamento vem arredondado): não vira avulso
            g = q
        if g > _TOL:
            gerada.append((t["tipo"], cod, round(g, 4), t["desc"]))
        if q - g > _TOL:
            avulsa.append((t["tipo"], cod, round(q - g, 4), t["desc"]))
    for cod, g in gerados.items():
        if cod not in orcado and g > _TOL:
            avisos.append(f"{cod}: as abas da ICP geram {g:g}, mas o orçamento não tem")
    ordem = lambda x: (x[0] != "M", str(x[1]))
    return sorted(gerada, key=ordem), sorted(avulsa, key=ordem), avisos


def _local(ed, cab):
    """Valor para DASHBORD!C4: o bairro (do município da obra) na lista MUNICÍPIO_UTD, senão o município como local."""
    bairros = ed.coluna("MUNICÍPIO_UTD", "A", 2)
    municipios = dict(ed.coluna("MUNICÍPIO_UTD", "B", 2))
    bairro, mun = _sem_acento(cab.get("bairro")), _sem_acento(cab.get("municipio"))
    por_nome = {}
    for linha, nome in bairros:
        por_nome.setdefault(_sem_acento(nome), []).append((linha, str(nome)))
    if bairro and bairro in por_nome:
        achados = por_nome[bairro]
        certo = [n for l, n in achados if not mun or _sem_acento(municipios.get(l)) == mun]
        return (certo or [achados[0][1]])[0]
    if mun and mun in por_nome:
        return por_nome[mun][0][1]
    return None


def preencher_icp(conteudo: bytes, entidades, odi, odd, cabecalho=None) -> dict:
    """`conteudo` = o .xlsb da ICP; `entidades` = processar_calculo(com_entidades=True)["entidades"]; `odi`/`odd` = linhas finais do orçamento
    ({mdo, codigo, desc, qtd}). Devolve {"arquivo": bytes, "resumo": {...}, "avisos": [...]}."""
    try:
        ed = XlsbEditor(conteudo)
    except Exception as e:                                             # noqa: BLE001
        raise ErroICP(f"o arquivo não é uma planilha .xlsb válida ({e})")
    for aba in ("DASHBORD", "ODI", "ODD", "DESAT2", "MUNICÍPIO_UTD"):
        if aba not in ed.abas:
            raise ErroICP(f"o arquivo não parece a ICP: falta a aba '{aba}'")
    cab = cabecalho or {}
    avisos = []

    def escrever(aba, ref, valor, obrigatorio=False):
        if ed.tem_formula(aba, ref):
            if obrigatorio:
                avisos.append(f"{aba}!{ref} tem fórmula na ICP e não foi preenchida")
            return False
        ed.escrever(aba, ref, valor)
        return True

    # ── título
    local = _local(ed, cab)
    if local:
        escrever("DASHBORD", "C4", local, True)
    elif cab.get("bairro") or cab.get("municipio"):
        avisos.append(f"local '{cab.get('bairro') or cab.get('municipio')}' não está na lista MUNICÍPIO_UTD da ICP: escolha em DASHBORD!C4")
    else:
        avisos.append("sem bairro/município no cabeçalho: escolha o local em DASHBORD!C4")
    if cab.get("municipio"):
        escrever("DASHBORD", "H15", _sem_acento(cab["municipio"]))
    area = _sem_acento(cab.get("area"))
    if area in ("URBANO", "RURAL"):
        escrever("DASHBORD", "H13", area)                               # a ICP só monta o título com a área
    else:
        avisos.append("informe a área (URBANO ou RURAL) em DASHBORD!H13: sem ela a ICP não monta o título")
    if str(cab.get("tipo_nota") or "").strip():                       # H14 (tipo da nota), H16 (placa/barramento), H17 (plano): listas da ICP
        escrever("DASHBORD", "H14", str(cab["tipo_nota"]).strip())
    else:
        avisos.append("informe o tipo da nota em DASHBORD!H14: sem ele a ICP não monta o título")
    if str(cab.get("placa") or "").strip():
        escrever("DASHBORD", "H16", str(cab["placa"]).strip().upper())
    if str(cab.get("plano") or "").strip():
        escrever("DASHBORD", "H17", str(cab["plano"]).strip())
    elif str(cab.get("tipo_nota") or "").strip().upper() == "PLANO DE OBRAS":
        avisos.append("tipo da nota PLANO DE OBRAS: informe o plano em DASHBORD!H17")
    for ref, chave in (("D4", "nota"), ("G4", "sap"), ("D5", "bairro"), ("G5", "municipio"), ("D7", "projetista")):
        v = str(cab.get(chave) or "").strip()
        if v:
            escrever("ODI", ref, v, True)

    # ── abas de estrutura e de cabo
    m_odi = mapear_odi(entidades or [], com_parametros=False)
    gerados_odi, blocos = {}, 0
    for b in m_odi["blocos"]:
        if b["aba"] not in ed.abas:
            avisos.append(f"aba '{b['aba']}' não existe nesta ICP: itens do bloco {b['titulo']} vão como avulsos")
            continue
        ok = True
        for c in b["celulas"]:
            ok = escrever(b["aba"], c["celula"], c["valor"], True) and ok
        for a in b["ajustes"]:
            escrever(b["aba"], a["celula"], a["valor"] if a["valor"] != "" else None, True)
        if not ok:
            continue
        blocos += 1
        for cod, q in b["gerados"].items():
            gerados_odi[cod] = gerados_odi.get(cod, 0.0) + q
        avisos += [f"{b['aba']} ({b['titulo']}): {x}" for x in b["avisos"]]

    # ── DESAT2
    m_odd = mapear_odd(entidades or [])
    gerados_odd = {}
    linhas_desat = m_odd["linhas"]
    if len(linhas_desat) > FIM_DESAT2 - LINHA_DESAT2 + 1:
        avisos.append(f"a DESAT2 tem {FIM_DESAT2 - LINHA_DESAT2 + 1} linhas; {len(linhas_desat) - (FIM_DESAT2 - LINHA_DESAT2 + 1)} remoções vão como avulsos")
        linhas_desat = linhas_desat[:FIM_DESAT2 - LINHA_DESAT2 + 1]
    _limpar(ed, "DESAT2", "ABCDEF", LINHA_DESAT2, FIM_DESAT2)
    for i, l in enumerate(linhas_desat):
        r = LINHA_DESAT2 + i
        for col, v in (("B", l["tipo"]), ("C", l["categoria"]), ("D", l["item"]), ("E", l["qtd"]), ("F", l["modo"])):
            escrever("DESAT2", f"{col}{r}", v)
        for cod, q in l["gerados"].items():
            gerados_odd[cod] = gerados_odd.get(cod, 0.0) + q
        if l.get("obs"):
            avisos.append(f"DESAT2 {l['item']} ({l['modo']}): {l['obs']}")

    # ── listas ODI e ODD
    resumo = {"blocos": blocos, "desat2": len(linhas_desat)}
    for aba, linhas, gerados in (("ODI", odi, gerados_odi), ("ODD", odd, gerados_odd)):
        gerada, avulsa, av = _dividir(_somar(linhas), gerados)
        avisos += [f"{aba}: {x}" for x in av]
        todas = gerada + avulsa
        cabem = FIM_LISTA - LINHA_LISTA + 1
        if len(todas) > cabem:
            avisos.append(f"{aba}: {len(todas)} linhas não cabem nas {cabem} da lista; as últimas ficaram de fora")
            todas = todas[:cabem]
        _limpar(ed, aba, "CDEFG", LINHA_LISTA, FIM_LISTA)
        for i, (tipo, cod, q, desc) in enumerate(todas):
            r = LINHA_LISTA + i
            for col, v in (("C", tipo), ("D", _codigo_celula(cod)), ("E", q), ("F", CENTRO[tipo]), ("G", desc)):
                escrever(aba, f"{col}{r}", v)
        resumo[aba.lower()] = {"gerados": len(gerada), "avulsos": len(avulsa),
                               "lista_avulsos": [{"tipo": t, "codigo": c, "qtd": q, "desc": d} for t, c, q, d in avulsa]}
    for s in m_odi["sem_bloco"]:
        avisos.append(f"{s['ativo']} ({s['modo']}): sem bloco na ICP, itens lançados como avulsos na ODI")
    for s in m_odd["sem_item"]:
        avisos.append(f"{s['ativo']} ({s['modo']}): sem item na DESAT da ICP, itens lançados como avulsos na ODD")
    return {"arquivo": ed.salvar(), "resumo": resumo, "avisos": avisos}


def _limpar(ed, aba, cols, ini, fim):
    """Apaga valores (sem fórmula) que a ICP enviada já tinha na faixa, para não misturar com um preenchimento anterior."""
    for col in cols:
        for linha, _v in ed.coluna(aba, col, ini, fim):
            if not ed.tem_formula(aba, f"{col}{linha}"):
                ed.escrever(aba, f"{col}{linha}", None)
