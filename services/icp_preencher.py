"""services/icp_preencher.py — Devolve a planilha ICP (.xlsb) preenchida com o orçamento do OrçaCore, como uma pessoa faria (TASK-266/267).

Roteiro (cada botão é reproduzido por services/icp_macros.py, que lê o que a macro grava no VBA da ICP):
1. LIMPAR TUDO (Limp_Tudo3).
2. DASHBORD!C4 = local (bairro da lista MUNICÍPIO_UTD, senão o município) → a macro da PESQUISA preenche contratos (B14…) e serviços (SERV).
3. Demais campos da DASHBORD: H13 (área), H14 (tipo da nota), H15 (município), H16 (placa/barramento), H17 (plano); cabeçalho da ODI:
   D4 (nota), G4 (SAP), D5 (bairro), G5 (município), D7 (projetista). O título (ODI!D3), a UTD e a UTEP são fórmulas da ICP.
4. Componentes: quantidade de cada bloco (coluna A) e fatores G que mudam nas abas de estrutura e de cabo (services/icp_mapa.mapear_odi).
5. GERAR LISTA e ENVIAR ODI: a lista da Mat_Base_2 (calculada pelas fórmulas da ICP) vai para a "10." e para a ODI.
6. DESAT2 (tipo, categoria, item, qtd, LM/LV — services/icp_mapa.mapear_odd) e Gerar Material: a lista da DESAT3 vai para a ODD.
7. AVULSOS no fim da ODI e da ODD: o que o orçamento tem e a ICP não gerou (ou gerou a menos). O que a ICP gera a mais fica (como ficaria
   para quem preenche à mão) e vai nos avisos.

O arquivo é editado no próprio .xlsb (services/icp_xlsb.py): macros, botões e Power Pivot continuam lá; o Excel recalcula ao abrir.
Rodar de novo "Enviar ODI"/"Gerar Material" na ICP refaz as listas e apaga os avulsos (é o comportamento da ICP).
"""
import re
import unicodedata

from services.icp_formula import VAZIO, ErroExcel
from services.icp_macros import ICPSimulada
from services.icp_mapa import mapear_odd, mapear_odi

LINHA_LISTA = 11                                                        # a lista da ODI e da ODD começa na linha 11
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


def _cod(v):
    """Código como texto comparável: 2402002.0 → "2402002"; " SDEVU1434RD" → "SDEVU1434RD"."""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v if v is not VAZIO else "").strip().upper()


def _codigo_celula(cod):
    c = str(cod).strip()
    return float(c) if c.isdigit() else c                              # material: número (como a ICP); serviço: texto


def _somar(linhas):
    """{codigo: {"tipo", "qtd", "desc"}} na ordem em que os códigos aparecem."""
    tot = {}
    for l in linhas or []:
        cod = _cod(l.get("codigo"))
        if not cod:
            continue
        try:
            q = float(str(l.get("qtd") if l.get("qtd") is not None else l.get("total", 0)).replace(",", "."))
        except ValueError:
            continue
        t = tot.setdefault(cod, {"tipo": _tipo_da_linha(l), "qtd": 0.0, "desc": str(l.get("desc") or l.get("desc_codigo") or "").strip()})
        t["qtd"] += q
    return tot


def _avulsos(orcado, lista_icp, rotulo):
    """O que o orçamento tem e a lista da ICP não (ou tem a menos): [(tipo, codigo, qtd, desc)]; avisos do que a ICP gera a mais."""
    icp = {}
    for l in lista_icp:
        q = l[2]
        if isinstance(q, (int, float)) and not isinstance(q, bool):
            icp[_cod(l[1])] = icp.get(_cod(l[1]), 0.0) + float(q)
    avulsos, avisos = [], []
    for cod, t in orcado.items():
        falta = round(t["qtd"] - icp.get(cod, 0.0), 6)
        if falta > max(0.01, 0.001 * t["qtd"]):                        # sobra de arredondamento (a ICP arredonda a 2 casas) não vira avulso
            avulsos.append((t["tipo"], cod, round(falta, 4), t["desc"]))
    for cod, q in icp.items():
        a_mais = round(q - orcado.get(cod, {"qtd": 0.0})["qtd"], 6)
        if a_mais > max(0.01, 0.001 * q):
            avisos.append(f"{rotulo}: a ICP gera {cod} ×{_n(q)}, o orçamento tem {_n(orcado.get(cod, {'qtd': 0})['qtd'])} (ficou o da ICP)")
    return avulsos, avisos


def _n(x):
    return f"{x:g}".replace(".", ",")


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
    ({mdo, codigo, desc, qtd}). Devolve {"arquivo": bytes, "resumo": {...}, "avisos": [...], "passos": [...]}."""
    try:
        icp = ICPSimulada(conteudo)
    except Exception as e:                                             # noqa: BLE001
        raise ErroICP(f"o arquivo não é uma planilha .xlsb válida ({e})")
    ed = icp.ed
    for aba in ("DASHBORD", "ODI", "ODD", "DESAT2", "DESAT3", "Mat_Base_2", "MUNICÍPIO_UTD", "10."):
        if aba not in ed.abas:
            raise ErroICP(f"o arquivo não parece a ICP: falta a aba '{aba}'")
    cab = cabecalho or {}
    avisos = []

    # 1. LIMPAR TUDO
    icp.limpar_tudo()

    # 2. PESQUISA (local) → contratos e serviços
    local = _local(ed, cab)
    if local:
        icp.pesquisa(local)
    elif cab.get("bairro") or cab.get("municipio"):
        avisos.append(f"local '{cab.get('bairro') or cab.get('municipio')}' não está na lista MUNICÍPIO_UTD da ICP: escolha em DASHBORD!C4 "
                      "e rode GERAR LISTA, ENVIAR ODI e Gerar Material (as listas saíram só com os avulsos)")
    else:
        avisos.append("sem bairro/município no cabeçalho: escolha o local em DASHBORD!C4 e rode GERAR LISTA, ENVIAR ODI e Gerar Material")

    # 3. demais campos
    area = _sem_acento(cab.get("area"))
    if area in ("URBANO", "RURAL"):
        icp.campo("DASHBORD", "H13", area)
    else:
        avisos.append("informe a área (URBANO ou RURAL) em DASHBORD!H13: sem ela a ICP não monta o título")
    if str(cab.get("tipo_nota") or "").strip():
        icp.campo("DASHBORD", "H14", str(cab["tipo_nota"]).strip())
    else:
        avisos.append("informe o tipo da nota em DASHBORD!H14: sem ele a ICP não monta o título")
    if cab.get("municipio"):
        icp.campo("DASHBORD", "H15", _sem_acento(cab["municipio"]))
    if str(cab.get("placa") or "").strip():
        icp.campo("DASHBORD", "H16", str(cab["placa"]).strip().upper())
    if str(cab.get("plano") or "").strip():
        icp.campo("DASHBORD", "H17", str(cab["plano"]).strip())
    elif str(cab.get("tipo_nota") or "").strip().upper() == "PLANO DE OBRAS":
        avisos.append("tipo da nota PLANO DE OBRAS: informe o plano em DASHBORD!H17")
    for ref, chave in (("D4", "nota"), ("G4", "sap"), ("D5", "bairro"), ("G5", "municipio"), ("D7", "projetista")):
        v = str(cab.get(chave) or "").strip()
        if v:
            icp.campo("ODI", ref, v)

    # 4. componentes
    m_odi = mapear_odi(entidades or [], com_parametros=False)
    blocos = 0
    for b in m_odi["blocos"]:
        if b["aba"] not in ed.abas:
            avisos.append(f"aba '{b['aba']}' não existe nesta ICP: os itens do bloco {b['titulo']} vão como avulsos")
            continue
        for c in b["celulas"]:
            icp.escrever(b["aba"], c["celula"], c["valor"])
        for a in b["ajustes"]:
            icp.escrever(b["aba"], a["celula"], a["valor"] if a["valor"] != "" else None)
        blocos += 1
        avisos += [f"{b['aba']} ({b['titulo']}): {x}" for x in b["avisos"] if "a ICP calcula sozinha" not in x]
    for s in m_odi["sem_bloco"]:
        avisos.append(f"{s['ativo']} ({s['modo']}): sem bloco na ICP, itens lançados como avulsos na ODI")

    # 5. GERAR LISTA + ENVIAR ODI
    icp.gerar_lista() if local else None
    lista_odi = icp.enviar_odi() if local else []

    # 6. DESAT2 + Gerar Material
    m_odd = mapear_odd(entidades or [])
    linhas_desat = m_odd["linhas"]
    if len(linhas_desat) > FIM_DESAT2 - LINHA_DESAT2 + 1:
        avisos.append(f"a DESAT2 tem {FIM_DESAT2 - LINHA_DESAT2 + 1} linhas; {len(linhas_desat) - (FIM_DESAT2 - LINHA_DESAT2 + 1)} remoções vão como avulsos")
        linhas_desat = linhas_desat[:FIM_DESAT2 - LINHA_DESAT2 + 1]
    for i, l in enumerate(linhas_desat):
        r = LINHA_DESAT2 + i
        for col, v in (("B", l["tipo"]), ("C", l["categoria"]), ("D", l["item"]), ("E", l["qtd"]), ("F", l["modo"])):
            icp.escrever("DESAT2", f"{col}{r}", v)
    for s in m_odd["sem_item"]:
        avisos.append(f"{s['ativo']} ({s['modo']}): sem item na DESAT da ICP, itens lançados como avulsos na ODD")
    lista_odd = icp.gerar_odd() if local else []

    # 7. avulsos no fim das listas
    resumo = {"blocos": blocos, "desat2": len(linhas_desat), "contrato": _texto(icp.valor("DASHBORD", "B10")) if local else ""}
    for aba, linhas, lista in (("ODI", odi, lista_odi), ("ODD", odd, lista_odd)):
        av, extra = _avulsos(_somar(linhas), lista, aba)
        avisos += extra
        inicio = LINHA_LISTA + len(lista)
        for i, (tipo, cod, q, desc) in enumerate(av):
            r = inicio + i
            for col, v in (("C", tipo), ("D", _codigo_celula(cod)), ("E", q), ("F", CENTRO[tipo]), ("G", desc)):
                icp.escrever(aba, f"{col}{r}", v)
        resumo[aba.lower()] = {"gerados": len(lista), "avulsos": len(av),
                               "lista_avulsos": [{"tipo": t, "codigo": c, "qtd": q, "desc": d} for t, c, q, d in av]}
    avisos += icp.avisos
    if icp.livro.nao_suportadas:
        avisos.append(f"{len(icp.livro.nao_suportadas)} fórmula(s) da ICP não calculadas aqui (ex.: {sorted(icp.livro.nao_suportadas)[:3]}): confira as listas no Excel")
    return {"arquivo": ed.salvar(), "resumo": resumo, "avisos": avisos, "passos": icp.passos}


def _texto(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, ErroExcel):
        return v.codigo
    return "" if v is VAZIO else str(v)
