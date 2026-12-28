"""services/icp_preencher.py — Devolve a planilha ICP (.xlsb) preenchida com o orçamento do OrçaCore, como uma pessoa faria (TASK-266/267).

Roteiro (cada botão é reproduzido por services/icp_macros.py, que lê o que a macro grava no VBA da ICP):
1. LIMPAR TUDO (Limp_Tudo3).
2. DASHBORD!C4 = local (bairro da lista MUNICÍPIO_UTD, senão o município) → a macro da PESQUISA preenche contratos (B14…) e serviços (SERV).
3. Demais campos da DASHBORD: H13 (área), H14 (tipo da nota), H15 (município), H16 (placa/barramento), H17 (plano), H18 (alimentador) — lidos
   do TÍTULO DA OBRA (services/icp_titulo.py, o título que a própria ICP monta); o que o título não tem vem da janela. Cabeçalho da ODI:
   D4 (nota), G4 (SAP), D5 (bairro), G5 (município), D7 (projetista). O título (ODI!D3), a UTD e a UTEP são fórmulas da ICP.
4. Componentes: quantidade de cada bloco (coluna A) e fatores G que mudam nas abas de estrutura e de cabo (services/icp_mapa.mapear_odi).
5. GERAR LISTA e ENVIAR ODI: a lista da Mat_Base_2 (calculada pelas fórmulas da ICP) vai para a "10." e para a ODI.
6. DESAT2 (tipo, categoria, item, qtd, LM/LV — services/icp_mapa.mapear_odd) e Gerar Material: a lista da DESAT3 vai para a ODD.
   TASK-280: antes dos avulsos, o que a ICP não gerou é ENCAIXADO num bloco que ela já tem (services/icp_encaixe.py): fator G de uma estrutura
   que o orçamento usa, aba-catálogo (CONECTORES, PARAFUSOS 16X, PINOS…) ou linha nova na DESAT2 — só se, conferido no emulador, nada piorar.
   O que fica assim SOBREVIVE a rodar de novo «Enviar ODI»/«Gerar Material» na ICP. As trocas da aba DE-PARA KIM (código temporário
   substituto) são aplicadas ao orçamento da ODI antes de comparar, como a própria ICP faz.
7. Ajustes "à mão" (TASK-267): a ODI e a ODD ficam IGUAIS ao orçamento — quantidade corrigida na linha que a ICP gerou diferente, linha apagada
   quando o orçamento não tem o código, e AVULSOS no fim para o que a ICP não gerou. Cada correção vai nos avisos.

O arquivo é editado no próprio .xlsb (services/icp_xlsb.py): macros, botões e Power Pivot continuam lá; o Excel recalcula ao abrir.
Rodar de novo "Enviar ODI"/"Gerar Material" na ICP refaz as listas e apaga os avulsos do fim (é o comportamento da ICP); os encaixados ficam.
"""
import re
import unicodedata

from services.icp_encaixe import encaixar_odd, encaixar_odi
from services.icp_formula import VAZIO, ErroExcel
from services.icp_macros import ICPSimulada
from services.icp_mapa import escolher_poste_da_aba, mapear_odd, mapear_odi
from services import icp_versao
from services.icp_titulo import ler_titulo
from services.icp_xlsb import XlsbEditor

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


def listas_da_icp(lista, volta=None):
    """TASK-279: a lista que a ICP gerou (ENVIAR ODI / Gerar ODD, [(tipo, codigo, qtd, centro, desc)]) como referência do modo comparação:
    [{"codigo", "mdo": "M"|"N", "qtd", "desc"}], na ordem em que aparecem.
    TASK-291: código repetido vale a PRIMEIRA linha (a ICP repete o total do código em cada linha — SDEVU1434RD do C16 e do C25 —; a exportação apaga a
    repetida), e não a soma, que dobrava a referência. `volta` = {código da ICP: código do orçamento} (DE-PARA KIM desfeito para comparar)."""
    saida = {}
    for l in lista or []:
        cod = _cod(l[1])
        if not cod:
            continue
        cod = (volta or {}).get(cod, cod)
        q = l[2] if isinstance(l[2], (int, float)) and not isinstance(l[2], bool) else 0.0
        desc = str(l[4] if len(l) > 4 and l[4] is not VAZIO else "").strip()
        tipo = "N" if str(l[0] if l[0] is not VAZIO else "").strip().upper() == "N" else "M"
        if cod in saida:
            if not saida[cod]["desc"]:
                saida[cod]["desc"] = desc
            continue
        saida[cod] = {"codigo": cod, "mdo": tipo, "qtd": q, "desc": desc}
    return [dict(v, qtd=round(v["qtd"], 6)) for v in saida.values() if abs(v["qtd"]) > 1e-9]


def _origem(cod, ativos):
    """«N3 ×2, CE_4_TR ×1» — os ativos do pedido que geram o código (TASK-281: motivo na aba de mudanças)."""
    por = {}
    for x in (ativos or {}).get(cod, []):
        por[x["ativo"]] = por.get(x["ativo"], 0.0) + float(x.get("qtd") or 0)
    return ", ".join(f"{a} ×{_n(q)}" for a, q in por.items())


def _ajustar(orcado, lista_icp, rotulo, registro=None, ativos=None, motivos=None, reservado=None):
    """Lista final = o orçamento, partindo da lista que a ICP gerou e corrigindo como faria quem ajusta à mão:
    - código da ICP que o orçamento tem: a quantidade da linha vira a do orçamento (o que a ICP repetir do mesmo código sai);
    - código que o orçamento não tem: a linha sai (as de baixo sobem);
    - código do orçamento que a ICP não gerou: avulso no fim (descrição do orçamento).
    Devolve (linhas [(tipo, codigo, qtd, centro, desc)], avulsos, avisos dos ajustes)."""
    final, avisos, vistos = [], [], set()
    removidos = ajustados = 0

    def reg(tipo, cod, desc, q_icp, q_final, motivo, mdo="", centro=""):
        if registro is not None:
            registro.append({"lista": rotulo, "tipo": tipo, "codigo": cod, "desc": str(desc or "").strip(), "qtd_icp": q_icp, "qtd_final": q_final,
                             "local": f"{rotulo}!lista", "ativos": _origem(cod, ativos), "motivo": motivo, "mdo": mdo, "centro": centro})
    for l in lista_icp:
        cod = _cod(l[1])
        q = l[2] if isinstance(l[2], (int, float)) and not isinstance(l[2], bool) else 0.0
        if cod not in orcado:
            removidos += 1
            avisos.append(f"{rotulo}: {cod} — a ICP gerou {_n(q)}, o orçamento não tem: linha apagada")
            reg("linha apagada", cod, l[4], q, 0.0, "removido — não faz parte da obra", l[0], l[3])
            continue
        if cod in vistos:
            removidos += 1
            avisos.append(f"{rotulo}: {cod} — a ICP gerou outra linha do mesmo código ({_n(q)}): apagada (o total ficou na primeira)")
            reg("linha repetida apagada", cod, l[4], q, 0.0, "removido — linha repetida (o total ficou na outra linha do mesmo código)", l[0], l[3])
            continue
        vistos.add(cod)
        alvo = round(orcado[cod]["qtd"] - (reservado or {}).get(cod, 0.0), 6)   # TASK-281: a parte do religador vai à parte, como avulso
        if alvo <= 1e-9:
            removidos += 1
            avisos.append(f"{rotulo}: {cod} — a ICP gerou {_n(q)}; o orçamento só tem este item na obra de religador/regulador (avulso): linha apagada")
            reg("linha apagada", cod, l[4], q, 0.0, "removido — entra como adicionado (obra de religador/regulador)", l[0], l[3])
            continue
        if abs(alvo - q) > 1e-6:
            ajustados += 1
            if abs(alvo - q) > max(0.01, 0.001 * abs(alvo)):           # arredondamento (a ICP arredonda a 2 casas) não precisa de aviso
                avisos.append(f"{rotulo}: {cod} — a ICP gerou {_n(q)}, o orçamento tem {_n(alvo)}: quantidade corrigida na linha")
                reg("quantidade corrigida", cod, l[4], q, alvo, f"alterado — a ICP gerou {_n(q)}", l[0], l[3])
        final.append((l[0], l[1], alvo, l[3], l[4]))
    avulsos = [(t["tipo"], cod, round(t["qtd"], 6), CENTRO[t["tipo"]], t["desc"]) for cod, t in orcado.items()
               if cod not in vistos and abs(t["qtd"]) > 1e-9]
    avulsos += [(t["tipo"], cod, round(min((reservado or {}).get(cod, 0.0), t["qtd"]), 6), CENTRO[t["tipo"]], t["desc"]) for cod, t in orcado.items()
                if cod in vistos and (reservado or {}).get(cod, 0.0) > 1e-9]
    for _t, cod, q, _ce, d in avulsos:
        reg("avulso", cod, d, 0.0, q, "adicionado — " + ((motivos or {}).get(cod) or "item não gerado pela ICP"), _t, _ce)
    final += [(t, _codigo_celula(c), q, ce, d) for t, c, q, ce, d in avulsos]
    return final, avulsos, avisos, {"ajustados": ajustados, "removidos": removidos}


def _n(x):
    return f"{x:g}".replace(".", ",")


def _de_para(ed):
    """TASK-280: trocas que a PRÓPRIA ICP faz ao gerar a ODI (aba DE-PARA KIM: «material padronizado» → «material temporário substituto»,
    p.ex. 2412001 → 2412002 «baixar estoque»). A Mat_Base_2 devolve o código substituto: o orçamento é comparado já com ele. Lido do arquivo,
    então segue a versão da ICP que o usuário mandou. Devolve ({de: para}, {código: descrição na Mat_Base_2})."""
    pares, descs = {}, {}
    try:
        for (r, c), v in ed.valores("DE-PARA KIM").items():
            if c == 0 and r >= 1:
                para = ed.valores("DE-PARA KIM").get((r, 1))
                de_, para_ = _cod(v), _cod(para) if para is not None else ""
                if de_ and para_ and de_ != para_ and de_[0].isdigit() and para_[0].isdigit():
                    pares[de_] = para_
        if pares:
            alvo = set(pares.values())
            for (r, c), v in ed.valores("Mat_Base_2").items():
                if c == 1 and _cod(v) in alvo:
                    d = ed.valores("Mat_Base_2").get((r, 4))
                    if d:
                        descs.setdefault(_cod(v), str(d).strip())
    except Exception:                                                  # noqa: BLE001 — sem a aba (outra versão da ICP): sem trocas
        return {}, {}
    return pares, descs


def _trocar(linhas, pares, descs):
    out = []
    for l in linhas or []:
        cod = _cod(l.get("codigo"))
        if cod in pares:
            l = dict(l, codigo=pares[cod], desc=descs.get(pares[cod]) or l.get("desc") or l.get("desc_codigo") or "")
        out.append(l)
    return out


def _ativos_por_codigo(entidades, operacao, pares=None):
    """TASK-273: {codigo: [{"ativo", "operacao", "qtd", "contribuicao"}]} — os ativos do pedido cujos componentes geram o código na ODI (operacao "I") ou
    na ODD ("R"). `entidades` = processar_calculo(com_entidades=True)["entidades"]; `contribuicao` = quanto do código esse ativo gera."""
    por_codigo = {}
    for e in entidades or []:
        nome = str(e.get("texto") or e.get("ativo") or "").strip()
        for it in e.get("itens") or []:
            if it.get("operacao") != operacao:
                continue
            cod = _cod(it.get("codigo"))
            lista = por_codigo.setdefault((pares or {}).get(cod, cod), [])
            lista.append({"ativo": nome, "operacao": str(e.get("operacao") or ""), "qtd": e.get("qtd", 0), "contribuicao": round(float(it.get("qtd") or 0), 6)})
    return por_codigo


def _diferencas(orcado, lista_icp, rotulo, ativos):
    """TASK-273: as diferenças entre a lista que a ICP gerou e o orçamento, uma por código — as mesmas que `_ajustar` corrige e avisa (mesma tolerância:
    max(0,01; 0,1 % da quantidade); arredondamento não é diferença). Não muda nada: só descreve.
    [{"lista", "codigo", "desc", "icp", "orcacore", "tipo": qtd_diferente|so_na_icp|so_no_orcacore|linha_repetida, "ativos": [...]}]"""
    difs, vistos = [], set()

    def item(tipo, cod, desc, icp, orc):
        return {"lista": rotulo, "codigo": cod, "desc": desc, "icp": icp, "orcacore": orc, "tipo": tipo, "ativos": ativos.get(cod, [])}
    for l in lista_icp:
        cod = _cod(l[1])
        q = l[2] if isinstance(l[2], (int, float)) and not isinstance(l[2], bool) else 0.0
        desc = str(l[4] if len(l) > 4 and l[4] is not VAZIO else "").strip()
        if cod not in orcado:
            if abs(q) > 1e-9:
                difs.append(item("so_na_icp", cod, desc, round(q, 6), None))
            continue
        if cod in vistos:
            if abs(q) > 1e-9:
                difs.append(item("linha_repetida", cod, desc or orcado[cod]["desc"], round(q, 6), round(orcado[cod]["qtd"], 6)))
            continue
        vistos.add(cod)
        alvo = round(orcado[cod]["qtd"], 6)
        if abs(alvo - q) > max(0.01, 0.001 * abs(alvo)):
            difs.append(item("qtd_diferente", cod, desc or orcado[cod]["desc"], round(q, 6), alvo))
    for cod, t in orcado.items():
        if cod not in vistos and abs(t["qtd"]) > 1e-9:
            difs.append(item("so_no_orcacore", cod, t["desc"], None, round(t["qtd"], 6)))
    return difs


_D4 = re.compile(r'\$?D\$?4\s*=\s*"([^"]+)"')


def opcoes_de_poste(modelo, aba):
    """Opções do "DEFINIR POSTE" (D4) que as fórmulas da aba testam (TASK-343) e a classe de cada uma: opções testadas sempre juntas
    (ex.: OR(D4="1000/12";D4="1500/12")) dão a mesma fixação. Aba sem esse campo: {}."""
    formulas = (modelo.get("formulas") or {}).get(aba) or {}
    classes = {}
    for ref, f in formulas.items():
        achadas = _D4.findall(str(f))
        if not achadas:
            continue
        for cond in re.split(r"IF\(", str(f)):                              # cada IF: as opções que ele testa juntas
            juntas = tuple(sorted(set(_D4.findall(cond))))
            for o in juntas:
                classes.setdefault(o, set()).add((ref, juntas))
    return {o: frozenset(c) for o, c in classes.items()}


def _escolher_postes(icp, modelo, blocos):
    """Escreve o D4 das abas de estrutura em poste circular pelo poste das estruturas (TASK-343). Devolve os avisos."""
    avisos, por_aba = [], {}
    for b in blocos:
        if b.get("postes"):
            pa = por_aba.setdefault(b["aba"], {})
            for p, q in b["postes"].items():
                pa[p] = pa.get(p, 0.0) + q
    for aba, postes in sorted(por_aba.items()):
        classes = opcoes_de_poste(modelo, aba)
        if not classes:
            continue
        opcao, av = escolher_poste_da_aba(postes, sorted(classes), classe=lambda o: classes.get(o))
        avisos += [f"{aba}: {x}" for x in av]
        if opcao and icp.escrever(aba, "D4", opcao):
            avisos.append(f"{aba}: poste da estrutura definido como {opcao} (D4), pelo poste {', '.join(sorted(postes))}")
    return avisos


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


def preencher_icp(conteudo: bytes, entidades, odi, odd, cabecalho=None, salvar=True) -> dict:
    """`conteudo` = o .xlsb da ICP; `entidades` = processar_calculo(com_entidades=True)["entidades"]; `odi`/`odd` = linhas finais do orçamento
    ({mdo, codigo, desc, qtd}). Devolve {"arquivo": bytes, "resumo": {...}, "avisos": [...], "passos": [...], "diferencas": [...]} (TASK-273: as diferenças
    estruturadas ICP × orçamento, com os ativos de origem). `salvar=False` pula a serialização do .xlsb (arquivo = None): é o que a conferência usa."""
    try:
        ed = XlsbEditor(conteudo)
    except Exception as e:                                             # noqa: BLE001
        raise ErroICP(f"o arquivo não é uma planilha .xlsb válida ({e})")
    ver = icp_versao.detectar(ed)                                      # TASK-339: o mapa e o modelo de fórmulas da versão do arquivo
    with icp_versao.usar(ver["versao"]):
        r = _preencher(ed, conteudo, ver["versao"], entidades, odi, odd, cabecalho, salvar)
    aviso = (f"ICP V{ver['versao']} reconhecida pelo conteúdo do arquivo" if ver["exata"] else
             f"versão da ICP não reconhecida com certeza: preenchida como V{ver['versao']} (a mais parecida; "
             + ", ".join(f"V{v} {round(p * 100)}%" for v, p in ver["pontos"].items()) + "): confira as listas no Excel")
    r["avisos"].insert(0, aviso)
    r["resumo"]["versao_icp"] = ver["versao"]
    r["versao_icp"] = ver
    return r


def _preencher(ed, conteudo, versao, entidades, odi, odd, cabecalho, salvar):
    icp = ICPSimulada(conteudo, versao=versao, ed=ed)
    for aba in ("DASHBORD", "ODI", "ODD", "DESAT2", "DESAT3", "Mat_Base_2", "MUNICÍPIO_UTD", "10."):
        if aba not in ed.abas:
            raise ErroICP(f"o arquivo não parece a ICP: falta a aba '{aba}'")
    cab = dict(cabecalho or {})
    avisos = []
    pares, descs = _de_para(ed)                                        # TASK-280: a ICP troca alguns códigos na ODI (DE-PARA KIM)
    originais = {_cod(l.get("codigo")) for l in odi or []}
    trocados = sorted(originais & set(pares))
    volta = {pares[c]: c for c in trocados if pares[c] not in originais}   # TASK-291: a referência da comparação volta ao código do orçamento
    if trocados:
        odi = _trocar(odi, pares, descs)
        avisos += [f"ODI: a ICP troca {c} por {pares[c]} (DE-PARA KIM — material temporário substituto): o orçamento foi conferido já com {pares[c]}"
                   for c in trocados]
    do_titulo = ler_titulo(cab.get("titulo"), cab.get("municipio"))    # TASK-267: os campos vêm do título da obra; a janela só completa o que falta
    campos_titulo = {k: v for k, v in do_titulo.items() if k != "municipio"}
    cab.update(campos_titulo)
    if do_titulo.get("municipio"):
        cab["municipio_titulo"] = do_titulo["municipio"]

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
    if cab.get("municipio_titulo") or cab.get("municipio"):
        icp.campo("DASHBORD", "H15", _sem_acento(cab.get("municipio_titulo") or cab["municipio"]))
    if str(cab.get("placa") or "").strip():
        icp.campo("DASHBORD", "H16", str(cab["placa"]).strip().upper())
    if str(cab.get("plano") or "").strip():
        icp.campo("DASHBORD", "H17", str(cab["plano"]).strip())
    elif str(cab.get("tipo_nota") or "").strip().upper() == "PLANO DE OBRAS":
        avisos.append("tipo da nota PLANO DE OBRAS: informe o plano em DASHBORD!H17")
    if str(cab.get("alimentador") or "").strip():
        icp.campo("DASHBORD", "H18", str(cab["alimentador"]).strip())     # depois do H17 (que apaga o H18)
    for ref, chave in (("D4", "nota"), ("G4", "sap"), ("D5", "bairro"), ("G5", "municipio"), ("D7", "projetista")):
        v = str(cab.get(chave) or "").strip()
        if v:
            icp.campo("ODI", ref, v)

    # 4. componentes
    m_odi = mapear_odi(entidades or [], com_parametros=False)
    blocos = 0
    avisos += _escolher_postes(icp, icp.modelo, [b for b in m_odi["blocos"] if b["aba"] in ed.abas])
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
    mudancas = []                                                      # TASK-281: aba «Mudanças ICP» do relatório detalhado
    for c in trocados:
        mudancas.append({"lista": "ODI", "tipo": "código trocado pela ICP", "codigo": c, "desc": descs.get(pares[c], ""), "qtd_icp": None, "qtd_final": None,
                         "local": "DE-PARA KIM", "ativos": "", "motivo": f"a ICP troca {c} por {pares[c]} (material temporário substituto)"})
    for linha in m_odi["linhas"]:
        if any(o.startswith("a ICP não tem a estrutura pronta") for o in linha["obs"].split("; ")):
            mudancas.append({"lista": "ODI", "tipo": "estrutura dividida", "codigo": "", "desc": linha["ativo"], "qtd_icp": None, "qtd_final": linha["qtd"],
                             "local": linha["aba"], "ativos": linha["ativo"], "motivo": next(o for o in linha["obs"].split("; ") if o.startswith("a ICP não tem"))})
    for b in m_odi["blocos"]:
        for a in b["ajustes"]:
            mudancas.append({"lista": "ODI", "tipo": "fator G alterado", "codigo": a["codigo"], "desc": "", "qtd_icp": a.get("de", ""), "qtd_final": a["valor"],
                             "local": f"{b['aba']}!{a['celula']}", "ativos": ", ".join(b["ativos"]),
                             "motivo": f"o OrçaCore compõe {', '.join(b['ativos'])} com outra quantidade deste item (fator editável da ICP)"})
    reservado_odi, motivos_odi = {}, {}
    for s in m_odi["sem_bloco"]:
        if s.get("motivo"):
            avisos.append(f"{s['ativo']} ({s['modo']}): {s['motivo']} na ODI")
            mudancas.append({"lista": "ODI", "tipo": "lançado como avulso", "codigo": "", "desc": s["ativo"], "qtd_icp": None, "qtd_final": None,
                             "local": "", "ativos": s["ativo"], "motivo": s["motivo"]})
            for c, (_m, q) in s["itens"].items():
                c2 = pares.get(_cod(c), _cod(c))
                reservado_odi[c2] = reservado_odi.get(c2, 0.0) + q
                motivos_odi[c2] = s["motivo"].split(":")[0]
        else:
            avisos.append(f"{s['ativo']} ({s['modo']}): sem bloco na ICP, itens lançados como avulsos na ODI")

    # 5. GERAR LISTA + ENVIAR ODI
    icp.gerar_lista() if local else None
    lista_odi = icp.enviar_odi() if local else []
    encaixes = []
    if local:                                                          # TASK-280: o que a ICP não gerou vai, se couber, num bloco que a ICP já tem
        usados = {(bb["aba"], int(c["celula"][1:])): float(c["valor"] or 0) for bb in m_odi["blocos"] for c in bb["celulas"]
                  if c["celula"].startswith("A")}                       # TASK-288: G12/G13 da cerca são entradas do bloco, não quantidade
        fatores = {(bb["aba"], int(a["celula"][1:])): (a["valor"] if isinstance(a["valor"], (int, float)) else None) for bb in m_odi["blocos"] for a in bb["ajustes"]}
        lista_odi, enc, av_enc = encaixar_odi(icp, _somar(odi), lista_odi, usados, fatores, reservado=reservado_odi)
        encaixes += enc
        avisos += av_enc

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
    reservado_odd, motivos_odd = {}, {}
    for s in m_odd["sem_item"]:
        if s.get("motivo"):
            avisos.append(f"{s['ativo']} ({s['modo']}): {s['motivo']} na ODD")
            mudancas.append({"lista": "ODD", "tipo": "lançado como avulso", "codigo": "", "desc": s["ativo"], "qtd_icp": None, "qtd_final": None,
                             "local": "", "ativos": s["ativo"], "motivo": s["motivo"]})
            for c, (_m, q) in s["itens"].items():
                reservado_odd[_cod(c)] = reservado_odd.get(_cod(c), 0.0) + q
                motivos_odd[_cod(c)] = s["motivo"].split(":")[0]
        else:
            avisos.append(f"{s['ativo']} ({s['modo']}): sem item na DESAT da ICP, itens lançados como avulsos na ODD")
    lista_odd = icp.gerar_odd() if local else []
    if local:
        lista_odd, enc, av_enc = encaixar_odd(icp, _somar(odd), lista_odd, linhas_desat, LINHA_DESAT2 + len(linhas_desat), FIM_DESAT2,
                                              reservado=reservado_odd)
        encaixes += enc
        avisos += av_enc
    origem = {"ODI": _ativos_por_codigo(entidades, "I", pares), "ODD": _ativos_por_codigo(entidades, "R")}
    for e in encaixes:
        avisos.append(f"{e['lista']}: {e['codigo']} ×{_n(e['qtd'])} encaixado na aba {e['aba']} ({e['bloco']}, {', '.join(e['celulas'])}) em vez de avulso")
        mudancas.append({"lista": e["lista"], "tipo": "encaixado", "codigo": e["codigo"], "desc": "", "qtd_icp": None, "qtd_final": e["qtd"],
                         "local": f"{e['aba']}!{','.join(e['celulas'])}", "ativos": _origem(e["codigo"], origem[e["lista"]]),
                         "motivo": f"item que o bloco da estrutura não traz: encaixado em {e['bloco']} (fica se rodar as macros de novo)"})

    # 7. ajustes "à mão": a ODI e a ODD ficam iguais ao orçamento (quantidade corrigida na linha, linha a mais apagada, avulso no fim)
    listas = {"odi": listas_da_icp(lista_odi, volta), "odd": listas_da_icp(lista_odd)}     # TASK-279: como a ICP gerou, antes de ajustar à mão
    resumo = {"blocos": blocos, "desat2": len(linhas_desat), "encaixados": len(encaixes), "contrato": _texto(icp.valor("DASHBORD", "B10")) if local else ""}
    diferencas = []
    for aba, linhas, lista in (("ODI", odi, lista_odi), ("ODD", odd, lista_odd)):
        orcado = _somar(linhas)
        diferencas += _diferencas(orcado, lista, aba, origem[aba])
        final, av, ajustes, cont = _ajustar(orcado, lista, aba, mudancas, origem[aba], motivos_odi if aba == "ODI" else motivos_odd,
                                            reservado_odi if aba == "ODI" else reservado_odd)
        avisos += ajustes
        for i, (tipo, cod, q, centro, desc) in enumerate(final):
            r = LINHA_LISTA + i
            for col, v in (("C", tipo), ("D", cod), ("E", q), ("F", centro), ("G", desc)):
                icp.escrever(aba, f"{col}{r}", v)
        if len(lista) > len(final):                                    # sobraram linhas da lista da ICP (linhas apagadas): limpa o fim
            icp.limpar(aba, f"C{LINHA_LISTA + len(final)}:G{LINHA_LISTA + len(lista) - 1}")
        resumo[aba.lower()] = {"gerados": len(lista) - cont["removidos"], "ajustados": cont["ajustados"], "removidos": cont["removidos"], "avulsos": len(av),
                               "lista_avulsos": [{"tipo": t, "codigo": c, "qtd": q, "desc": d} for t, c, q, _ce, d in av]}
    avisos += icp.avisos
    if icp.livro.nao_suportadas:
        avisos.append(f"{len(icp.livro.nao_suportadas)} fórmula(s) da ICP não calculadas aqui (ex.: {sorted(icp.livro.nao_suportadas)[:3]}): confira as listas no Excel")
    resumo["do_titulo"] = do_titulo
    return {"arquivo": ed.salvar() if salvar else None, "resumo": resumo, "avisos": avisos, "passos": icp.passos, "diferencas": diferencas, "encaixes": encaixes,
            "listas": listas, "mudancas": mudancas, "de_para": {c: pares[c] for c in trocados}}


def _texto(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, ErroExcel):
        return v.codigo
    return "" if v is VAZIO else str(v)
