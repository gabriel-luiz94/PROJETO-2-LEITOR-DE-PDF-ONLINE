"""services/icp_mapa.py — Onde cada ativo orçado entra na planilha ICP V1.62 (TASK-256).

Entrada: as "entidades" do processar_calculo(com_entidades=True) — cada ativo do pedido com os códigos que ele gerou.
Saída: para o ODI, o bloco da ICP (aba, título, célula da quantidade) e os ajustes de célula (coluna G) que fazem a ICP dar o mesmo que o orçamento;
para o ODD, a linha da lista de desativação (DESAT2: tipo, categoria, item, quantidade, LM/LV).

O bloco certo é achado pelos CÓDIGOS (o ativo e o bloco que têm mais códigos em comum), não pelo nome: os nomes da base e as abas da ICP não batem
sempre (N1 com poste circular é a aba "N1 R"). Cabos usam a tabela data/icp/icp_cabos.json (todos os blocos de cabo nu têm os mesmos serviços).
Dados da ICP: data/icp/icp_vXYZ.json, um por versão (gerados por scripts/extrair_icp.py; a versão vem de services/icp_versao).
"""
import json
import os
import re
from statistics import median

import config

_DADOS = {}                                                               # versão → mapa (TASK-339)
_TOL = 0.005
AUTOMATICOS = ("SDETU",)                                                 # códigos que a ICP calcula fora dos blocos (distribuição de postes, transporte)
TIPO_DO_FILTRO = {"1": "POSTE", "2": "CONDUTOR", "3": "ESTRUTURA", "4": "ESTRUTURA", "5": "EQUIPAMENTO", "6": "EQUIPAMENTO", "7": "EQUIPAMENTO"}


def carregar(versao=None):
    """Mapa da ICP da versão pedida (TASK-339: a do arquivo que está sendo preenchido — services/icp_versao.usar —, senão a atual)."""
    from services import icp_versao
    versao = versao or icp_versao.atual()
    if versao not in _DADOS:
        with open(icp_versao.arquivo(versao), encoding="utf-8") as a:
            dados = json.load(a)
        pasta = config._get_resource_path(os.path.join("data", "icp"))
        with open(os.path.join(pasta, "icp_cabos.json"), encoding="utf-8") as a:
            dados["cabos"] = json.load(a)["cabos"]
        for b in dados["blocos"]:
            b["_cods"] = {_norm(i["cod"]): ("M" if i["mdo"] == "M" else "N") for i in b["itens"]}
        for x in dados["desat"]:
            x["_cods"] = {_norm(i["cod"]): ("M" if i["mdo"] == "M" else "N") for i in x["itens"]}
        _DADOS[versao] = dados
    return _DADOS[versao]


def _norm(cod) -> str:
    """Serviço de linha morta e de linha viva contam como o mesmo código na hora de achar o bloco (SDEMU3203II ~ SDEVU3203II)."""
    return re.sub(r"^(SD[A-Z])[MV]U", r"\1*U", str(cod or "").strip().upper())


def _nome(t) -> str:
    return re.sub(r"[^A-Z0-9/]", "", str(t or "").upper())


def _titulo(t) -> str:
    """Título de bloco comparável: a ICP tem NBSP em alguns ("CABO NU CAL\xa0 2 AWG AMES") — TASK-283."""
    return " ".join(str(t or "").replace("\xa0", " ").split()).upper()


def _mdo(m) -> str:
    return "M" if str(m or "").strip().upper().startswith("M") and "OBRA" not in str(m).upper() else "N"


def modo(operacao, e=None) -> str:
    """LV só com operação viva (*I/*R) E, quando a entidade é dada, algum código de linha viva (SDEV…) entre os itens que a base gerou para ela
    (TASK-282: na base, LV ⇔ código SDEV). Ativo sem código LV na base (poste, cabo multiplexado…) sai LM mesmo numa linha *I."""
    if not str(operacao or "").strip().startswith("*"):
        return "LM"
    if e is not None and isinstance(e.get("itens"), list) and not tem_codigo_lv(e):
        return "LM"
    return "LV"


def tem_codigo_lv(e) -> bool:
    return any(str(i.get("codigo") or "").strip().upper().startswith("SDEV") for i in e.get("itens") or [])


def instalando(operacao) -> bool:
    return str(operacao or "").strip().lstrip("*").upper() == "I"


def tipo_da_entidade(e) -> str:
    if e.get("origem") == "CABOS":
        return "CONDUTOR"
    return TIPO_DO_FILTRO.get(str(e.get("filtro") or "").split(".")[0].strip(), "DIVERSOS")


def parametros(e) -> str:
    return ", ".join(f"{k.lower()}={v}" for k, v in (e.get("params") or {}).items())


def _fmt(v) -> str:
    v = round(float(v), 4)
    return str(int(v)) if v == int(v) else f"{v:.4f}".rstrip("0").rstrip(".").replace(".", ",")


def _totais(e, op) -> dict:
    """{codigo: (mdo, qtd)} dos itens da entidade na operação (I ou R)."""
    saida = {}
    for it in e.get("itens") or []:
        if it["operacao"] == op:
            m, q = saida.get(it["codigo"], (_mdo(it["mdo"]), 0.0))
            saida[it["codigo"]] = (m, q + float(it["qtd"]))
    return saida


def nomes_preferidos(e) -> list:
    """Nomes (normalizados) da aba/item da ICP com o nome do ativo, na ordem de preferência: a variante do poste primeiro (N3 em poste circular = "N3 R",
    em poste de fibra = "N3 FIBRA"), depois o nome puro."""
    base = _nome(e.get("ativo"))
    poste = str((e.get("params") or {}).get("POSTE") or "").strip().upper()
    nomes = []
    if poste.endswith("R"):
        nomes.append(base + "R")
    elif poste.endswith("F") or poste.endswith("FV"):
        nomes.append(base + "FIBRA")
    return nomes + [base]


_ABAS_LIGADAS = None


def _abas_ligadas() -> set:
    """Abas de bloco que OUTRAS abas leem (a TRAFOS liga sozinha o kit da AVULSO_TRAFO): ligar um bloco delas gera itens fora do bloco."""
    global _ABAS_LIGADAS
    if _ABAS_LIGADAS is None:
        from services.icp_macros import carregar_modelo                # import tardio: o modelo de fórmulas só é lido quando precisa
        blocos = {b["aba"] for b in carregar()["blocos"]}
        ligadas = set()
        for aba, formulas in carregar_modelo()["formulas"].items():
            if aba in ("XXX", "Mat_Base_2"):
                continue
            for f in formulas.values():
                for m in re.finditer(r"\$(?:'([^']+)'|([A-Za-z0-9_\-]+))\.", str(f)):
                    alvo = m.group(1) or m.group(2)
                    if alvo != aba and alvo in blocos:
                        ligadas.add(alvo)
        _ABAS_LIGADAS = ligadas
    return _ABAS_LIGADAS


def _fixos(cand) -> set:
    """Códigos que o bloco/item gera sem dar para zerar: fator travado ou quantidade = A (bloco); todos os itens (DESAT)."""
    if "itens" in cand and cand["itens"] and "f" in cand["itens"][0]:
        return {_norm(i["cod"]) for i in cand["itens"] if i.get("f")}
    return {_norm(i["cod"]) for i in cand.get("itens", []) if (i.get("trava") or i.get("d") not in ("G", "GxA")) and (i.get("g") or i.get("d") == "A")}


_RE_CIRCULAR = re.compile(r"\[\s*R\s*\]|CIRCULAR")


def _nomes_do_cand(c) -> set:
    """Nomes de um bloco/item para casar com o ativo: a ABA e o TÍTULO do bloco (TASK-289: o bloco FLBIT fica na aba «IT-1», o IBIT na «TCI-T»).
    No título, «[ R ]»/«POSTE CIRCULAR» viram o sufixo R ("FLBIT [ R ] - PT CIRCULAR" → FLBITR) e «POSTE DT» sai ("CEJ2 POSTE DT" → CEJ2)."""
    nomes = {_nome(c.get("aba") or c.get("item"))}
    if c.get("titulo"):
        t = _titulo(c["titulo"])
        nucleo = re.sub(r"\[\s*R\s*\]|-?\s*PT CIRCULAR|POSTE CIRCULAR|POSTE DT", " ", t)
        nomes.add(_nome(nucleo) + ("R" if _RE_CIRCULAR.search(t) else ""))
    return nomes - {""}


def _materiais_travados_a_mais(cand, ent) -> bool:
    """O bloco gera sozinho (fator travado) algum MATERIAL que o ativo não tem — ligar por semelhança de códigos poria na ICP peça que a obra não usa."""
    return any(c not in ent and cand["_cods"].get(c) == "M" for c in _fixos(cand))


# TASK-291: ativos que vão para a aba com o NOME deles mesmo quando o bloco gera sozinho material que o ativo não tem (luminária em poste circular → RELOC_LUMINARIA,
# que é de poste DT: arruela travada × cinta da base). A aba fica preenchida e a diferença de material se ajusta à mão na ICP (a lista sai corrigida).
FORCAR_PELO_NOME = {"LUMI"}


def _melhor(candidatos, tot, nomes=()):
    """Candidato (bloco ou item da DESAT) para os códigos do ativo. Nota = códigos em comum ÷ todos (material pesa 2, serviço 1); precisa ter material em
    comum quando o ativo tem material. Se a aba/item com o NOME do ativo (`nomes`, em ordem de preferência) tiver nota mínima, ela vence: blocos de
    estruturas vizinhas têm quase os mesmos códigos (N3 e N4, U3 e U3-3) e só o nome desempata com segurança."""
    ent = {}
    for c, (m, _q) in tot.items():
        ent[_norm(c)] = m
    if not ent:
        return None, 0.0
    tem_mat = "M" in ent.values()
    notas = []
    for cand in candidatos:
        comum = set(ent) & set(cand["_cods"])
        if not comum or (tem_mat and not any(ent[c] == "M" for c in comum)):
            continue
        todos = dict(cand["_cods"], **ent)
        peso = lambda cods: sum(2 if todos.get(c) == "M" else 1 for c in cods)
        notas.append((peso(comum) / peso(set(ent) | set(cand["_cods"])), cand))
    validas = [(n, c) for n, c in notas if n >= 0.25]
    if not validas:
        for nome in nomes:                                                # TASK-280: a aba/item com o NOME exato do ativo vale mesmo com nota baixa
            pelo_nome = [(n, c) for n, c in notas if nome and nome in _nomes_do_cand(c)   # (CHAVE_FACA → aba CHAVE-FACA): os
                         and (_fixos(c) <= set(ent) or nome in FORCAR_PELO_NOME) and c.get("aba") not in _abas_ligadas()]   # fatores G e o encaixe acertam o resto — se o bloco não gerar
            if pelo_nome:                                                 # sozinho (fator travado, aba lida por outra) o que o orçamento não tem
                n, c = max(pelo_nome, key=lambda x: x[0])
                return c, n
        return None, max((n for n, _c in notas), default=0.0)
    for nome in nomes:
        pelo_nome = [(n, c) for n, c in validas if nome and nome in _nomes_do_cand(c)]          # TASK-289: aba OU título do bloco
        if pelo_nome:
            n, c = max(pelo_nome, key=lambda x: x[0])
            return c, n
    for nome in nomes:                                                    # depois, aba que começa com o nome (CE3 → "CE-3 FIM", "CE-3 DER")
        pelo_nome = [(n, c) for n, c in validas if nome and _nome(c.get("aba") or c.get("item")).startswith(nome)]
        if pelo_nome:
            n, c = max(pelo_nome, key=lambda x: x[0])
            return c, n
    sem_sobra = [(n, c) for n, c in validas if not _materiais_travados_a_mais(c, ent)]           # TASK-289: só pela semelhança, não liga bloco que
    if not sem_sobra:                                                     # gera material travado que o ativo não tem (B4BT → «FLABIM 90°»: alça
        return None, max(n for n, _c in validas)                          # de ramal monofásico): fica avulso
    n, c = max(sem_sobra, key=lambda x: x[0])
    return c, n


def _qtd_do_bloco(bloco, tot, padrao) -> float:
    """Quantidade a digitar na célula do bloco, deduzida dos códigos: total ÷ fator (linhas G×A) ou o total (linhas que repetem a quantidade)."""
    razoes = []
    for i in bloco["itens"]:
        q = tot.get(i["cod"], (None, 0.0))[1]
        if not q:
            continue
        if i["d"] == "GxA" and isinstance(i["g"], float) and i["g"] > 0:
            razoes.append(q / i["g"])
        elif i["d"] == "A":
            razoes.append(q)
    return round(median(razoes), 4) if razoes else padrao


# ───────────────────────────── ODI ─────────────────────────────

def _dados_do_cabo(e):
    """Cabo do icp_cabos.json pelo ativo ou, se não achar, pelo texto digitado: o cálculo corta a vírgula do nome («S336,4» → S336) — TASK-284."""
    cabos = carregar()["cabos"]
    for k in (e.get("ativo"), e.get("texto")):
        k = str(k or "").strip().upper()
        if k in cabos:
            return cabos[k]
    k = str(e.get("ativo") or "").strip().upper()
    iguais = [v for c, v in cabos.items() if c.split(",")[0] == k]        # S336 → S336,4 (único com esse começo)
    return iguais[0] if len(iguais) == 1 else None


# TASK-288: cerca → bloco de aterramento de cerca da ICP + as entradas do bloco (G12 = tipo do arame, G13 = quantidade de fios)
_CERCA_ABAS = {"CERCA_PL": "ATERRA PARAL", "CERCA_TR": "ATERRA TRANS", "CERCA_POR": "ATERRA PORT"}
_CERCA_TIPO = {"PA": "ATERRA PARAL", "T": "ATERRA TRANS", "P": "ATERRA PORT"}


def _cerca_odi(e, dados=None):
    """Cerca (CERCA_PL / CERCA_TR / CERCA_POR, ou a CERCA antiga pelo tipo PA/T/P) → o bloco da ICP, com A4 = quantidade, G12 = LISO/FARPADO e
    G13 = número de fios (do `descr`, ex.: 8F). Assim as fórmulas da própria ICP dão o que a base dá (conferido na V1.62)."""
    nome = str(e.get("ativo") or "").upper()
    params = {str(k).upper(): v for k, v in (e.get("params") or {}).items()}
    aba = _CERCA_ABAS.get(nome) or (_CERCA_TIPO.get(str(params.get("TIPO") or "").upper()) if nome == "CERCA" else None)
    if not aba:
        return None
    m = re.match(r"^\s*(\d+)\s*([LF])", str(params.get("DESCR") or "").upper())
    if not m:
        return None
    bloco = next((b for b in (dados or carregar())["blocos"] if b["aba"] == aba), None)
    if bloco is None:
        return None
    return {"bloco": bloco, "linha": bloco["l"], "valor": float(e.get("qtd") or 0), "unidade": "", "obs": "", "cabo": False,
            "extras": {"G12": "LISO" if m.group(2) == "L" else "FARPADO", "G13": int(m.group(1))}}


def _cabo_odi(e):
    d = _dados_do_cabo(e)
    if not d or "odi" not in d:
        return None
    fases = int(round(float(e.get("fases") or 3)))
    alvo = d["odi"].get(str(fases)) or d["odi"].get("*") or d["odi"].get("3")
    aba, titulo, unidade = alvo
    bloco = next((b for b in carregar()["blocos"] if b["aba"] == aba and _titulo(b["titulo"]) == _titulo(titulo)), None)
    if not bloco:
        return None
    qtd = float(e.get("qtd") or 0)
    valor = {"KM3": qtd / 3000, "KM1": qtd / 1000, "M3": qtd / 3}.get(unidade, qtd)
    lv = modo(e["operacao"], e) == "LV"
    obs = ""
    if lv and unidade == "M":
        lv, obs = False, "o bloco de multiplexado não tem linha viva: lançado em LM"
    return {"bloco": bloco, "linha": bloco["l"] + (1 if lv else 0), "valor": valor, "unidade": {"KM3": "km de linha", "KM1": "km", "M3": "m de linha", "M": "m"}[unidade], "obs": obs, "cabo": True}


SO_AVULSO = {"B4MT_RL", "RL", "RL_REAP"}                               # TASK-281: obra de religador vai inteira como avulso (pedido do usuário)
SO_AVULSO_REGULADOR = {"REGULADOR", "RT", "REGULADOR_REAP", "RT_REAP"}     # TASK-344: a ICP não tem aba de regulador — idem


def so_avulso(e):
    """Motivo, se a entidade vai INTEIRA como avulso na ICP (sem bloco, sem DESAT2); senão None.
    Religador: B4MT_RL, RL (e RL_REAP), para-raio do religador (PARA_RAIO tipo=RL) e aterramento do religador (ATRINT_EQ/ATREXT_EQ tipo=RL…).
    Regulador de tensão: REGULADOR/RT e REGULADOR_REAP/RT_REAP (TASK-344) — sem isso o mapa o encaixava em outra aba (CE-4 CF R)."""
    a = str(e.get("ativo") or "").strip().upper()
    tipo = str((e.get("params") or {}).get("TIPO") or "").strip().upper()
    if a in SO_AVULSO or (a in ("PARA_RAIO", "PARA_RAIO_REAP") and tipo == "RL") or (a in ("ATRINT_EQ", "ATREXT_EQ") and tipo.startswith("RL")):
        return "obra de religador: lançado integralmente como avulso"
    if a in SO_AVULSO_REGULADOR:
        return "obra de regulador: lançado integralmente como avulso"
    return None


BT_NUA = {"B1BT", "B2BT", "B3BT", "B4BT"}                                    # TASK-289: estruturas de BT nua — a ICP não tem bloco delas na ODI


def so_avulso_odi(e):
    """Motivo, se a entidade vai INTEIRA como avulso só na ODI (na ODD a DESAT tem o item). BT nua (B1BT…B4BT): pedido do usuário (03/12/2026) —
    sem bloco na ICP, ligar outro por semelhança mostraria uma estrutura que a obra não tem (ex.: LN1)."""
    if str(e.get("ativo") or "").strip().upper() in BT_NUA:
        return "estrutura de BT nua: a ICP não tem bloco dela, lançada integralmente como avulso"
    return None


def _bloco_por_nome(dados, nomes):
    for n in nomes:
        achados = sorted((b for b in dados["blocos"] if _nome(b["aba"]) == n), key=lambda b: b["l"])
        if achados:
            return achados[0]
    return None


def dividir(e, tot, dados=None):
    """TASK-281: estrutura com trafo que a ICP não tem pronta (CE_4_TR: não há aba «CE-4 TR») = bloco da ESTRUTURA (CE-4, ou CE-4 R em
    poste circular) + bloco TT (TT R em poste circular) para o trafo. Cada código vai para o bloco que o tem (estrutura primeiro); o que nenhum tem
    fica com a estrutura (encaixe ou avulso depois). O TT só entra se receber algum código. Devolve [(bloco, totais)] ou None."""
    dados = dados or carregar()
    base = _nome(e.get("ativo"))
    m = re.fullmatch(r"(.+?)TR", base)                                 # só «_TR»: as «_TT» a ICP já tem (N1TT-B1TT, N3-TT B3TT)
    if not m or any(_nome(b["aba"]).startswith(base) for b in dados["blocos"]):   # a ICP tem a estrutura pronta (CE-2 TR, «N1TT-B1TT» p/ N1_TT…)
        return None
    circular = str((e.get("params") or {}).get("POSTE") or "").strip().upper().endswith("R")
    estrutura = _bloco_por_nome(dados, ([m.group(1) + "R"] if circular else []) + [m.group(1)])
    if estrutura is None:
        return None
    trafo = _bloco_por_nome(dados, (["TTR"] if circular else []) + ["TT"])
    da_estrutura, do_trafo = {}, {}
    for c, mq in tot.items():
        n = _norm(c)
        if n in estrutura["_cods"] or trafo is None or n not in trafo["_cods"]:
            da_estrutura[c] = mq
        else:
            do_trafo[c] = mq
    partes = [(estrutura, da_estrutura)]
    if do_trafo:
        partes.append((trafo, do_trafo))
    return partes


def mapear_odi(entidades, com_parametros=True) -> dict:
    """Linhas do relatório (uma por tipo + ativo + modo; com `com_parametros`, também por parâmetros) e o preenchimento por bloco (célula da quantidade, ajustes da coluna G, itens avulsos)."""
    dados = carregar()
    grupos, blocos = {}, {}
    sem_bloco = []
    for e in entidades or []:
        if not instalando(e.get("operacao")):
            continue
        tot = _totais(e, "I")
        chave = (tipo_da_entidade(e), e["ativo"], parametros(e) if com_parametros else "", modo(e["operacao"], e))
        g = grupos.setdefault(chave, {"tipo": chave[0], "ativo": chave[1], "parametros": chave[2], "modo": chave[3], "qtd": 0.0, "desc": e.get("desc", ""),
                                      "origem": e.get("origem", ""), "icp": {}, "obs": set()})
        g["qtd"] += float(e.get("comprimento") or 0) if e.get("origem") == "CABOS" and e.get("comprimento") else float(e.get("qtd") or 0)
        if e.get("origem") == "CABOS":
            g["unidade"] = "m"
        m = _cabo_odi(e) if e.get("origem") == "CABOS" else _cerca_odi(e, dados)
        if m is not None:
            partes = [(m, tot)]
        else:
            motivo = so_avulso(e) or so_avulso_odi(e)
            if motivo:                                                     # TASK-281: religador — tudo avulso, com o motivo (TASK-289: e BT nua)
                if tot:
                    sem_bloco.append({"ativo": e.get("texto") or e["ativo"], "modo": modo(e["operacao"], e), "itens": tot, "motivo": motivo})
                g["obs"].add(motivo)
                continue
            nomes = nomes_preferidos(e)
            pedida = 0.0 if e.get("origem") == "CABOS" else float(e.get("qtd") or 0)    # TASK-283: cabo sem bloco próprio: a quantidade sai dos códigos (metro × km)
            # a quantidade do pedido (tabelas de Cabos e Demais Ativos) vai na célula A;
            divisao = dividir(e, tot, dados)                               # os fatores G acertam o resto
            if divisao:
                partes = [({"bloco": bl, "linha": bl["l"], "valor": pedida or _qtd_do_bloco(bl, sub, 0.0), "unidade": "", "obs": "", "cabo": False}, sub)
                          for bl, sub in divisao]
                g["obs"].add("a ICP não tem a estrutura pronta: dividida em " + " + ".join(bl["aba"] for bl, _s in divisao))
            else:
                bloco, _nota = _melhor(dados["blocos"], tot, nomes)
                if bloco is None:
                    if tot:
                        sem_bloco.append({"ativo": e.get("texto") or e["ativo"], "modo": modo(e["operacao"], e), "itens": tot})
                        g["obs"].add("sem bloco correspondente na ICP")
                    else:
                        g["obs"].add("não gerou itens no cálculo (confira os parâmetros)")
                    continue
                if not _fixos(bloco) <= {_norm(c) for c in tot}:            # TASK-291 (FORCAR_PELO_NOME): o bloco traz material que o ativo não usa
                    g["obs"].add("o bloco da ICP traz material que este ativo não usa (ex.: poste circular): ajuste à mão na aba")
                if tipo_da_entidade(e) not in ("POSTE", "CONDUTOR") and not any(_nome(bloco["aba"]).startswith(n) for n in nomes):
                    g["obs"].add("bloco escolhido pelos códigos (a ICP não tem aba com o nome do ativo): confira")
                partes = [({"bloco": bloco, "linha": bloco["l"], "valor": pedida or _qtd_do_bloco(bloco, tot, 0.0), "unidade": "", "obs": "", "cabo": False}, tot)]
        for m, sub in partes:
            b = m["bloco"]
            ref = (b["aba"], b["l"])
            acc = blocos.setdefault(ref, {"aba": b["aba"], "titulo": b["titulo"], "bloco": b, "celulas": {}, "totais": {}, "ativos": set(), "cabo": m["cabo"]})
            acc["celulas"][m["linha"]] = acc["celulas"].get(m["linha"], 0.0) + m["valor"]
            poste_e = str((e.get("params") or {}).get("POSTE") or "").strip().upper()
            if poste_e and not m.get("cabo"):                                     # TASK-343: o poste escolhe a fixação nas abas com "DEFINIR POSTE"
                pp_ = acc.setdefault("postes", {})
                pp_[poste_e] = pp_.get(poste_e, 0.0) + (m["valor"] or 0.0)
            for ref_x, v_x in (m.get("extras") or {}).items():                # TASK-288: entradas do bloco (tipo de arame, nº de fios da cerca)
                ex = acc.setdefault("extras", {})
                if ref_x in ex and ex[ref_x] != v_x:
                    g["obs"].add(f"{b['aba']}: cercas com {ref_x} diferente no mesmo bloco; a ICP usa {ex[ref_x]} (o resto é corrigido na lista)")
                    acc.setdefault("avisos_extra", set()).add(                 # TASK-343: aparece também nos avisos do preenchimento
                        f"cercas com {ref_x} diferente na mesma aba ({ex[ref_x]} e {v_x}): a aba só aceita um valor e a ICP calcula todas com {ex[ref_x]}")
                    continue
                ex[ref_x] = v_x
            acc["ativos"].add(e.get("texto") or e["ativo"])
            for c, (mm, q) in sub.items():
                m0, q0 = acc["totais"].get(c, (mm, 0.0))
                acc["totais"][c] = (m0, q0 + q)
            ic = g["icp"].setdefault((b["aba"], b["titulo"], f"A{m['linha']}"), 0.0)
            g["icp"][(b["aba"], b["titulo"], f"A{m['linha']}")] = ic + m["valor"]
            if m["obs"]:
                g["obs"].add(m["obs"])

    linhas = []
    for g in grupos.values():
        icp = sorted(g["icp"].items())
        linhas.append({"tipo": g["tipo"], "ativo": g["ativo"], "parametros": g["parametros"], "modo": g["modo"], "qtd": round(g["qtd"], 4), "unidade": g.get("unidade", ""),
                       "desc": g["desc"], "aba": "; ".join(k[0] for k, _ in icp), "bloco": "; ".join(k[1] for k, _ in icp),
                       "celula": "; ".join(k[2] for k, _ in icp), "valor": "; ".join(_fmt(v) for _, v in icp), "obs": "; ".join(sorted(g["obs"]))})
    ordem = {"POSTE": 0, "ESTRUTURA": 1, "EQUIPAMENTO": 2, "CONDUTOR": 3, "DIVERSOS": 4}
    linhas.sort(key=lambda x: (x["modo"] != "LV", ordem.get(x["tipo"], 9), x["ativo"], x["parametros"]))
    return {"linhas": linhas, "blocos": [_ajustes(acc) for acc in sorted(blocos.values(), key=lambda a: (a["aba"], a["bloco"]["l"]))], "sem_bloco": sem_bloco}


def _ajustes(acc) -> dict:
    """O que digitar no bloco para a ICP dar o que o orçamento deu: a(s) quantidade(s) na coluna A e os fatores da coluna G que mudam."""
    b, tot = acc["bloco"], acc["totais"]
    celulas = [{"celula": f"A{l}", "valor": round(v, 4)} for l, v in sorted(acc["celulas"].items())]
    celulas += [{"celula": ref, "valor": v} for ref, v in sorted((acc.get("extras") or {}).items())]          # TASK-288
    a = sum(acc["celulas"].values())
    ajustes, avisos = [], []
    if not acc["cabo"]:
        derivados = {i["cod"] for i in b["itens"] if i["g"] == "F"}
        vistos = set()
        for i in b["itens"]:
            cod = i["cod"]
            if i["g"] == "F" or cod in derivados or i["d"] not in ("G", "GxA", "A"):
                continue
            alvo = 0.0 if cod in vistos else tot.get(cod, (None, 0.0))[1]
            vistos.add(cod)
            if i["d"] == "A":
                if abs(alvo - a) > _TOL:
                    avisos.append(f"{cod}: a ICP dá {_fmt(a)} (a quantidade do bloco); o orçamento tem {_fmt(alvo)}")
                continue
            g = i["g"] if isinstance(i["g"], float) else 0.0
            atual = g * a if i["d"] == "GxA" else g
            if abs(alvo - atual) <= _TOL:
                continue
            if i.get("trava"):                                             # aba protegida: o fator não pode ser mudado na ICP
                avisos.append(f"{cod}: a ICP dá {_fmt(atual)} e o orçamento tem {_fmt(alvo)} (o fator G{i['l']} é travado na ICP)")
                continue
            novo = (alvo / a if a else 0.0) if i["d"] == "GxA" else alvo
            ajustes.append({"celula": f"G{i['l']}", "valor": "" if abs(novo) <= 1e-9 else round(novo, 4), "codigo": cod,
                            "de": "" if not g else g})
    else:
        extras = sorted({i["cod"] for i in b["itens"] if i["mdo"] == "M" and i["cod"] not in tot})
        if extras:
            avisos.append("a ICP também gera " + ", ".join(extras) + " (calculados pelo bloco do cabo; o orçamento não tem)")
    codigos_bloco = {i["cod"] for i in b["itens"]}
    avulsos = []
    for c, (m, q) in sorted(tot.items()):
        if c in codigos_bloco or not q:
            continue
        if c.upper().startswith(AUTOMATICOS):
            avisos.append(f"{c} ×{_fmt(q)}: a ICP calcula sozinha (transporte/distribuição), confira o total")
        else:
            avulsos.append({"codigo": c, "mdo": m, "qtd": round(q, 4)})
    gerados = {c: round(q, 6) for c, (m, q) in tot.items() if c in codigos_bloco and q}                # TASK-266: o que a ICP gera por este bloco (preenchimento da ICP)
    avisos += sorted(acc.get("avisos_extra") or ())
    return {"aba": acc["aba"], "titulo": acc["titulo"], "l": b["l"], "cabo": acc["cabo"], "celulas": celulas, "ajustes": ajustes, "avisos": avisos, "avulsos": avulsos,
            "ativos": sorted(acc["ativos"]), "gerados": gerados, "postes": dict(acc.get("postes") or {})}


# ───────────────────────────── ODD ─────────────────────────────

_ESFORCOS = ("100", "150", "200", "300", "400", "500", "600", "800", "1000", "1300", "1500", "2000", "3000")


def altura_do_poste(nome):
    """Altura (m) pelo nome do poste da base: 12600D → 12, 111000R → 11, 75150F → 7,5 (altura + esforço em daN + tipo). None se não for poste."""
    m = re.match(r"^(\d+)([A-Z]+)$", str(nome or "").strip().upper())
    if not m:
        return None
    num = m.group(1)
    for n in (4, 3):
        alt, esf = num[:-n], num[-n:]
        if alt and esf in _ESFORCOS:
            h = int(alt)
            h = h / 10 if h > 20 else h
            if 5 <= h <= 30:                                               # TASK-266: 11300D = 11 m / 300 daN (não 1 m / 1300 daN)
                return h
    return None


def esforco_do_poste(nome):
    """(altura, esforço daN, tipo) pelo nome do poste da base: 111000R → (11, 1000, "R"), 11600FV → (11, 600, "FV"). None se não for poste."""
    m = re.match(r"^(\d+)([A-Z]+)$", str(nome or "").strip().upper())
    h = altura_do_poste(nome)
    if not m or h is None:
        return None
    num = m.group(1)
    alt = str(int(h * 10)) if h != int(h) else str(int(h))
    return h, int(num[len(alt):]), m.group(2)


def _opcao(texto):
    """"1000/12" → (1000, 12, "", nota); "400/11FV" → (400, 11, "FV", nota); "20000/12" (erro de digitação da N3+CFU R) → esforço 2000, com nota."""
    m = re.fullmatch(r"(\d+)/(\d+)([A-Z]*)", str(texto or "").strip().upper())
    if not m:
        return None
    esf, nota = int(m.group(1)), ""
    if str(esf) not in _ESFORCOS and str(esf // 10) in _ESFORCOS and esf % 10 == 0:
        nota = f"as fórmulas da ICP usam \"{texto}\" para o poste de {esf // 10}"
        esf //= 10
    return esf, int(m.group(2)), m.group(3), nota


def opcao_do_poste(poste, opcoes):
    """Opção do "DEFINIR POSTE" (D4) das abas de estrutura em poste circular para um poste da base (TASK-343).
    A opção decide só a fixação (cintas e parafusos): vale a do mesmo esforço; sem ela, a menor de esforço maior (ou a maior de todas).
    Poste de fibra modular (FV) usa as opções FV se a aba tiver. Devolve (opção, nota) ou (None, motivo)."""
    p = esforco_do_poste(poste)
    if p is None:
        return None, f"{poste}: nome de poste não reconhecido"
    h, esf, tipo = p
    ops = [(o, _opcao(o)) for o in opcoes]
    ops = [(o, x) for o, x in ops if x]
    fv = [(o, x) for o, x in ops if x[2] == "FV"]
    familia = fv if (tipo == "FV" and fv) else [(o, x) for o, x in ops if x[2] != "FV"]
    if not familia:
        return None, f"{poste}: a aba não tem opção de poste para ele"
    exatos = sorted((o for o, x in familia if x[0] == esf), key=lambda o: abs(_opcao(o)[1] - h))
    if exatos:
        o = exatos[0]
        return o, _opcao(o)[3]
    maiores = sorted(((x[0], o) for o, x in familia if x[0] > esf))
    o = maiores[0][1] if maiores else max(familia, key=lambda t: t[1][0])[0]
    return o, f"{poste}: a aba não tem opção de {esf} daN, foi usada {o}" + (f" ({_opcao(o)[3]})" if _opcao(o)[3] else "")


def escolher_poste_da_aba(postes, opcoes, classe=None):
    """Uma opção para a aba inteira (a ICP só aceita uma): a de mais estruturas. Devolve (opção, avisos).
    `classe(opção)`: opções com a mesma classe dão a mesma fixação (ex.: 1000/12 e 1500/12) e não geram aviso de mistura."""
    votos, avisos, notas = {}, [], set()
    for poste, q in sorted(postes.items()):
        o, nota = opcao_do_poste(poste, opcoes)
        if nota:
            notas.add(nota)
        if o:
            votos[o] = votos.get(o, 0.0) + (q or 1.0)
    if not votos:
        return None, sorted(notas)
    escolhida = max(sorted(votos), key=lambda o: votos[o])
    avisos += sorted(notas)
    classe = classe or (lambda o: o)
    if len({classe(o) for o in votos}) > 1:
        outras = ", ".join(f"{o} ({_fmt(v)})" for o, v in sorted(votos.items()) if classe(o) != classe(escolhida))
        avisos.append(f"estruturas em postes de esforços diferentes na mesma aba: a aba só aceita um poste e foi usado {escolhida} "
                      f"({_fmt(votos[escolhida])}); {outras} saem com a fixação de {escolhida} na ICP — confira cintas e parafusos")
    return escolhida, avisos


def _cabe_na_altura(item, h) -> bool:
    """O item da DESAT1 vale para a altura? "9 A 14 METROS" (9 ≤ h < 14), "14 METROS OU SUP" (h ≥ 14), "8 METROS" (h ≤ 8)."""
    t = item.upper()
    m = re.search(r"(\d+) A (\d+) METROS", t)
    if m:
        return int(m.group(1)) <= h < int(m.group(2))
    m = re.search(r"(\d+) METROS OU SUP", t)
    if m:
        return h >= int(m.group(1))
    m = re.search(r"(\d+) METROS", t)
    return h <= int(m.group(1)) if m else True


def _cabo_odd(e):
    d = _dados_do_cabo(e)
    if not d or "odd" not in d:
        return None
    fases = int(round(float(e.get("fases") or 3)))
    item, unidade = d["odd"].get(str(fases)) or d["odd"].get("*") or d["odd"].get("3")
    x = next((x for x in carregar()["desat"] if x["item"] == item), None)
    if not x:
        return None
    qtd = float(e.get("qtd") or 0)
    return x, round({"KM3": qtd / 3000, "KM1": qtd / 1000, "M3": qtd / 3}.get(unidade, qtd), 4)


def _diferencas(x, tot, modo_):
    """Códigos que a ICP gera e o orçamento não (e o contrário), no modo pedido."""
    lv = modo_ == "LV"
    icp = set()
    for i in x["itens"]:
        c = i["cod"].upper()
        viva = bool(re.match(r"^SD[A-Z]VU", c))
        morta = bool(re.match(r"^SD[A-Z]MU", c))
        if (lv and morta and any(_norm(j["cod"]) == _norm(c) and re.match(r"^SD[A-Z]VU", j["cod"].upper()) for j in x["itens"])) or (not lv and viva):
            continue
        icp.add(c)
    orc = {c.upper() for c in tot}
    obs = []
    if icp - orc:
        obs.append("a ICP também gera " + ", ".join(sorted(icp - orc)))
    if orc - icp:
        obs.append("o orçamento tem a mais " + ", ".join(sorted(orc - icp)))
    return "; ".join(obs)


def _razao(x, tot):
    """Quantidade do item da DESAT que reproduz os totais orçados (mediana de total ÷ fator)."""
    r = [tot[c][1] / i["f"] for i in x["itens"] for c in tot if c.upper() == i["cod"].upper() and i["f"]]
    return median(r) if r else None


def mapear_odd(entidades) -> dict:
    """Linhas da DESAT2 (tipo, categoria, item, qtd, LM/LV) somadas por item e modo, e os ativos removidos sem item na lista da ICP."""
    dados = carregar()
    linhas, sem_item = {}, []
    for e in entidades or []:
        if instalando(e.get("operacao")) or not str(e.get("operacao") or "").strip():
            continue
        tot = _totais(e, "R")
        motivo = so_avulso(e)
        if motivo:                                                         # TASK-281: religador — tudo avulso na ODD também
            if tot:
                sem_item.append({"tipo": tipo_da_entidade(e), "ativo": e.get("texto") or e["ativo"], "parametros": parametros(e), "modo": modo(e["operacao"], e),
                                 "qtd": float(e.get("qtd") or 0), "itens": tot, "motivo": motivo})
            continue
        achado = _cabo_odd(e) if e.get("origem") == "CABOS" else None
        if achado is None:
            candidatos = dados["desat"]
            h = altura_do_poste(e["ativo"]) if tipo_da_entidade(e) == "POSTE" else None
            if h is not None:                                              # postes do mesmo tipo têm os mesmos códigos: a altura escolhe o item
                candidatos = [x for x in candidatos if x["tipo"] != "POSTE" or _cabe_na_altura(x["item"], h)]
            servicos = {_norm(c) for c, (m, _q) in tot.items() if m == "N"}
            com_servico = [x for x in candidatos if servicos & set(x["_cods"])]
            if com_servico:                                                # TASK-289: o serviço de retirada diz a estrutura (B3_2 = 3205 → item N3, não N4)
                candidatos = com_servico
            nomes_e = nomes_preferidos(e)[-1:]
            x, _nota = _melhor(candidatos, tot, nomes_e)
            if x is None:
                sem_item.append({"tipo": tipo_da_entidade(e), "ativo": e.get("texto") or e["ativo"], "parametros": parametros(e), "modo": modo(e["operacao"], e),
                                 "qtd": float(e.get("qtd") or 0), "itens": tot})
                continue
            pedida = 0.0 if e.get("origem") == "CABOS" else float(e.get("qtd") or 0)    # TASK-283: cabo sem item próprio: a quantidade sai dos códigos
            gemeos = [y for y in candidatos if y["categoria"] == x["categoria"] and set(y["_cods"]) == set(x["_cods"])]
            pelo_nome = [y for y in gemeos if any(n in _nomes_do_cand(y) for n in nomes_e)]
            if pelo_nome:                                                  # TASK-289: entre gêmeos, o NOME do ativo vence (B1BT → item B1BT, não B3BT)
                x = pelo_nome[0]
            elif pedida and len(gemeos) > 1:                               # mesmos códigos (CHAVE FUSIVEL 1F × 3F): fica o que, com a quantidade pedida, dá o total orçado
                x = min(gemeos, key=lambda y: abs((_razao(y, tot) or pedida) - pedida))
            razao = _razao(x, tot)
            achado = (x, pedida or (round(razao, 4) if razao else 0.0))    # a quantidade pedida na tabela
        x, qtd = achado
        chave = (x["item"], modo(e["operacao"], e))
        l = linhas.setdefault(chave, {"tipo": x["tipo"], "categoria": x["categoria"], "item": x["item"], "qtd": 0.0, "modo": chave[1], "ativos": [], "totais": {}})
        l["qtd"] += qtd
        l["ativos"].append(e.get("texto") or e["ativo"])
        for c, (m, q) in tot.items():
            m0, q0 = l["totais"].get(c, (m, 0.0))
            l["totais"][c] = (m0, q0 + q)
    saida = []
    for l in linhas.values():
        x = next(x for x in dados["desat"] if x["item"] == l["item"])
        cods = {i["cod"].upper() for i in x["itens"]}
        saida.append({"tipo": l["tipo"], "categoria": l["categoria"], "item": l["item"], "qtd": round(l["qtd"], 4), "modo": l["modo"],
                      "ativos": ", ".join(dict.fromkeys(l["ativos"])), "obs": _diferencas(x, l["totais"], l["modo"]),
                      "gerados": {c: round(q, 6) for c, (m, q) in l["totais"].items() if c.upper() in cods and q}})          # TASK-266
    ordem = {"POSTE": 0, "ESTRUTURA": 1, "EQUIPAMENTO": 2, "CONDUTOR": 3, "DIVERSOS": 4}
    saida.sort(key=lambda x: (ordem.get(x["tipo"], 9), x["categoria"], x["item"], x["modo"]))
    return {"linhas": saida, "sem_item": sem_item}
