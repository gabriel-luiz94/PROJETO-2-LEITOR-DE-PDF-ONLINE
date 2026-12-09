"""
services/anotacao_outros.py — Notação compacta na tabela Outros (TASK-081).

Uma linha de Outros pode vir em dois formatos (nunca misturados). O usuário vê o que digitou; a tradução para o que o cálculo entende
é implícita (esta função):

    ANTIGO    ``DT11/600 1-N1``              tokens ``qtd-ativo`` separados por espaço (como sempre foi)
    COMPACTO  ``11600D, 2 N3, T3``           itens ``[quantidade ]ativo`` separados por ``, `` (vírgula + espaço)
              ``2 11600D, 2 N3, T3``

  * vírgula SEM espaço depois = separador decimal (``0,5 N3``); vírgula entre não-dígitos sem espaço (``11600D,N1``) é erro.
  * poste em notação compacta: ``<altura><esforço><letra>`` — D=DT, R=RC, F=CV, FV=FV (11300D = DT11/300, 7150FV = FV7/150).
  * apelidos cadastrados na coluna ATIVO da base (``DT11/300, 11300D``) valem em qualquer item, nos dois formatos.
  * cada estrutura ganha o parâmetro ``poste`` (``N1(POSTE=11600D)``) do poste mais próximo à ESQUERDA, se a assinatura do ativo tiver
    o parâmetro ``poste``; sem poste à esquerda vale o padrão.
  * operação M/*M: o poste é ignorado e os demais itens ficam I/*I.

Este arquivo tem a MESMA lógica de static/anotacao_outros.js (paridade testada em tests/test_anotacao_outros.py).
O "classico" é o leitor do formato antigo de cada chamador (cálculo, Totalizadora…): recebe o texto e devolve [{"ativo", "qtd"}].
"""
import re

from services import convencao_postes as cp
from services.ativo_parametros import (
    analisar_celula_base, apelidos_do_projeto, assinaturas_do_projeto, dividir_tokens, literal_de, nome_base,
)

_RE_QTD = re.compile(r"^\*?\d+(?:[.,]\d+)?$")
_RE_QTD_ANTIGA = re.compile(r"^\*?\d+(?:[.,]\d+)?[-xX][A-Za-z(].*$")
_RE_QTD_CLASSICA = re.compile(r"^[*-]?\d+(?:[.,]\d+)?[Xx-].+$")          # token do formato antigo (qtd-ativo): decide entre o formato antigo e o compacto numa linha sem vírgula+espaço


# TASK-174: o que é poste (tipos, formatos, compacto, faixas) vem da convenção de postes do projeto (`ctx["convencao_postes"]`; sem ela, a de Pernambuco) —
# a lógica mora em services/convencao_postes.py (e static/convencao_postes.js); aqui só os nomes de sempre.
def _compacto_do_poste(nome, conv=None):
    """Nome de poste → notação compacta, ou None (TASK-124): DT11/600 · R12/1000 · o próprio compacto (121000R) quando se resolve. Formatos conforme a convenção do projeto."""
    return cp.compacto_do_poste(nome, conv)


def eh_poste(nome, conv=None) -> bool:
    """O nome (sem parâmetros) é um poste na convenção do projeto (padrão: DT|RC|CV|FV + altura/esforço, abreviação R/D/F ou notação compacta)?"""
    return _compacto_do_poste(nome, conv) is not None


def poste_para_compacto(nome, conv=None):
    """DT11/600 → 11600D; 121000R → 121000R (None se não for poste)."""
    return _compacto_do_poste(nome, conv)


def compacto_para_poste(token, postes=None, conv=None):
    """Notação compacta → poste. Retorna None se o token não é compacto; senão {"ativo", "compacto", "erro"}.

    Para separar altura de esforço prefere o poste que EXISTE na base (``postes`` = conjunto de nomes em maiúsculas); sem base, usa a faixa de altura e de
    dígitos do esforço da convenção (padrão: 7–16 m e 3–4 dígitos sem zero à esquerda). Ambíguo ou impossível → erro."""
    return cp.compacto_para_poste(token, postes, conv)


def _virgulas(texto):
    """Vírgulas fora de parênteses e de colchetes (TASK-108: nome literal): [(posição, 'separador'|'decimal'|'invalida')]."""
    saida, prof, colchete = [], 0, False
    for i, ch in enumerate(texto):
        if colchete:
            colchete = ch != "]"
        elif ch == "[":
            colchete = True
        elif ch == "(":
            prof += 1
        elif ch == ")" and prof > 0:
            prof -= 1
        elif ch == "," and prof == 0:
            prox = texto[i + 1] if i + 1 < len(texto) else ""
            ant = texto[i - 1] if i > 0 else ""
            if prox == "" or prox.isspace():
                saida.append((i, "separador"))
            elif ant.isdigit() and prox.isdigit():
                saida.append((i, "decimal"))
            else:
                saida.append((i, "invalida"))
    return saida


def eh_compacta(texto) -> bool:
    """A linha usa ", " (vírgula + espaço) fora de parênteses → formato compacto."""
    return any(t == "separador" for _, t in _virgulas(str(texto if texto is not None else "")))


_RE_FIOS = re.compile(r"^(.+?)-(\d+)F?([FL])$")


def _fios_no_nome(base, ctx):
    """TASK-300: o Leitor anota a cerca com os fios no fim do nome ("ATR-CERCA-PL-5FF" = 5 fios farpados, "...-4FL" = 4 lisos, "...-5F").
    Se o começo é um ativo (ou apelido) que tem o parâmetro DESCR, devolve (nome oficial, "5F"); senão None."""
    m = _RE_FIOS.match(base)
    if not m:
        return None
    ctx = ctx or {}
    pre = m.group(1)
    oficial = pre if pre in (ctx.get("nomes") or ()) else (ctx.get("apelidos") or {}).get(pre)
    sig = (ctx.get("assinaturas") or {}).get(oficial or "")
    if not oficial or not sig or "DESCR" not in sig.get("nomes", ()):
        return None
    return oficial, f"{int(m.group(2))}{m.group(3)}"


def _com_descr(oficial, descr, params=""):
    """``CERCA_PL`` + 5F → ``CERCA_PL(DESCR=5F)``; com parâmetros já escritos, só acrescenta se o DESCR não está lá."""
    if not params:
        return f"{oficial}(DESCR={descr})"
    dentro = params[1:-1] if params.startswith("(") and params.endswith(")") else params
    if any(x.strip().upper().startswith("DESCR=") for x in dentro.split(",")):
        return oficial + params
    return f"{oficial}(DESCR={descr}" + (f",{dentro})" if dentro.strip() else ")")


def _resolver_nome(nome, ctx):
    """Apelido cadastrado → nome oficial; notação compacta de poste → DT11/600; preserva os parâmetros (…(PARAMS))."""
    nome = str(nome).strip().upper()
    if literal_de(nome) is not None:
        return nome, None                                              # TASK-108: [nome literal] — sem apelido nem notação compacta; vale como está
    i = nome.find("(")
    base, params = (nome[:i], nome[i:]) if i != -1 else (nome, "")
    ctx = ctx or {}
    if base in (ctx.get("nomes") or ()):
        return base + params, None
    if base in (ctx.get("apelidos") or {}):
        return ctx["apelidos"][base] + params, None
    f = _fios_no_nome(base, ctx)
    if f:
        return _com_descr(f[0], f[1], params), None
    c = compacto_para_poste(base, ctx.get("postes"), ctx.get("convencao_postes"))
    if c is not None:
        if c["erro"]:
            return base + params, c["erro"]
        return c["ativo"] + params, None
    return base + params, None


def _qtd(txt):
    t = txt.strip()
    neg = t.startswith("*")
    v = float((t[1:] if neg else t).replace(",", "."))
    return -v if neg else v


def _com_param(ativo, nome, valor, assinaturas, k=0):
    """Acrescenta ``NOME=valor`` ao pedido quando a assinatura tem o parâmetro e o pedido não o informou (``N1`` ou ``N1(A)``).
    ``k`` (TASK-096) = a repetição do parâmetro (0 = o 1º ``cabo``, 1 = o 2º ``cabo``…)."""
    i = ativo.find("(")
    base = ativo[:i] if i != -1 else ativo
    sig = assinaturas.get(base)
    alvo = nome if not k else f"{nome}#{k + 1}"
    if not sig or alvo not in sig["nomes"]:
        return ativo
    if i == -1:
        return f"{ativo}({nome}={valor})"
    if not ativo.endswith(")"):
        return ativo
    itens = [x.strip() for x in ativo[i + 1:-1].split(",") if x.strip()]
    if sum(1 for x in itens if x.upper().startswith(nome + "=")) > k:
        return ativo
    nomes_pedido = [n for n in sig["nomes"] if not n.startswith("OBRA.")]          # TASK-165: a ligação posicional pula os parâmetros de obra
    if not any("=" in x for x in itens) and len(itens) > nomes_pedido.index(alvo):
        return ativo                                                  # pedido posicional que já traz o parâmetro
    return f"{ativo[:-1]},{nome}={valor})"


def _resolve_para_poste(token, ctx) -> bool:
    """O token sozinho é um poste (compacto ou apelido de um poste da base)?"""
    nome, erro = _resolver_nome(token, ctx)
    return erro is None and eh_poste(nome, (ctx or {}).get("convencao_postes")) and not re.match(r"^\*?\d+(?:[.,]\d+)?[-xX]", token)


_RE_QTD_NOME_HIFEN = re.compile(r"(^|\s)([*-]?\d+(?:[.,]\d+)?[-xX])([A-Za-z0-9_./]+(?:-[A-Za-z0-9_./]+)+)")


def proteger_hifens(txt, ctx=None) -> str:
    """TASK-288: no formato antigo o "-" separa quantidade de ativo ("2-N3"). Um nome/apelido CONHECIDO com hífen ("1-ATR-CERCA-TR(8F)", "2-CE-4_SHU")
    é trocado pelo nome oficial antes da separação (com "-" no oficial, vira [nome literal]). Nome desconhecido fica como está (e o aviso continua)."""
    nomes = (ctx or {}).get("nomes") or ()
    apelidos = (ctx or {}).get("apelidos") or {}
    if not nomes and not apelidos:
        return txt

    def troca(m):
        base = m.group(3).upper()
        oficial = base if base in nomes else apelidos.get(base)
        if not oficial:
            f = _fios_no_nome(base, ctx)                                   # TASK-300: "1-ATR-CERCA-PL-5FF"
            if f and "-" not in f[0]:
                return m.group(1) + m.group(2) + _com_descr(f[0], f[1])
            return m.group(0)
        return m.group(1) + m.group(2) + (oficial if "-" not in oficial else f"[{oficial}]")
    return _RE_QTD_NOME_HIFEN.sub(troca, txt)


def _separar(txt, classico, ctx=None):
    """Divide a linha em itens SEM resolver nomes: (formato, [{"ativo" como digitado, "qtd"}], erros). É a primeira metade do interpretar_linha."""
    r = {"formato": "antigo", "erros": []}
    brutos = []
    virgulas = _virgulas(txt)
    ruins = [i for i, t in virgulas if t == "invalida"]
    if ruins:
        r["erros"].append({"cod": "VIRGULA", "msg": f"vírgula sem espaço em '{txt}': use vírgula + espaço para separar itens (decimal só entre dígitos, ex.: 0,5)"})
        r["formato"] = "compacto" if any(t == "separador" for _, t in virgulas) else "antigo"
        return r["formato"], [], r["erros"]
    if not virgulas and len(dividir_tokens(txt)) == 1 and _resolve_para_poste(txt, ctx):
        # TASK-082: poste sozinho na linha ("11300D", como o Leitor de Pernambuco entrega) = 1 poste, sem quantidade
        r["formato"] = "compacto"
        brutos = [{"ativo": txt, "qtd": 1.0}]
    elif any(t == "separador" for _, t in virgulas) or not any(_RE_QTD_CLASSICA.match(p) for p in dividir_tokens(txt)):
        # o ÚNICO delimitador é ", " (vírgula + espaço): um ativo com espaço no nome ("CE3 PR") é UM item. Linha sem vírgula e sem nenhum "qtd-ativo" também é compacta (um item só).
        r["formato"] = "compacto"
        cortes = [i for i, t in virgulas if t == "separador"]
        partes, ini = [], 0
        for c in cortes:
            partes.append(txt[ini:c])
            ini = c + 1
        partes.append(txt[ini:])
        for parte in partes:
            palavras = dividir_tokens(parte.strip())
            if not palavras:
                r["erros"].append({"cod": "FORMATO", "msg": f"item vazio em '{txt}'"})
                continue
            if len(palavras) >= 2 and _RE_QTD.match(palavras[0]):
                qtd, nome = _qtd(palavras[0]), " ".join(palavras[1:])      # "2 CE3 PR" = quantidade 2 de "CE3 PR"
            else:
                qtd, nome = 1.0, " ".join(palavras)                          # "CE3 PR" = 1 de "CE3 PR"
            if _RE_QTD_ANTIGA.match(nome):
                r["erros"].append({"cod": "MISTURA", "msg": f"'{nome}' usa a quantidade do formato antigo (qtd-ativo) numa linha em vírgulas; use 'quantidade ativo'"})
                continue
            brutos.append({"ativo": nome, "qtd": qtd})
    else:
        brutos = [{"ativo": i["ativo"], "qtd": i["qtd"]} for i in classico(proteger_hifens(txt, ctx))]
    return r["formato"], brutos, r["erros"]


def dividir_linha(texto, classico, convencao_postes=None) -> list:
    """TASK-256: [(nome como foi digitado, quantidade)] de uma linha de Demais Ativos, separada como o cálculo separa (relatório do Excel). Erro de formato: []."""
    txt = str(texto if texto is not None else "").strip()
    if not txt:
        return []
    _formato, brutos, erros = _separar(txt, classico, {"convencao_postes": convencao_postes})
    return [] if erros else [(b["ativo"], b["qtd"]) for b in brutos]


def interpretar_linha(texto, operacao, classico, ctx=None) -> dict:
    """Traduz uma linha de Outros. Retorna {"formato": "compacto"|"antigo", "itens": [{"ativo","qtd","operacao"}], "erros": [{"cod","msg"}]}.

    ``classico(texto)`` interpreta o formato ANTIGO como o chamador já fazia (lista de {"ativo","qtd"}); ``ctx`` (opcional) =
    {"apelidos": {...}, "nomes": set, "postes": set, "assinaturas": {...}} vindo da base do projeto (contexto_da_base); opcional
    "parametros_linha": {"CABO": "C"} = parâmetros que o vínculo cabo<->estrutura entrega a ESTA linha (TASK-084)."""
    txt = str(texto if texto is not None else "").strip()
    op = str(operacao if operacao is not None else "").strip().upper()
    r = {"formato": "antigo", "itens": [], "erros": []}
    if not txt:
        return r
    r["formato"], brutos, r["erros"] = _separar(txt, classico, ctx)
    if r["erros"]:
        return r
    # nomes: apelido / notação compacta → nome oficial
    itens = []
    for b in brutos:
        nome, erro = _resolver_nome(b["ativo"], ctx)
        if erro:
            r["erros"].append({"cod": "FORMATO", "msg": erro})
        itens.append({"ativo": nome, "qtd": b["qtd"], "operacao": op})
    if r["erros"]:
        return r
    # parâmetro poste: o poste mais próximo à esquerda
    assinaturas = (ctx or {}).get("assinaturas") or {}
    parametros_linha = (ctx or {}).get("parametros_linha") or {}
    parametros_estrutura = (ctx or {}).get("parametros_estrutura") or {}        # TASK-096: por estrutura da linha (N1 e N4 não se misturam)
    poste_atual = (ctx or {}).get("poste_do_ponto") or None       # TASK-235: o poste de outra linha do mesmo ponto (inclusive fictícia, F); o da própria linha manda
    conv_postes = (ctx or {}).get("convencao_postes")
    for it in itens:
        if eh_poste(it["ativo"], conv_postes):
            poste_atual = poste_para_compacto(it["ativo"], conv_postes)
        else:
            for nome, valor in (parametros_estrutura.get(nome_base(it["ativo"])) or parametros_linha).items():          # TASK-084: parâmetro que a estrutura recebe do vínculo (ex.: CABO=C); TASK-096: lista = um valor por repetição
                for k, v in enumerate(valor if isinstance(valor, list) else [valor]):
                    it["ativo"] = _com_param(it["ativo"], nome, v, assinaturas, k)
            if poste_atual:
                it["ativo"] = _com_param(it["ativo"], "POSTE", poste_atual, assinaturas)
    # operação M/*M: poste ignorado, demais itens I/*I
    if op in ("M", "*M"):
        itens = [dict(i, operacao="I" if op == "M" else "*I") for i in itens if not eh_poste(nome_base(i["ativo"]), conv_postes)]
    r["itens"] = itens
    return r


def texto_equivalente(texto, classico, ctx=None) -> str:
    """Texto no formato antigo (``1-DT11/600 1-N1``), só para CLASSIFICAR a linha (sem regra do M e sem parâmetros)."""
    r = interpretar_linha(texto, "", classico, ctx)
    if r["erros"] or not r["itens"]:
        return str(texto if texto is not None else "")
    return " ".join(f"{_fmt(i['qtd'])}-{re.sub(r'[(].*$', '', i['ativo'])}" for i in r["itens"])


def _fmt(q) -> str:
    return str(int(q)) if float(q).is_integer() else str(q)


_CACHE_CONTEXTO = {}
_trava_contexto = __import__("threading").Lock()


def impressao_da_base(linhas) -> int:
    """TASK-250: impressão digital do CONTEÚDO da base (qualquer linha alterada/incluída/excluída muda o número; ~20 ms em 4 mil linhas)."""
    return hash(tuple(tuple(sorted((k, v if not isinstance(v, (list, dict)) else repr(v)) for k, v in r.items())) for r in linhas or []))


def contexto_da_base(linhas, projeto, convencao_postes=None) -> dict:
    """Contexto da base do projeto para interpretar_linha: apelidos, nomes oficiais, postes e assinaturas dos parâmetros.
    TASK-250: em cache pela impressão digital da base + projeto + convenção de postes (antes ≈0,5 s a cada chamada). O contexto é só lido."""
    import json
    try:
        chave = (impressao_da_base(linhas), str(projeto or "").strip().upper(), json.dumps(convencao_postes, sort_keys=True, default=str))
    except TypeError:
        return _contexto_da_base(linhas, projeto, convencao_postes)
    with _trava_contexto:
        achado = _CACHE_CONTEXTO.get(chave)
    if achado is not None:
        return achado
    ctx = _contexto_da_base(linhas, projeto, convencao_postes)
    with _trava_contexto:
        if len(_CACHE_CONTEXTO) >= 8:
            _CACHE_CONTEXTO.pop(next(iter(_CACHE_CONTEXTO)))
        _CACHE_CONTEXTO[chave] = ctx
    return ctx


def _contexto_da_base(linhas, projeto, convencao_postes=None) -> dict:
    p = str(projeto or "").strip().upper()
    nomes, postes = set(), set()
    for l in linhas or []:
        lp = str(l.get("projeto") or "").strip().upper()
        if lp and p and p not in [x.strip() for x in lp.split("/")]:
            continue
        cel = (l.get("ativo") or "").strip()
        if not cel:
            continue
        a = analisar_celula_base(cel)
        if a["erro"] or not a["base"]:
            continue
        nomes.add(a["base"])
        if eh_poste(a["base"], convencao_postes):
            postes.add(a["base"])
    return {"apelidos": apelidos_do_projeto(linhas, projeto), "nomes": nomes, "postes": postes, "assinaturas": assinaturas_do_projeto(linhas, projeto), "convencao_postes": convencao_postes}


MAX_UNIDADES = 20


def codigos_estruturas(texto, classico, ctx=None) -> list:
    """Nomes de TODOS os itens que não são poste, na ordem da linha (TASK-094: `9400D, N1, N4` → ["N1", "N4"]); vazio se só houver poste.
    TASK-244: quantidade inteira ≥ 2 vira uma unidade por estrutura (`2 FLABIT` → duas); as cópias vão no FIM, depois de todas as da linha,
    para não mudar a posição (e os vínculos) das que já existiam. No máximo MAX_UNIDADES por linha."""
    r = interpretar_linha(texto, "", classico, ctx)
    conv = (ctx or {}).get("convencao_postes")
    itens = [i for i in r["itens"] if not eh_poste(nome_base(i["ativo"]), conv)]
    nomes = [nome_base(i["ativo"]) for i in itens]
    for i in itens:
        try:
            q = float(i.get("qtd") or 1)
        except (TypeError, ValueError):
            q = 1
        if q.is_integer() and q > 1:
            for _ in range(1, int(q)):
                if len(nomes) >= MAX_UNIDADES:
                    break
                nomes.append(nome_base(i["ativo"]))
    return nomes


def codigo_estrutura(texto, classico, ctx=None) -> str:
    """Nome do primeiro item que NÃO é poste (a estrutura da linha, para o vínculo); vazio se não houver."""
    r = interpretar_linha(texto, "", classico, ctx)
    for i in r["itens"]:
        if not eh_poste(nome_base(i["ativo"]), (ctx or {}).get("convencao_postes")):
            return nome_base(i["ativo"])
    return ""
