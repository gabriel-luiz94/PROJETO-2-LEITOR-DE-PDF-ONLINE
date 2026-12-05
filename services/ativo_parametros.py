"""
services/ativo_parametros.py — Ativos com parâmetros por categoria (TASK-079 e TASK-080).

Um ativo da base de orçamento pode ter variantes declaradas no próprio nome:

    N1=N1(cabo=XLPE, poste=DT)    declaração (1ª linha do ativo): nomes, ordem e PADRÕES  ("N1=N1(cabo, poste)" = sem padrão)
    N1(cabo=XLPE)                 grupo: vale para cabo=XLPE e QUALQUER poste
    N1(cabo=COBRE, poste=CC)      grupo: só para essa combinação
    N1                            grupo comum: vale para qualquer variante

TASK-080 — condições nos grupos da base (o pedido e a declaração continuam com valores concretos):

    N1(poste=D%)                  curinga "%": começa com D   (%T termina em T, %CC% contém CC)
    N1(cabo=ALUM|COBRE)           lista: um ou outro
    N1(cabo!=XLPE)                exceto (vale para a lista inteira: cabo!=ALUM|COBRE = nenhum dos dois)
    N1(poste=D%, cabo!=XLPE)      vários parâmetros na mesma célula = E (OU entre parâmetros = dois grupos)

Em Outros/Totalizadora o pedido usa só os valores, na ordem cadastrada: ``3-N1(XLPE,DT)``; ``3-N1`` completa pelo padrão.
Nomes e valores: letras, números, "_" e "." (sem hífen), sem diferença de caixa (guardados em maiúsculas). ``%``, ``|`` e ``!=`` só nos
grupos da base. COMPONENTE em branco nos grupos é preenchido automaticamente (preencher_componentes).

TASK-108 — nome literal entre colchetes: ``[S336,4]`` / ``[CAZ 7,94]`` / ``[A-B]`` é UM ativo simples cujo nome pode ter vírgula, espaço, hífen ou qualquer
caractere (menos parênteses e colchetes); não aceita parâmetros. Vale na célula ATIVO da base (``[S336,4], 11336D`` = nome + apelido) e nos pedidos
(``2-[S336,4]``, ``[S336,A], N1``). O nome oficial é o conteúdo, sem os colchetes (``nome_base``/``sem_colchetes``).

TASK-110 — ativo COMPOSTO: ``N1C:=N1(C) + 2*N2(C)`` na célula ATIVO (linha só de definição, sem CÓDIGO/COMPONENTE) agrupa outros ativos, com ou sem
parâmetros e com quantidade (``qtd*``) por item. Pedir ``3-N1C`` vale como ``3-N1(C)`` e ``6-N2(C)`` (``compostos_do_projeto``; o cálculo expande). Itens podem ser
outros compostos (sem ciclo), nomes ``[literais]`` e ter apelidos na mesma célula (``N1C:=N1(C)+N2(C), N1CC``).

TASK-134 — composto com PARÂMETROS e grupo que CHAMA ativos (nome com parênteses antes do ``:=``):
    CF(cabo, cabo2=S04):=CHAVE_FACA(cabo,cabo2) + TERM(cabo) + TERM(cabo2)     CF não é ativo da base: ``CF(S04,A35P)``/``CF``/``CF(cabo2=A35P,cabo=S04)`` passam os
                                                                                 valores aos itens (no item, o NOME do parâmetro vira o valor); parâmetros abertos
    CHAVE_FACA(cabo=%S04%):=TERM(cabo)                                         CHAVE_FACA já é ativo da base: quando o pedido casa o grupo (mesmas condições dos grupos),
                                                                                 os itens entram no cálculo; no item vale o nome de qualquer parâmetro do ativo
O composto com parâmetros entra nas assinaturas (o vínculo cabo⇄estrutura preenche ``cabo`` nele como num ativo); itens podem ser outros compostos (sem ciclo).

Este arquivo tem a MESMA lógica de static/ativo_parametros.js (paridade testada em tests/test_ativo_parametros.py).
"""
import re

from services.obra_params import NOMES as _NOMES_OBRA
from services.obra_params import nomes_do_projeto as _nomes_obra_do_projeto

# TASK-096: valores aceitam também "/" (cabos como S1/0). O MESMO nome pode se repetir (N4(cabo, cabo) = dois cabos): a repetição k vira CABO#k por dentro e, na tela, de novo CABO.
_RE_ID = re.compile(r"^[A-Z0-9_.]+$")
_RE_VAL = re.compile(r"^[A-Z0-9_./-]+$")                 # TASK-100: "-" também (descrição do cabo: 3XS04-7.97KV)
_RE_ALT_BASE = re.compile(r"^[A-Z0-9_.%/-]+$")
_RE_DECIMAL_TENSAO = re.compile(r"(\d),(\d+)(?=kv)", re.I)


def _decimal_de_tensao(c) -> str:
    """7,97kV = 7.97kV dentro dos parênteses (a vírgula decimal da tensão não separa parâmetros)."""
    return _RE_DECIMAL_TENSAO.sub(r"\1.\2", c)
_RE_REPETIDO = re.compile(r"#\d+$")


def nome_tela(n) -> str:
    return _RE_REPETIDO.sub("", str(n))


_familia = nome_tela


def _nome_repetido(vistos, nome) -> str:
    vistos[nome] = vistos.get(nome, 0) + 1
    return f"{nome}#{vistos[nome]}" if vistos[nome] > 1 else nome


def _norm(txt) -> str:
    return re.sub(r"\s+", "", str(txt if txt is not None else "")).upper()


_RE_LITERAL = re.compile(r"^\[([^\[\]]*)\]$")


def literal_de(texto):
    """"[S336,4]" → "S336,4" (nome literal inteiro entre colchetes); None se o texto não é só um [nome]."""
    m = _RE_LITERAL.match(str(texto if texto is not None else "").strip())
    return m.group(1) if m else None


def sem_colchetes(texto) -> str:
    """Tira os colchetes de nomes literais ("[S336,4]" → "S336,4"; "2-[A B]" → "2-A B"). Texto sem colchetes não muda."""
    return re.sub(r"\[([^\[\]]*)\]", r"\1", str(texto if texto is not None else ""))


def _erro_literal(conteudo):
    if not conteudo.strip():
        return "colchetes vazios: use [nome]"
    if "(" in conteudo or ")" in conteudo:
        return "parênteses não são permitidos dentro de [ ]"
    return None


def _virgulas_de_topo(texto):
    """Posições das vírgulas FORA de parênteses e de colchetes (nome literal [..])."""
    prof, pos, colchete = 0, [], False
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
            pos.append(i)
    return pos


_DECIMAL_COMPOSTO = re.compile(r"[0-9]+\s*\*")


def separar_apelidos(texto):
    """"DT11/300, 11300D" → ("DT11/300", ["11300D"]). A vírgula DENTRO de parênteses continua separando parâmetros."""
    t = str(texto if texto is not None else "")
    cortes = _virgulas_de_topo(t)
    if cortes and ":=" in t:
        composto = _achar_composto(t)
        if composto != -1:
            cortes = [i for i in cortes if not (i > composto and t[i - 1].isascii() and t[i - 1].isdigit()
                                                and _DECIMAL_COMPOSTO.match(t, i + 1))]
    if not cortes:
        return t.strip(), []
    partes, ini = [], 0
    for c in cortes:
        partes.append(t[ini:c])
        ini = c + 1
    partes.append(t[ini:])
    return partes[0].strip(), [p.strip().upper() for p in partes[1:]]


def _achar_composto(texto) -> int:
    """Posição do ":=" (ativo composto) fora de parênteses e colchetes; -1 se não houver."""
    prof, colchete = 0, False
    for i, ch in enumerate(texto):
        if colchete:
            colchete = ch != "]"
        elif ch == "[":
            colchete = True
        elif ch == "(":
            prof += 1
        elif ch == ")" and prof > 0:
            prof -= 1
        elif ch == ":" and prof == 0 and texto[i + 1:i + 2] == "=":
            return i
    return -1


def _partes_mais(texto):
    """Itens separados por "+" fora de parênteses e colchetes."""
    partes, atual, prof, colchete = [], [], 0, False
    for ch in texto:
        if colchete:
            colchete = ch != "]"
        elif ch == "[":
            colchete = True
        elif ch == "(":
            prof += 1
        elif ch == ")" and prof > 0:
            prof -= 1
        elif ch == "+" and prof == 0:
            partes.append("".join(atual))
            atual = []
            continue
        atual.append(ch)
    partes.append("".join(atual))
    return partes


_RE_ITEM_COMPOSTO = re.compile(r"^\s*(\d+(?:[.,]\d+)?)\s*\*\s*(.+)$", re.S)


def analisar_composto(texto, k=None) -> dict:
    """``N1C:=N1(C) + 2*N2(C)`` → {"tipo": "composto", "base": "N1C", "itens": [{"ativo": "N1(C)", "qtd": 1.0}, ...], "erro", ...}.
    Cada item é um ativo de pedido (nome, ``nome(param)`` ou ``[literal]``), com ``qtd*`` opcional (padrão 1).

    TASK-134 — nome com parênteses (``cabecalho``):
      * ``CF(cabo, cabo2=S04):=CHAVE_FACA(cabo,cabo2) + TERM(cabo) + TERM(cabo2)`` — composto com PARÂMETROS (``formais`` = [{nome, padrao}]): o pedido
        ``CF(S04,A35P)`` passa os valores aos itens (no item, o nome do parâmetro vira o valor);
      * ``CHAVE_FACA(cabo=%S04%):=CON_S04`` quando CHAVE_FACA já é um ativo da base — grupo que CHAMA outros ativos (``condicoes`` = como num grupo): quando o
        pedido casa o grupo, entram os itens (e, no item, o nome de qualquer parâmetro do ativo vira o valor pedido).
      Qual dos dois vale depende de o nome já existir como ativo da base (``compostos_parametrizados``); aqui só se lê o cabeçalho (``formais``/``condicoes`` = None quando inválido)."""
    original = str(texto if texto is not None else "").strip()
    k = _achar_composto(original) if k is None else k
    r = {"texto": original, "base": "", "tipo": "composto", "params": [], "erro": None, "apelidos": [], "itens": [], "cabecalho": None, "formais": None, "condicoes": None}
    esq, dir_ = original[:k].strip(), original[k + 2:].strip()
    lit = literal_de(esq)
    cab = None
    if lit is None and "(" in esq:
        i = esq.find("(")
        r["base"] = esq[:i].strip().upper()
        if not esq.endswith(")") or esq.count("(") != 1 or esq.count(")") != 1:
            r["erro"] = "parênteses mal formados no nome do composto"
            return r
        cab = _decimal_de_tensao(esq[i + 1:-1])
        esq = esq[:i].strip()
        if not cab.strip():
            r["erro"] = "parênteses vazios no nome do composto"
            return r
    if lit is not None:
        r["base"], erro = lit.strip().upper(), _erro_literal(lit)
    else:
        r["base"], erro = esq.upper(), (None if _RE_APELIDO.match(esq.upper()) else f"nome '{esq}' inválido (use letras, números, _, ., - e /; ou [nome])")
    if erro:
        r["erro"] = erro
        return r
    if cab is not None:
        r["cabecalho"] = _norm(cab)
        dec = analisar_declaracao(f"{r['base']}={r['base']}({cab})")
        gru = analisar_ativo(f"{r['base']}({cab})", True)
        if not dec["erro"]:
            concreto = lambda p: p["valor"] is None or (p["op"] == "=" and len(p["alts"]) == 1 and "%" not in p["alts"][0])
            r["formais"] = [{"nome": p["nome"], "padrao": p["valor"]} for p in dec["params"]] if all(concreto(p) for p in dec["params"]) else None
        if not gru["erro"] and all(p["nome"] is not None for p in gru["params"]):
            r["condicoes"] = gru["params"]
        if r["formais"] is None and r["condicoes"] is None:
            r["erro"] = f"parâmetros do nome '{esq}({cab.strip()})' inválidos: {dec['erro'] or gru['erro'] or 'use nome ou nome=valor (composto com parâmetros) ou nome=condição (grupo de um ativo)'}"
            return r
    if not dir_:
        r["erro"] = f"composto {r['base']} sem itens: {r['base']}:=N1(C) + 2*N2(C)"
        return r
    for parte in _partes_mais(dir_):
        m = _RE_ITEM_COMPOSTO.match(parte)
        qtd, ativo = (float(m.group(1).replace(",", ".")), m.group(2).strip()) if m else (1.0, parte.strip())
        if not ativo:
            r["erro"] = "item vazio (+ sobrando)"
            return r
        if qtd <= 0:
            r["erro"] = f"quantidade '{m.group(1)}' do item '{ativo}' precisa ser maior que zero"
            return r
        a = analisar_ativo(ativo, False)
        if a["erro"]:
            r["erro"] = f"item '{ativo}': {a['erro']}"
            return r
        if a["tipo"] == "declaracao":
            r["erro"] = f"item '{ativo}': declaração não pode ser item de composto"
            return r
        r["itens"].append({"ativo": ativo.upper(), "qtd": qtd})
    return r


def nome_base(texto) -> str:
    """"N1(XLPE,DT)" / "N1=N1(cabo=XLPE)" / "N1C:=N1(C)+N2(C)" / "DT11/300, 11300D" / "N1" → nome oficial em maiúsculas, sem parâmetros nem apelidos."""
    t, _ = separar_apelidos(texto)
    k = _achar_composto(t)
    if k != -1:
        t = t[:k].strip()                                           # TASK-110: composto
    lit = literal_de(t)
    if lit is not None:
        return lit.strip().upper()                                  # TASK-108: [nome literal]
    i = t.find("(")
    e = t.find("=")
    if e != -1 and (i == -1 or e < i):
        t = t[:e]
    elif i != -1:
        t = t[:i]
    return t.strip().upper()


def casar_padrao(padrao, valor) -> bool:
    """Valor casa o padrão (igualdade, ou com "%" = qualquer sequência, inclusive vazia)? Sem diferença de caixa."""
    padrao, valor = str(padrao).upper(), str(valor).upper()
    if "%" not in padrao:
        return padrao == valor
    return re.fullmatch(".*".join(re.escape(p) for p in padrao.split("%")), valor, re.S) is not None


def restricao_vale(restricao, valor) -> bool:
    """restricao = {"op": "="|"!=", "alts": [...]} ; texto simples = igualdade."""
    if isinstance(restricao, str):
        restricao = {"op": "=", "alts": [restricao]}
    acertou = any(casar_padrao(a, valor) for a in restricao["alts"])
    return acertou if restricao["op"] == "=" else not acertou


def _item(item, modo):
    """Interpreta UM item de parâmetro já sem espaços/em maiúsculas. modo: "pedido" | "grupo" | "declaracao".
    Retorna ({"nome", "op", "valor", "alts"}, erro|None)."""
    op = "="
    if "!=" in item:
        nome, _, valor = item.partition("!=")
        op = "!="
    elif "=" in item:
        nome, _, valor = item.partition("=")
    elif modo == "declaracao":
        nome, valor = item, None
    else:
        nome, valor = None, item
    p = {"nome": nome, "op": op, "valor": valor, "alts": []}
    # TASK-102: a linha de DECLARAÇÃO também pode trazer condições (N1=N1(poste=%D, tipocabo=A)): ela vale como declaração E como o 1º grupo
    com_condicao = modo in ("grupo", "declaracao")
    if not com_condicao and (op == "!=" or (valor and ("|" in valor or "%" in valor))):
        return p, f"'{item}': %, | e != só valem nos grupos da base"
    if nome is not None and not _RE_ID.match(nome):
        return p, f"'{nome}' inválido (use letras, números, _ e .)"
    if valor is None:
        return p, None
    alts = valor.split("|") if com_condicao else [valor]
    regex = _RE_ALT_BASE if com_condicao else _RE_VAL
    for a in alts:
        if not regex.match(a):
            return p, f"'{a}' inválido (use letras, números, _ e .{' ; no grupo da base também % e |' if com_condicao else ''})"
    p["alts"] = alts
    return p, None


def analisar_ativo(texto, modo_base=False) -> dict:
    """Interpreta o texto de um ativo (pedido, ou célula da base com modo_base=True).

    Retorna {"texto", "base", "tipo": "simples"|"grupo"|"declaracao", "params": [{"nome", "op", "valor", "alts"}], "erro": str|None}.
    "simples" = sem parênteses; "grupo" = com parênteses; "declaracao" = ``N1=N1(...)``. Um item sem "=" é posicional
    (nome None). No pedido só valem valores concretos; operadores (%, |, !=) só nos grupos da base."""
    original = str(texto if texto is not None else "").strip()
    r = {"texto": original, "base": "", "tipo": "simples", "params": [], "erro": None, "apelidos": []}
    if not original:
        r["erro"] = "ativo vazio"
        return r
    if "[" in original or "]" in original:                             # TASK-108: nome literal [S336,4] (sem parâmetros)
        lit = literal_de(original)
        if lit is None:
            r["base"] = original.upper()
            r["erro"] = "colchetes mal formados: use só [nome], sem parâmetros nem texto fora dos colchetes"
        else:
            r["base"] = lit.strip().upper()
            r["erro"] = _erro_literal(lit)
        return r
    i = original.find("(")
    e = original.find("=")
    if e != -1 and (i == -1 or e < i):
        esq, dir_ = original[:e].strip().upper(), original[e + 1:].strip()
        sub = analisar_ativo(dir_, False)
        r.update(base=esq, tipo="declaracao", params=sub["params"])
        if sub["erro"]:
            r["erro"] = sub["erro"]
        elif sub["tipo"] != "grupo":
            r["erro"] = "declaração precisa ter parâmetros: N1=N1(cabo=XLPE, poste=DT)"
        elif sub["base"] != esq:
            r["erro"] = f"declaração com nomes diferentes ({esq} = {sub['base']})"
        return r
    if i == -1:
        r["base"] = original.upper()
        return r
    r["base"] = original[:i].strip().upper()
    r["tipo"] = "grupo"
    if not original.endswith(")") or original.count("(") != 1 or original.count(")") != 1:
        r["erro"] = "parênteses mal formados"
        return r
    corpo = _decimal_de_tensao(original[i + 1:-1])
    if not corpo.strip():
        r["erro"] = "parênteses vazios"
        return r
    vistos = {}
    for item in corpo.split(","):
        item = _norm(item)
        if not item:
            r["erro"] = "parâmetro vazio"
            return r
        p, erro = _item(item, "grupo" if modo_base else "pedido")
        if erro:
            r["erro"] = erro
            return r
        if p["nome"] == "":
            r["erro"] = "nome do parâmetro vazio"
            return r
        if p["nome"] is not None and p["valor"] == "":
            r["erro"] = f"parâmetro {p['nome']} sem valor"
            return r
        if p["nome"] is not None:
            p["nome"] = _nome_repetido(vistos, p["nome"])
        r["params"].append(p)
    return r


def analisar_declaracao(texto) -> dict:
    """Como analisar_ativo, mas aceita itens só com o nome na parte direita ("N1=N1(cabo, poste)"). Padrões só concretos."""
    original = str(texto if texto is not None else "").strip()
    e = original.find("=")
    i = original.find("(")
    if e == -1 or (i != -1 and e > i):
        return analisar_ativo(original, True)
    esq, dir_ = original[:e].strip().upper(), original[e + 1:].strip()
    r = {"texto": original, "base": esq, "tipo": "declaracao", "params": [], "erro": None, "apelidos": []}
    j = dir_.find("(")
    if j == -1 or not dir_.endswith(")") or dir_.count("(") != 1 or dir_.count(")") != 1:
        r["erro"] = "declaração precisa ter parâmetros: N1=N1(cabo=XLPE, poste=DT)"
        return r
    if dir_[:j].strip().upper() != esq:
        r["erro"] = f"declaração com nomes diferentes ({esq} = {dir_[:j].strip().upper()})"
        return r
    corpo = _decimal_de_tensao(dir_[j + 1:-1])
    if not corpo.strip():
        r["erro"] = "parênteses vazios"
        return r
    vistos = {}
    for item in corpo.split(","):
        item = _norm(item)
        if not item:
            r["erro"] = "parâmetro vazio"
            return r
        p, erro = _item(item, "declaracao")
        if erro:
            r["erro"] = erro
            return r
        p["nome"] = _nome_repetido(vistos, p["nome"])
        r["params"].append(p)
    r["condicionada"] = any(p["op"] == "!=" or len(p["alts"]) > 1 or any("%" in a for a in p["alts"]) for p in r["params"])
    return r


_RE_APELIDO = re.compile(r"^[A-Z0-9_./-]+$")      # TASK-102: "-" também (B1-MT)


def analisar_celula_base(texto) -> dict:
    """Interpreta a célula ATIVO da base (declaração com nomes, grupos com operadores e, TASK-081, apelidos: ``DT11/300, 11300D``).
    O primeiro nome é o oficial; os demais são apelidos e só valem em ativo SEM parâmetros na célula."""
    t = str(texto if texto is not None else "")
    principal, apelidos = separar_apelidos(t)
    e = principal.find("=")
    i = principal.find("(")
    k = _achar_composto(principal)
    if k != -1:
        a = analisar_composto(principal, k)                            # TASK-110: N1C:=N1(C) + 2*N2(C)
    elif "[" in principal or "]" in principal:
        a = analisar_ativo(principal, True)
    else:
        a = analisar_declaracao(principal) if (e != -1 and (i == -1 or e < i)) else analisar_ativo(principal, True)
    if apelidos:
        a["texto"] = t.strip()
        for ap in apelidos:
            if not ap:
                a["erro"] = a["erro"] or "apelido vazio"
            elif not _RE_APELIDO.match(ap):
                a["erro"] = a["erro"] or f"apelido '{ap}' inválido (use letras, números, _, ., - e /)"
        a["apelidos"] = [x for x in apelidos if x]
    return a


def restricoes_do_grupo(analise) -> dict:
    """{NOME: {"op", "alts"}} dos parâmetros nomeados de um grupo (declaração/simples → {})."""
    if analise["tipo"] != "grupo" and not (analise["tipo"] == "declaracao" and analise.get("condicionada")):
        return {}                                                     # declaração condicionada = também um grupo
    return {p["nome"]: {"op": p["op"], "alts": list(p["alts"])} for p in analise["params"] if p["nome"] and (analise["tipo"] == "grupo" or p["valor"] is not None)}


def montar_assinaturas(celulas) -> dict:
    """A partir das células ATIVO da base (na ordem da tabela, de UM escopo de projeto) devolve, por nome-base,
    {"nomes", "padroes", "valores" (exatos), "mascaras" (padrões com %), "fechados" (parâmetros que só aceitam o cadastrado), "declarada"}.
    Só entram ativos com parâmetros."""
    saida = {}
    analises = [analisar_celula_base(cel) for cel in celulas]
    declaradas = {a["base"] for a in analises if not a["erro"] and a["tipo"] != "composto" and a["base"]}
    analises = [a for a in analises if a["tipo"] != "composto"] + [a for a in analises if a["tipo"] == "composto"]          # TASK-134: os compostos por último (a declaração do ativo vem antes)
    for a in analises:
        if a["erro"]:
            continue
        params, tipo = a["params"], a["tipo"]
        if tipo == "composto":                                                    # TASK-134: composto com nome parametrizado
            if a.get("cabecalho") is None:
                continue
            if a["base"] in declaradas:                                           # CHAVE_FACA(cabo=%S04%):=CON_S04 — grupo do ativo: as condições valem como as de um grupo
                if not a["condicoes"]:
                    continue
                dono = saida.get(a["base"])
                params, tipo = [q for q in a["condicoes"] if dono and q["nome"] in dono["nomes"]], "grupo"          # só parâmetros já declarados (o desconhecido a validação aponta)
            else:                                                                 # CF(cabo, cabo2=S04):=… — os parâmetros do composto (abertos: aceitam qualquer valor)
                if not a["formais"]:
                    continue
                sc = saida.setdefault(a["base"], {"nomes": [], "padroes": {}, "valores": {}, "mascaras": {}, "fechados": [], "declarada": False})
                if sc["declarada"]:
                    continue
                sc["declarada"], sc["composto"] = True, True
                sc["nomes"] = [f["nome"] for f in a["formais"]]
                for f in a["formais"]:
                    if f["padrao"] is not None:
                        sc["padroes"][f["nome"]] = f["padrao"]
                        sc["valores"][f["nome"]] = [f["padrao"]]
                continue
        if not params:
            continue
        s = saida.setdefault(a["base"], {"nomes": [], "padroes": {}, "valores": {}, "mascaras": {}, "fechados": [], "declarada": False})
        if tipo == "declaracao":
            if s["declarada"]:
                continue                                   # 2ª declaração: ignorada aqui (a importação a recusa)
            s["declarada"] = True
            nomes = [p["nome"] for p in params]
            s["nomes"] = nomes + [n for n in s["nomes"] if n not in nomes]
            for p in params:
                if p["valor"] is None:
                    continue
                if p["op"] == "=" and len(p["alts"]) == 1 and "%" not in p["alts"][0]:         # valor concreto: PADRÃO + valor cadastrado
                    s["padroes"][p["nome"]] = p["valor"]
                    lista = s["valores"].setdefault(p["nome"], [])
                    if p["valor"] not in lista:
                        lista.append(p["valor"])
                    if p["nome"] not in s["fechados"]:
                        s["fechados"].append(p["nome"])
                else:                                                                           # condição (%, |, !=): como num grupo, sem padrão
                    for alt in p["alts"]:
                        destino = s["mascaras"] if "%" in alt else s["valores"]
                        lista = destino.setdefault(p["nome"], [])
                        if alt not in lista:
                            lista.append(alt)
                    if p["op"] == "=" and p["nome"] not in s["fechados"]:
                        s["fechados"].append(p["nome"])
        else:
            for p in params:
                if p["nome"] is None:
                    continue
                if p["nome"] not in s["nomes"]:
                    s["nomes"].append(p["nome"])
                for alt in p["alts"]:
                    destino = s["mascaras"] if "%" in alt else s["valores"]
                    lista = destino.setdefault(p["nome"], [])
                    if alt not in lista:
                        lista.append(alt)
                if p["op"] == "=" and p["nome"] not in s["fechados"]:
                    s["fechados"].append(p["nome"])
    return saida


def _eh_obra(nome) -> bool:
    """TASK-165: parâmetro de obra (OBRA.*) — preenchido pelo programa, nunca pelo pedido."""
    return str(nome or "").upper().startswith("OBRA.")


def resolver_pedido(texto, assinaturas, obra=None) -> dict:
    """Normaliza um pedido ("N1", "N1(ALUM)", "N1(poste=CC,cabo=COBRE)").

    Retorna {"base", "texto" (forma normalizada), "params" {NOME: VALOR} (informados + padrões), "faltando" [nomes],
    "erros" [msgs], "com_assinatura" bool}. Completo → "N1(XLPE,DT)"; incompleto → "N1(CABO=ALUM)" (só os informados, com nome).
    O valor precisa ser igual a um valor cadastrado ou casar um padrão (%) do parâmetro; parâmetro só com "!=" aceita qualquer valor.
    TASK-165: ``obra`` = {"OBRA.X": valor} (services/obra_params.montar). Parâmetros OBRA.* não são do pedido: ordem pedido → obra → padrão da declaração; ``obra=None``
    (chamador sem obra) usa o padrão sem aviso; com ``obra`` ({} inclusive) o valor ausente usa o padrão e entra em r["avisos"]. r["obra"] = {nome: {"valor","origem"}}."""
    a = analisar_ativo(texto)
    r = {"base": a["base"], "texto": a["base"], "params": {}, "faltando": [], "erros": [], "com_assinatura": False, "avisos": [], "obra": {}}
    if a["erro"]:
        r["erros"].append(a["erro"])
        r["texto"] = a["texto"].upper()
        return r
    if a["tipo"] == "declaracao":
        r["erros"].append("declaração não pode ser usada como pedido")
        return r
    sig = (assinaturas or {}).get(a["base"])
    if sig is None:
        if a["params"]:
            r["erros"].append(f"{a['base']} não tem variantes cadastradas")
            r["texto"] = a["texto"].upper().replace(" ", "")
        return r
    r["com_assinatura"] = True
    nomes = sig["nomes"]
    nomes_obra = [n for n in nomes if _eh_obra(n)]
    nomes_pedido = [n for n in nomes if not _eh_obra(n)]       # a ligação posicional e a mensagem de "parâmetros demais" só enxergam estes
    livres = list(sig.get("livres") or [])                   # TASK-113: parâmetros que só existem na fórmula do fator
    dados, dados_livres = {}, {}
    pos = 0
    for p in a["params"]:
        if _eh_obra(p["nome"]):
            r["erros"].append(f"{p['nome']} vem do cabeçalho da obra; não informe no pedido")
            continue
        if p["nome"] is None:
            while pos < len(nomes) and (nomes[pos] in dados or _eh_obra(nomes[pos])):
                pos += 1
            if pos >= len(nomes):
                if livres and not nomes:
                    r["erros"].append(f"os parâmetros de {a['base']} precisam do nome: {a['base']}({livres[0].lower()}=valor)")
                else:
                    r["erros"].append(f"parâmetros demais para {a['base']} (esperado: {', '.join(nome_tela(n) for n in nomes_pedido)})")
                continue
            dados[nomes[pos]] = p["valor"]
            pos += 1
        else:
            if p["nome"] in livres and p["nome"] not in nomes:
                if p["nome"] in dados_livres:
                    r["erros"].append(f"parâmetro {p['nome']} repetido")
                else:
                    dados_livres[p["nome"]] = p["valor"]
            elif p["nome"] not in nomes and nome_tela(p["nome"]) in livres:
                r["erros"].append(f"parâmetro {nome_tela(p['nome'])} repetido")
            elif p["nome"] not in nomes:
                r["erros"].append(f"parâmetro {nome_tela(p['nome'])} desconhecido em {a['base']} (existem: {', '.join(nome_tela(n) for n in nomes + livres)})")
            elif p["nome"] in dados:
                r["erros"].append(f"parâmetro {p['nome']} repetido")
            else:
                dados[p["nome"]] = p["valor"]
    origem_obra = {}
    for n in nomes_obra:                                                       # TASK-165: obra → padrão da declaração (+ aviso quando a obra não tem o dado)
        if obra and obra.get(n):
            dados[n], origem_obra[n] = obra[n], "obra"
        elif n in sig["padroes"]:
            dados[n], origem_obra[n] = sig["padroes"][n], "padrao"
            if obra is not None:
                r["avisos"].append(f"{n} não informado na obra; usando {sig['padroes'][n]}")
    for n in nomes:
        if n not in dados and n in sig["padroes"]:
            dados[n] = sig["padroes"][n]
    for n in nomes:
        if n in dados:
            if n in sig["fechados"]:
                irmaos = [x for x in nomes if _familia(x) == _familia(n)]          # parâmetro repetido: vale o que qualquer irmão aceita (a ordem não importa)
                exatos = [v for x in irmaos for v in sig["valores"].get(x, [])] if len(irmaos) > 1 else sig["valores"].get(n, [])
                mascaras = [v for x in irmaos for v in sig["mascaras"].get(x, [])] if len(irmaos) > 1 else sig["mascaras"].get(n, [])
                if dados[n] not in exatos and not any(casar_padrao(m, dados[n]) for m in mascaras):
                    de = " (da obra)" if origem_obra.get(n) == "obra" else ""
                    r["erros"].append(f"{nome_tela(n)}={dados[n]}{de} não cadastrado em {a['base']} (existem: {', '.join(exatos + mascaras)})")
        else:
            r["faltando"].append(n)
    r["params"] = {**{n: dados[n] for n in nomes if n in dados}, **dados_livres}
    r["obra"] = {n: {"valor": dados[n], "origem": origem_obra[n]} for n in nomes_obra if n in dados and n in origem_obra}
    extras = [f"{n}={v}" for n, v in dados_livres.items()]
    pdados = {n: v for n, v in dados.items() if not _eh_obra(n)}                # o texto normalizado só leva o que o pedido liga (OBRA.* não entra: reentrar no resolver o pularia)
    if not nomes_pedido:
        r["texto"] = f"{a['base']}({','.join(extras)})" if extras else a["base"]
    elif not [f for f in r["faltando"] if not _eh_obra(f)]:
        r["texto"] = f"{a['base']}({','.join([pdados[n] for n in nomes_pedido] + extras)})"
    elif pdados or extras:
        r["texto"] = f"{a['base']}({','.join([nome_tela(n) + '=' + pdados[n] for n in nomes_pedido if n in pdados] + extras)})"
    return r


def linha_vale(params_linha, params_pedido) -> bool:
    """O grupo da base vale para o pedido? Grupo comum ({}) sempre; cada parâmetro do grupo precisa existir no pedido e satisfazer a
    restrição (texto simples = igualdade; {"op","alts"} = lista/curinga/exceto)."""
    fam = {}
    for nome in (params_linha or {}):
        fam.setdefault(_familia(nome), []).append(nome)
    for f, nomes in fam.items():
        restr = [params_linha[n] for n in nomes]
        valores = [v for n, v in (params_pedido or {}).items() if _familia(n) == f]
        if len(valores) < len(restr):
            return False
        # a ordem não importa: cada restrição do grupo precisa de um valor DIFERENTE do pedido (ex.: cabo=%A%, cabo=%C% x cabo=C16, cabo=A35P)
        usados = set()

        def cabe(i):
            if i == len(restr):
                return True
            for j, v in enumerate(valores):
                if j in usados or not restricao_vale(restr[i], v):
                    continue
                usados.add(j)
                if cabe(i + 1):
                    return True
                usados.discard(j)
            return False
        if not cabe(0):
            return False
    return True


def dividir_tokens(texto) -> list:
    """Divide o texto de uma linha de Outros por espaços, sem quebrar o que está entre parênteses ("2-N1(XLPE, DT)" é um token só) nem entre colchetes ("2-[CAZ 7,94]")."""
    saida, atual, prof, colchete = [], [], 0, False
    for ch in str(texto if texto is not None else ""):
        if colchete:
            colchete = ch != "]"
        elif ch == "[":
            colchete = True
        elif ch == "(":
            prof += 1
        elif ch == ")" and prof > 0:
            prof -= 1
        if ch.isspace() and prof == 0 and not colchete:
            if atual:
                saida.append("".join(atual))
                atual = []
        else:
            atual.append(ch)
    if atual:
        saida.append("".join(atual))
    return saida


def assinaturas_do_projeto(linhas, projeto) -> dict:
    """Assinaturas das linhas da base válidas para o projeto (genéricas + as do projeto), na ordem da tabela (espelha o JS)."""
    p = str(projeto or "").strip().upper()
    validas = []
    for l in linhas or []:
        lp = str(l.get("projeto") or "").strip().upper()
        if not lp or not p or p in [x.strip() for x in lp.split("/")]:
            validas.append(l)
    return assinaturas_das_linhas(validas)


def assinaturas_das_linhas(validas) -> dict:
    """TASK-113: assinaturas das células ATIVO (``montar_assinaturas``) + os parâmetros LIVRES: nomes usados só na fórmula do FATOR (``=NUM(fios)``) que o
    ativo não declara. Eles entram em ``sig["livres"]`` (lista, só quando existem) e o pedido os informa por nome: ``3-CERCA(fios=8F)``."""
    saida = montar_assinaturas([l.get("ativo") or "" for l in validas])
    por_ativo = {}
    for (_, base), nomes in _formula_por_ativo(validas).items():
        por_ativo.setdefault(base, set()).update(nomes)
    for base, usados in por_ativo.items():
        sig = saida.get(base)
        declarados = {nome_tela(n) for n in (sig or {}).get("nomes", [])}
        novos = sorted(usados - declarados)
        if novos:
            sig = saida.setdefault(base, {"nomes": [], "padroes": {}, "valores": {}, "mascaras": {}, "fechados": [], "declarada": False})
            livres = sig.setdefault("livres", [])
            livres.extend(n for n in novos if n not in livres)
        # parâmetro usado numa fórmula de FATOR do ativo (ex.: tipo="PR"): os valores vêm da fórmula, então ele aceita QUALQUER valor. Grupos e padrão
        # continuam valendo como condição (o que não casa grupo recebe só as linhas comuns), mas o valor não cadastrado deixa de ser erro (TASK-115).
        for n in list((sig or {}).get("nomes", [])):
            if nome_tela(n) in usados and n in sig["fechados"]:
                sig["fechados"].remove(n)
    return saida


def _formula_por_ativo(linhas) -> dict:
    """{(escopo, nome-base): {NOMES usados nas fórmulas de FATOR das linhas do ativo}} (TASK-113)."""
    from services.fator_formula import FormulaErro, identificadores
    saida = {}
    for l in linhas or []:
        if not ((l.get("formula_i") or "").strip() or (l.get("formula_r") or "").strip()):
            continue
        cel = (l.get("ativo") or "").strip()
        a = analisar_celula_base(cel) if cel else None
        if a is None or a["erro"] or a["tipo"] == "composto" or not a["base"]:
            continue
        for campo in ("formula_i", "formula_r"):
            f = (l.get(campo) or "").strip()
            if f:
                try:
                    saida.setdefault((_escopo(l), a["base"]), set()).update(identificadores(f))
                except FormulaErro:
                    pass
    return saida


def apelidos_do_projeto(linhas, projeto) -> dict:
    """{APELIDO: NOME_OFICIAL} das linhas da base válidas para o projeto (genéricas + as do projeto)."""
    p = str(projeto or "").strip().upper()
    saida = {}
    for l in linhas or []:
        lp = str(l.get("projeto") or "").strip().upper()
        if lp and p and p not in [x.strip() for x in lp.split("/")]:
            continue
        cel = l.get("ativo") or ""
        if "," not in cel:
            continue
        a = analisar_celula_base(cel)
        if not a["erro"]:
            for ap in a["apelidos"]:
                saida.setdefault(ap, a["base"])
    return saida


_RE_SOBREPOSICAO = re.compile(r"^Código (\S+) aparece nos grupos (\S+) \(linha \d+\) e (\S+) \(linha \d+\), que podem valer juntos: a quantidade soma duas vezes\.$")


def _ativo_do_grupo(rotulo) -> str:
    """O ativo de um rótulo de grupo/componente citado no aviso: ``RL(CABO=%A35P%)`` → RL; componente manual ``RL.0`` → RL."""
    return rotulo.split("(")[0] if "(" in rotulo else rotulo.rsplit(".", 1)[0]


def agrupar_avisos(avisos, limite=5) -> tuple:
    """TASK-172 (só apresentação): ativo com mais de `limite` avisos de sobreposição ("Código X aparece nos grupos A e B, que podem valer juntos") vira UM aviso resumo.
    → (avisos para mostrar, {aviso resumo: [avisos individuais]}). O texto de cada aviso individual não muda e `validar_base` continua devolvendo a lista completa."""
    por_ativo = {}
    for a in avisos or []:
        m = _RE_SOBREPOSICAO.match(a)
        if m:
            por_ativo.setdefault(_ativo_do_grupo(m.group(2)), []).append((a, m.group(1), m.group(2), m.group(3)))
    grandes = {b: l for b, l in por_ativo.items() if len(l) > limite}
    saida, detalhe, vistos = [], {}, set()
    for a in avisos or []:
        m = _RE_SOBREPOSICAO.match(a)
        base = _ativo_do_grupo(m.group(2)) if m else None
        if base in grandes:
            if base not in vistos:
                vistos.add(base)
                lista = grandes[base]
                _, cod, g1, g2 = lista[0]
                resumo = (f"{base}: {len(lista)} códigos aparecem em grupos que podem valer juntos (ex.: {cod} em {g1} e {g2}). "
                          "Se a soma é de propósito (um por lado), ignore.")
                saida.append(resumo)
                detalhe[resumo] = [x[0] for x in lista]
        else:
            saida.append(a)
    return saida, detalhe


# TASK-179: cada tipo de erro/aviso da validação da base tem um código curto (B-012) que aponta para a seção do guia (docs/base_guia.md). O texto da mensagem não muda;
# o código vai no fim, só na apresentação (`com_codigo`).
_CODIGOS_ACHADOS = (
    (re.compile(r"na base os parâmetros levam nome"), "B-002"),
    (re.compile(r"não é parâmetro de obra"), "B-003"),
    (re.compile(r"apelido '.*' já (é o nome de outro ativo|pertence ao ativo)"), "B-004"),
    (re.compile(r"tem mais de uma declaração"), "B-005"),
    (re.compile(r"declaração de .* precisa ser a primeira linha"), "B-006"),
    (re.compile(r"parâmetro .* não está na declaração de"), "B-007"),
    (re.compile(r"padrão .* não tem nenhum grupo cadastrado"), "B-008"),
    (re.compile(r"COMPONENTE .* é usado por grupos diferentes"), "B-009"),
    (re.compile(r"podem valer juntos"), "B-010"),
    (re.compile(r"(FATOR (I|R)|fórmula|usa o parâmetro '.*', que o ativo)"), "B-011"),
    (re.compile(r"(ativo composto|composto '|Composto '|grupo '.*': na base os parâmetros|não é um ativo da base: o composto)"), "B-012"),
    (re.compile(r"é um equipamento .* nas linhas gerais"), "B-013"),
    (re.compile(r"^Linha \d+: ativo '.*':"), "B-001"),
)


def codigo_do_achado(msg):
    """"B-0xx" do erro/aviso (ou None)."""
    for rx, cod in _CODIGOS_ACHADOS:
        if rx.search(str(msg)):
            return cod
    return None


def com_codigo(msg) -> str:
    """A mensagem com o código no fim ("… [B-005 · docs/base_guia.md]"); sem código conhecido, a própria mensagem."""
    cod = codigo_do_achado(msg)
    return f"{msg} [{cod} · docs/base_guia.md]" if cod and f"[{cod}" not in str(msg) else str(msg)


def resumo_erros(erros, limite=8) -> str:
    """Junta as primeiras mensagens de erro para uma resposta HTTP (as demais viram "… e mais N")."""
    msg = " | ".join(com_codigo(e) for e in erros[:limite])
    return msg + (f" | … e mais {len(erros) - limite}" if len(erros) > limite else "")


# ═══════════════════════════════════════════════════════════════════════════
# Importação: preenchimento do COMPONENTE e validação do cadastro (só no servidor)
# ═══════════════════════════════════════════════════════════════════════════
def _escopo(linha) -> str:
    return (linha.get("projeto") or "").strip().upper()


def _comp(linha) -> str:
    return (linha.get("componente") or "").strip().upper()


def _nome_do_grupo(a) -> str:
    """Nome do COMPONENTE gerado: N1 (grupo comum) ou N1.CABO=XLPE / N1.CABO!=XLPE,POSTE=D% (na ordem em que foi escrito)."""
    if a["tipo"] != "grupo" and not (a["tipo"] == "declaracao" and a.get("condicionada")):
        return a["base"]
    return a["base"] + "." + ",".join(f"{p['nome']}{p['op']}{p['valor']}" for p in a["params"] if p["nome"])


def preencher_componentes(linhas):
    """TASK-080: preenche o COMPONENTE em branco dos ativos COM parâmetros. Devolve (linhas_novas, quantidade_preenchida).

    O início de um grupo é a linha com ATIVO (declaração com código, grupo ``N1(cabo=XLPE)`` ou o ``N1`` comum de um ativo
    parametrizado); as linhas seguintes sem ATIVO e sem COMPONENTE herdam o componente do grupo até a próxima linha com ATIVO.
    Componente já digitado nunca muda. Ativos sem parâmetros não são tocados."""
    novas = [dict(l) for l in linhas]
    analises = {}
    parametrizados = set()
    for i, l in enumerate(novas):
        cel = (l.get("ativo") or "").strip()
        if cel:
            a = analisar_celula_base(cel)
            analises[i] = a
            if not a["erro"] and a["tipo"] not in ("simples", "composto"):
                parametrizados.add((_escopo(l), a["base"]))
    atual, n = {}, 0
    for i, l in enumerate(novas):
        esc = _escopo(l)
        a = analises.get(i)
        codigo = (l.get("codigo") or "").strip()
        if a is not None:
            if a["erro"] or a["tipo"] == "composto" or (esc, a["base"]) not in parametrizados or (a["tipo"] == "declaracao" and not codigo and not _comp(l)):          # TASK-134: o composto (inclusive o grupo que chama ativos) não ganha COMPONENTE
                atual[esc] = None
                continue
            if not _comp(l) and (codigo or a["tipo"] != "declaracao"):
                l["componente"] = _nome_do_grupo(a)
                n += 1
            atual[esc] = (l.get("componente") or "").strip() or None
        elif atual.get(esc) and not _comp(l) and codigo:
            l["componente"] = atual[esc]
            n += 1
    return novas, n


def _eh_contem(p) -> bool:
    """Padrão "contém": ``%texto%`` (um % só no começo e um só no fim)."""
    return len(p) > 2 and p.startswith("%") and p.endswith("%") and p.count("%") == 2


def _alts_coincidem(a, b) -> bool:
    """Conservador: dois padrões podem casar o mesmo valor?"""
    if "%" not in a and "%" not in b:
        return a.upper() == b.upper()
    if "%" not in a:
        return casar_padrao(b, a)
    if "%" not in b:
        return casar_padrao(a, b)
    # dois padrões: só podem coincidir se os começos e os fins fixos forem compatíveis (D% x C% nunca; D% x %T sim)
    a, b = a.upper(), b.upper()
    if _eh_contem(a) and _eh_contem(b):                                          # TASK-172: %X% x %Y% — o valor é UM código/descrição, que não contém dois códigos diferentes: só coincide se um texto contém o outro
        x, y = a[1:-1], b[1:-1]
        return x in y or y in x
    ini_a, ini_b, fim_a, fim_b = a.split("%")[0], b.split("%")[0], a.split("%")[-1], b.split("%")[-1]
    return (ini_a.startswith(ini_b) or ini_b.startswith(ini_a)) and (fim_a.endswith(fim_b) or fim_b.endswith(fim_a))


def _compativeis(r1, r2) -> bool:
    """Existe valor que satisfaça as duas restrições (conservador: na dúvida, True)?"""
    if r1["op"] == "=" and r2["op"] == "=":
        return any(_alts_coincidem(x, y) for x in r1["alts"] for y in r2["alts"])
    if r1["op"] == "!=" and r2["op"] == "!=":
        return True
    pos, neg = (r1, r2) if r1["op"] == "=" else (r2, r1)
    return any("%" in p or not any(casar_padrao(n, p) for n in neg["alts"]) for p in pos["alts"])


def _chave_grupo(a):
    return (a["base"], tuple(sorted((p["nome"], p["op"], p["valor"]) for p in a["params"] if p["nome"])) if (a["tipo"] == "grupo" or (a["tipo"] == "declaracao" and a.get("condicionada"))) else ())


def _rotulo_grupo(chave) -> str:
    base, ps = chave
    return base + ("(" + ",".join(f"{n}{op}{v}" for n, op, v in ps) + ")" if ps else "")


def validar_base(linhas) -> dict:
    """Valida as linhas da base (dicts com ativo, componente, codigo, projeto, lv…, na ordem da tabela).
    Retorna {"erros": [...], "avisos": [...]}. Escopo: por (projeto, nome-base). Linhas sem parênteses nem "=" passam direto."""
    erros, avisos = [], []
    analises = []                                                     # (n, linha, analise) de TODA linha com ativo
    nomes_por_projeto = {}                                            # TASK-176: OBRA.* aceitos por projeto (lista de sempre + chaves `obra` do perfil de exportação)
    for n, linha in enumerate(linhas, start=1):
        cel = (linha.get("ativo") or "").strip()
        if not cel:
            continue
        a = analisar_celula_base(cel)
        if a["erro"]:
            erros.append(f"Linha {n}: ativo '{cel}': {a['erro']}.")
            continue
        if a["tipo"] == "grupo" and any(p["nome"] is None for p in a["params"]):
            erros.append(f"Linha {n}: ativo '{cel}': na base os parâmetros levam nome (cabo=XLPE).")
            continue
        permitidos = _NOMES_OBRA
        if any(_eh_obra(p["nome"]) for p in a["params"]):
            proj = str(linha.get("projeto") or "").strip().split("/")[0].strip()
            permitidos = nomes_por_projeto.setdefault(proj, _nomes_obra_do_projeto(proj))
        desconhecidos = sorted({p["nome"] for p in a["params"] if _eh_obra(p["nome"]) and nome_tela(p["nome"]) not in permitidos})          # TASK-165: lista fechada de OBRA.* (TASK-176: + as do perfil)
        if desconhecidos:
            erros.append(f"Linha {n}: ativo '{cel}': {', '.join(desconhecidos)} não é parâmetro de obra (existem: {', '.join(permitidos)}).")
            continue
        analises.append((n, linha, a))

    nomes_oficiais = {}                                               # (escopo, nome oficial) → linha
    for n, linha, a in analises:
        nomes_oficiais.setdefault((_escopo(linha), a["base"]), n)
    donos = {}                                                        # (escopo, apelido) → (oficial, linha)
    for n, linha, a in analises:
        for ap in a["apelidos"]:
            chave = (_escopo(linha), ap)
            if (_escopo(linha), ap) in nomes_oficiais:                 # TASK-270: era a lista dos nomes do escopo, refeita a cada apelido
                erros.append(f"Linha {n}: apelido '{ap}' já é o nome de outro ativo.")
            elif chave in donos and donos[chave][0] != a["base"]:
                erros.append(f"Linha {n}: apelido '{ap}' já pertence ao ativo {donos[chave][0]} (linha {donos[chave][1]}).")
            else:
                donos.setdefault(chave, (a["base"], n))

    parametrizadas = {}                                               # (escopo, base) → [(n, linha, analise)] das linhas com parâmetros
    for n, linha, a in analises:
        if a["tipo"] not in ("simples", "composto"):
            parametrizadas.setdefault((_escopo(linha), a["base"]), []).append((n, linha, a))

    # declaração: uma só, na primeira linha do ativo, cobrindo todos os nomes usados; padrões com grupo que os aceite
    formulas = _formula_por_ativo(linhas)
    linhas_do_ativo, grupos_que_chamam = {}, {}                       # TASK-270: índices (antes: a base inteira varrida para cada ativo)
    for n, l, a in analises:
        if a["tipo"] != "composto":
            linhas_do_ativo.setdefault((_escopo(l), a["base"]), []).append((n, a))
        elif a.get("condicoes"):
            grupos_que_chamam.setdefault(a["base"], []).append((_escopo(l), a))
    for (esc, base), itens in parametrizadas.items():
        todas = linhas_do_ativo.get((esc, base), [])                 # TASK-134: o grupo que chama ativos não é "linha do ativo"
        decls = [(n, a) for n, l, a in itens if a["tipo"] == "declaracao"]
        if len(decls) > 1:
            erros.append(f"Linha {decls[1][0]}: {base} tem mais de uma declaração ({base}=…); use só uma, na primeira linha do ativo.")
        if decls:
            n_decl, decl = decls[0]
            if n_decl != min(n for n, _ in todas):
                erros.append(f"Linha {n_decl}: a declaração de {base} precisa ser a primeira linha do ativo (linha {min(n for n, _ in todas)}).")
            nomes = [p["nome"] for p in decl["params"]]
            for n, l, a in itens:
                if a["tipo"] == "grupo":
                    for p in a["params"]:
                        if p["nome"] not in nomes:
                            erros.append(f"Linha {n}: parâmetro {p['nome']} não está na declaração de {base} ({', '.join(nomes)}).")
            em_formula = formulas.get((esc, base), set()) | formulas.get(("", base), set())          # TASK-113: parâmetro só da fórmula não precisa de grupo
            chamam = [{q["nome"]: {"op": q["op"], "alts": list(q["alts"])} for q in a["condicoes"]} for esc_l, a in grupos_que_chamam.get(base, [])   # TASK-134: o grupo
                      if esc_l in (esc, "")]                                                                                      # que chama ativos também cadastra valores
            for p in decl["params"]:
                if p["valor"] is None:
                    continue
                aceitam = [r[p["nome"]] for _, _, a in itens if a["tipo"] == "grupo" or a.get("condicionada") for r in [restricoes_do_grupo(a)] if p["nome"] in r]
                aceitam += [r[p["nome"]] for r in chamam if p["nome"] in r]
                if not any(restricao_vale(r, p["valor"]) for r in aceitam) and nome_tela(p["nome"]) not in em_formula:
                    erros.append(f"Linha {n_decl}: padrão {p['nome']}={p['valor']} de {base} não tem nenhum grupo cadastrado.")

    # grupo de cada COMPONENTE (por escopo); componente usado por grupos diferentes é erro (a expansão traria os dois)
    bases_param = {k for k in parametrizadas}
    grupos_do_comp = {}                                               # (escopo, comp) → {chave_do_grupo: n}
    for n, linha, a in analises:
        comp, esc = _comp(linha), _escopo(linha)
        if not comp or (esc, a["base"]) not in bases_param:
            continue
        if a["tipo"] == "declaracao" and not (linha.get("codigo") or "").strip():
            continue                                                  # linha só de declaração
        grupos_do_comp.setdefault((esc, comp), {}).setdefault(_chave_grupo(a), n)
    for (esc, comp), grupos in grupos_do_comp.items():
        if len(grupos) > 1:
            rotulos = ", ".join(sorted(_rotulo_grupo(g) for g in grupos))
            erros.append(f"Linha {max(grupos.values())}: o COMPONENTE {comp} é usado por grupos diferentes ({rotulos}); cada variante precisa do seu COMPONENTE.")

    # sobreposição: mesmo código em grupos do mesmo ativo que podem valer juntos (exceto LV x LM)
    linhas_do_comp = _linhas_por_componente(linhas)                  # TASK-270: índice (escopo, comp) → linhas, em vez de varrer a base por ativo
    comps_da_base = {}
    for (e, comp), g in grupos_do_comp.items():
        chave = next(iter(g))
        comps_da_base.setdefault((e, chave[0]), {})[comp] = {nome: {"op": op, "alts": v.split("|")} for nome, op, v in chave[1]}
    for (esc, base) in bases_param:
        restr_do_comp = comps_da_base.get((esc, base), {})
        usos = {}
        for n, linha in sorted((x for comp in restr_do_comp for x in linhas_do_comp.get((esc, comp), ())), key=lambda x: x[0]):
            comp, cod = _comp(linha), (linha.get("codigo") or "").strip().upper()
            if cod:
                usos.setdefault(cod, []).append((comp, (linha.get("lv") or "A").strip().upper() or "A", n))
        for cod, lista in usos.items():
            for x in range(len(lista)):
                for y in range(x + 1, len(lista)):
                    (c1, lv1, n1), (c2, lv2, n2) = lista[x], lista[y]
                    if c1 == c2 or {lv1, lv2} == {"LV", "LM"}:
                        continue
                    p1, p2 = restr_do_comp[c1], restr_do_comp[c2]
                    if all(_compativeis(p1[k], p2[k]) for k in set(p1) & set(p2)):
                        avisos.append(f"Código {cod} aparece nos grupos {c1} (linha {n1}) e {c2} (linha {n2}), que podem valer juntos: a quantidade soma duas vezes.")
    _avisar_equipamento_no_geral(linhas, grupos_do_comp, avisos, linhas_do_comp)
    _validar_formulas(analises, parametrizadas, erros, avisos)
    _validar_compostos(linhas, analises, erros)
    return {"erros": erros, "avisos": avisos}


# TASK-179 (heurística): item de catálogo de EQUIPAMENTO nas linhas GERAIS de um ativo que tem parâmetro do mesmo tipo. O item vale para todo pedido, mesmo quando o parâmetro
# escolhe outro equipamento (o caso do CE_2_TR, que saía com dois transformadores). Só material; o aviso diz o que mover.
_EQUIPAMENTOS = {"TRAFO": ("TRAFO", "TRANSFORMADOR"), "CHAVE": ("CHAVE",), "RELIGADOR": ("RELIGADOR",), "REGULADOR": ("REGULADOR",), "CAPACITOR": ("CAPACITOR",)}


def _linhas_por_componente(linhas) -> dict:
    """TASK-270: {(escopo, COMPONENTE): [(nº da linha, linha)]} na ordem da base."""
    saida = {}
    for n, linha in enumerate(linhas, start=1):
        comp = _comp(linha)
        if comp:
            saida.setdefault((_escopo(linha), comp), []).append((n, linha))
    return saida


def _avisar_equipamento_no_geral(linhas, grupos_do_comp, avisos, linhas_do_comp=None):
    condicionados = {}                                                # (escopo, ativo) → nomes dos parâmetros que algum grupo condiciona
    for (esc, comp), grupos in grupos_do_comp.items():
        for base, restr in grupos:
            for nome, _op, _valor in restr:
                condicionados.setdefault((esc, base), set()).add(nome)
    for (esc, comp), grupos in grupos_do_comp.items():
        for base, restr in grupos:
            params = condicionados.get((esc, base))
            if restr or not params:
                continue
            if linhas_do_comp is None:
                linhas_do_comp = _linhas_por_componente(linhas)
            for n, linha in linhas_do_comp.get((esc, comp), ()):           # TASK-270: só as linhas deste COMPONENTE
                cod = (linha.get("codigo") or "").strip()
                if not cod or not (linha.get("mdo") or "").strip().upper().startswith("MAT"):
                    continue
                desc = (linha.get("desc_codigo") or "").upper()
                for nome in sorted(params):
                    tipo = re.sub(r"\d+$", "", nome_tela(nome).upper())
                    if any(p in desc for p in _EQUIPAMENTOS.get(tipo, ())):
                        avisos.append(f"Linha {n}: o código {cod} ({(linha.get('desc_codigo') or '').strip()}) é um equipamento ({tipo.lower()}) nas linhas gerais de {base}, que tem o parâmetro {nome.lower()}: "
                                      f"vale para todo pedido de {base}, mesmo quando o parâmetro escolhe outro equipamento. Não deveria estar no grupo do parâmetro?")
                        break


def compostos_do_projeto(linhas, projeto) -> dict:
    """TASK-110: {NOME_OFICIAL: [{"ativo", "qtd"}]} dos ativos compostos das linhas válidas para o projeto (genéricas + as do projeto; o do
    projeto vence o genérico). Composto com erro de sintaxe não entra."""
    p = str(projeto or "").strip().upper()
    genericos, do_projeto = {}, {}
    for l in linhas or []:
        cel = (l.get("ativo") or "")
        if ":=" not in cel:
            continue
        lp = str(l.get("projeto") or "").strip().upper()
        if lp and p and p not in [x.strip() for x in lp.split("/")]:
            continue
        a = analisar_celula_base(cel)
        if a["tipo"] != "composto" or a["erro"] or a.get("cabecalho") is not None:        # TASK-134: com parênteses no nome → compostos_parametrizados
            continue
        (do_projeto if lp else genericos).setdefault(a["base"], a["itens"])
    return {**genericos, **do_projeto}


def compostos_parametrizados(linhas, projeto) -> dict:
    """TASK-134: compostos com parênteses no nome, das linhas válidas para o projeto (o do projeto vence o genérico de mesmo nome/cabeçalho).
      {"formais": {NOME: {"nomes": [...], "padroes": {...}, "itens": [...]}},      # CF(cabo, cabo2=S04):=…  (NOME não é ativo da base)
       "grupos":  {BASE: [{"restricoes": {NOME: {"op","alts"}}, "itens": [...]}]}}  # CHAVE_FACA(cabo=%S04%):=CON_S04  (BASE é um ativo da base)"""
    p = str(projeto or "").strip().upper()
    analises, declaradas = [], set()
    for l in linhas or []:
        cel = (l.get("ativo") or "").strip()
        if not cel:
            continue
        lp = str(l.get("projeto") or "").strip().upper()
        if lp and p and p not in [x.strip() for x in lp.split("/")]:
            continue
        a = analisar_celula_base(cel)
        if a["erro"] or not a["base"]:
            continue
        analises.append((bool(lp), a))
        if a["tipo"] != "composto":
            declaradas.add(a["base"])
    f_gen, f_proj, g_gen, g_proj = {}, {}, {}, {}
    for do_proj, a in analises:
        if a["tipo"] != "composto" or a.get("cabecalho") is None:
            continue
        if a["base"] in declaradas:
            if not a["condicoes"]:
                continue
            restr = {q["nome"]: {"op": q["op"], "alts": list(q["alts"])} for q in a["condicoes"]}
            (g_proj if do_proj else g_gen).setdefault(a["base"], {}).setdefault(a["cabecalho"], {"restricoes": restr, "itens": a["itens"]})
        elif a["formais"]:
            (f_proj if do_proj else f_gen).setdefault(a["base"], {
                "nomes": [f["nome"] for f in a["formais"]], "padroes": {f["nome"]: f["padrao"] for f in a["formais"] if f["padrao"] is not None}, "itens": a["itens"]})
    grupos = {}
    for base in set(g_gen) | set(g_proj):
        grupos[base] = list({**g_gen.get(base, {}), **g_proj.get(base, {})}.values())
    return {"formais": {**f_gen, **f_proj}, "grupos": grupos}


def substituir_variaveis(ativo, valores) -> tuple:
    """TASK-134: troca, nos parâmetros do item de um composto, o NOME de um parâmetro pelo valor do pedido. ``valores`` = {NOME: VALOR|None} (nomes como na tela, em
    maiúsculas; None = sem valor). ``CON(cabo)`` com {"CABO": "S04"} → ``CON(S04)``; ``TERM(cabo=cabo2)`` → ``TERM(cabo=A35P)``. Devolve (texto, [nomes sem valor])."""
    a = analisar_ativo(ativo)
    if a["erro"] or a["tipo"] != "grupo":
        return ativo, []
    chaves = {str(k).upper(): v for k, v in (valores or {}).items()}
    partes, faltando = [], []
    for q in a["params"]:
        v = q["valor"]
        if v.upper() in chaves:                                        # é o nome de um parâmetro (valor None = parâmetro sem valor no pedido)
            alvo = chaves[v.upper()]
            if alvo is None:
                faltando.append(v.upper())
                continue
            v = alvo
        partes.append(f"{nome_tela(q['nome'])}={v}" if q["nome"] else v)
    if faltando:
        return ativo, faltando
    return f"{a['base']}({','.join(partes)})", []


def _exemplo_de_valor(sig, nome) -> str:
    """Um valor que o parâmetro aceita (padrão, valor cadastrado ou máscara sem o %), para validar o item de um composto que usa o NOME do parâmetro."""
    if nome in sig["padroes"]:
        return sig["padroes"][nome]
    if sig["valores"].get(nome):
        return sig["valores"][nome][0]
    if sig["mascaras"].get(nome):
        return sig["mascaras"][nome][0].replace("%", "") or "X"
    return "X"


def _item_com_exemplos(ativo, variaveis, assinaturas) -> str:
    """O item do composto com os NOMES de parâmetro (variáveis) trocados por um valor de exemplo aceito pelo parâmetro do item — só para checar nomes/quantidade."""
    a = analisar_ativo(ativo)
    if a["erro"] or a["tipo"] != "grupo":
        return ativo
    sig = assinaturas.get(a["base"])
    nomes, usados, pos, partes = (sig["nomes"] if sig else []), set(), 0, []
    for q in a["params"]:
        if q["nome"] is None:
            while pos < len(nomes) and nomes[pos] in usados:
                pos += 1
            alvo = nomes[pos] if pos < len(nomes) else None
            pos += 1
        else:
            alvo = q["nome"]
        if alvo is not None:
            usados.add(alvo)
        v = q["valor"]
        if v.upper() in variaveis:
            v = _exemplo_de_valor(sig, alvo) if (sig and alvo in (sig["nomes"] or [])) else "X"
        partes.append(f"{nome_tela(q['nome'])}={v}" if q["nome"] else v)
    return f"{a['base']}({','.join(partes)})"


def _validar_compostos(linhas, analises, erros):
    """TASK-110: composto sem CÓDIGO/COMPONENTE, nome único, itens que existem na base (com parâmetros válidos) e sem ciclo.
    TASK-134: com parênteses no nome — ``CF(cabo, cabo2=S04):=…`` (composto com parâmetros) ou ``CHAVE_FACA(cabo=%S04%):=…`` (grupo de um ativo da base,
    que CHAMA outros ativos); no item, o nome de um parâmetro vale como o valor pedido."""
    compostos = [(n, l, a) for n, l, a in analises if a["tipo"] == "composto"]
    if not compostos:
        return
    existentes = {}                                                   # nome oficial/apelido → True (qualquer escopo)
    for n, l, a in analises:
        if a["tipo"] != "composto":
            existentes[a["base"]] = True
        for ap in a["apelidos"]:
            existentes.setdefault(ap, True)
    declaradas = {(_escopo(l), a["base"]) for n, l, a in analises if a["tipo"] != "composto"}
    nomes_declarados = {base for _, base in declaradas}
    nomes_comp, grafo = {}, {}
    for n, l, a in compostos:
        existentes[a["base"]] = True
        for ap in a["apelidos"]:
            existentes[ap] = True

    def eh_grupo(l, a):                                               # cabeçalho num nome que já é ativo da base (neste escopo ou no genérico; composto genérico vale p/ qualquer projeto)
        if a.get("cabecalho") is None:
            return False
        esc = _escopo(l)
        return (esc, a["base"]) in declaradas or ("", a["base"]) in declaradas or (esc == "" and a["base"] in nomes_declarados)

    for n, l, a in compostos:
        cel = (l.get("ativo") or "").strip()
        if (l.get("codigo") or "").strip() or (l.get("componente") or "").strip():
            erros.append(f"Linha {n}: ativo composto '{a['base']}' é só uma definição: deixe CÓDIGO e COMPONENTE em branco.")
        grupo = eh_grupo(l, a)
        chave = (_escopo(l), a["base"], a.get("cabecalho") if grupo else None)
        if chave in nomes_comp:
            erros.append(f"Linha {n}: ativo composto '{a['base']}{'(' + a['cabecalho'] + ')' if grupo else ''}' já foi definido na linha {nomes_comp[chave]}.")
        nomes_comp.setdefault(chave, n)
        if not grupo and (_escopo(l), a["base"]) in declaradas:
            erros.append(f"Linha {n}: '{a['base']}' já existe como ativo da base; o composto precisa de outro nome.")
        if a.get("cabecalho") is not None:
            if grupo and not a["condicoes"]:
                erros.append(f"Linha {n}: grupo '{a['base']}({a['cabecalho']})': na base os parâmetros levam nome e condição (cabo=%S04%).")
            elif not grupo and not a["formais"]:
                erros.append(f"Linha {n}: '{a['base']}' não é um ativo da base: o composto com parâmetros leva só nomes ou nomes com padrão ({a['base']}(cabo, cabo2=S04):=…).")
    cache_assinaturas = {}                                            # TASK-264: as assinaturas só dependem do escopo (e de o composto genérico ter cabeçalho); montar uma vez por chave
    for n, l, a in compostos:
        esc = _escopo(l)
        todos = esc == "" and a.get("cabecalho") is not None              # composto genérico com nome parametrizado enxerga os ativos de qualquer projeto
        if (esc, todos) not in cache_assinaturas:
            cache_assinaturas[(esc, todos)] = montar_assinaturas([x.get("ativo") or "" for x in linhas if todos or _escopo(x) in (esc, "")])
        assinaturas = cache_assinaturas[(esc, todos)]
        variaveis = set()                                             # nomes de parâmetro que, num item, valem como o valor pedido
        if a.get("cabecalho") is not None:
            if (eh_grupo(l, a) and not a["condicoes"]) or (not eh_grupo(l, a) and not a["formais"]):
                continue                                              # cabeçalho inválido já apontado acima: não valida os itens
            if eh_grupo(l, a):
                sig_base = assinaturas.get(a["base"])
                nomes_decl = {nome_tela(x) for x in (sig_base["nomes"] if sig_base else [])}
                for q in (a["condicoes"] or []):
                    if nome_tela(q["nome"]) not in nomes_decl:
                        erros.append(f"Linha {n}: grupo '{a['base']}': o parâmetro {nome_tela(q['nome'])} não está na declaração de {a['base']} ({', '.join(sorted(nomes_decl)) or 'sem parâmetros'}).")
                variaveis = nomes_decl
            else:
                variaveis = {nome_tela(f["nome"]) for f in (a["formais"] or [])}
        for it in a["itens"]:
            base_item = nome_base(it["ativo"])
            if base_item not in existentes:
                erros.append(f"Linha {n}: composto '{a['base']}' usa '{it['ativo']}', que não existe na base.")
                continue
            if "(" in it["ativo"]:
                ped = resolver_pedido(_item_com_exemplos(it["ativo"], variaveis, assinaturas) if variaveis else it["ativo"], assinaturas)
                if ped["erros"]:
                    erros.append(f"Linha {n}: composto '{a['base']}', item '{it['ativo']}': {'; '.join(ped['erros'])}.")
            grafo.setdefault((esc, a["base"]), set()).add(base_item)
    for (esc, inicio) in list(grafo):                                 # ciclos (A → B → A)
        visto, pilha = set(), [(inicio, [inicio])]
        while pilha:
            atual, caminho = pilha.pop()
            for filho in grafo.get((esc, atual), ()):
                if filho == inicio:
                    erros.append(f"Composto '{inicio}' se referencia em ciclo: {' → '.join(caminho + [inicio])}.")
                    pilha = []
                    break
                if filho not in visto and (esc, filho) in grafo:
                    visto.add(filho)
                    pilha.append((filho, caminho + [filho]))


def _validar_formulas(analises, parametrizadas, erros, avisos):
    """TASK-109: FATOR I/R em fórmula (``=NUM(fios)/8``). Sintaxe inválida recusa a importação (erro); parâmetro que o ativo NÃO declara só gera AVISO
    (a fórmula pode usar um parâmetro que só aparece nela; ela é calculada quando o pedido traz o parâmetro). Os parâmetros do ativo contam os do
    próprio projeto da linha e os das linhas genéricas (projeto em branco)."""
    from services.fator_formula import FormulaErro, identificadores
    for n, linha, a in analises:
        for campo, rotulo in (("formula_i", "FATOR I"), ("formula_r", "FATOR R")):
            f = (linha.get(campo) or "").strip()
            if not f:
                continue
            try:
                usados = identificadores(f)
            except FormulaErro as e:
                erros.append(f"Linha {n}: {rotulo} '{f}': {e}.")
                continue
            nomes = {nome_tela(p["nome"]) for esc in {_escopo(linha), ""} for _, _, aa in parametrizadas.get((esc, a["base"]), []) for p in aa["params"] if p["nome"]}
            for nome in sorted(usados):
                if nome not in nomes:
                    existentes = ", ".join(sorted(x.lower() for x in nomes)) or "nenhum"
                    avisos.append(f"Linha {n}: {rotulo} '{f}' usa o parâmetro '{nome.lower()}', que o ativo {a['base']} não declara (declarados: {existentes}); "
                                  f"a fórmula só é calculada quando o pedido traz esse parâmetro por nome: {a['base']}({nome.lower()}=valor).")
