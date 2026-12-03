"""
services/orcamento_calc.py — Lógica de cálculo do orçamento.
"""
import json
import re


from services.prazo import verificar_prazo
from services.orcamento_lv import operacao_viva, passa_lv
from services.orcamento_arred import aplicar_arred
from services.fator_formula import FormulaErro, avaliar
from services.anotacao_outros import contexto_da_base, interpretar_linha
from services.obra_params import montar as montar_obra
from services.ativo_parametros import (
    analisar_celula_base, assinaturas_das_linhas, compostos_do_projeto, compostos_parametrizados, linha_vale, montar_assinaturas, nome_base, nome_tela, resolver_pedido,
    restricoes_do_grupo, sem_colchetes, substituir_variaveis,
)


_RE_MULTIPLEXADO = re.compile(r"^(?:RAMA|PB)[0-9]+$")                       # TASK-282: cabo multiplexado (as fases estão dentro dele)


def extrair_ativo_cabo(item: dict):
    """Interpreta uma linha de CABOS ("ATIVO FASE COMPRIMENTO"). Devolve o dict de ativo ou None.

    Tolerante por desenho: fase/comprimento ausentes ou não numéricos ficam em 1.0 sem aviso.
    A validação (services/validacao_planilhas.py) reutiliza esta função para não divergir do cálculo.
    """
    ativo_raw = item.get("ativo", "").strip().upper()
    operacao  = item.get("operacao", "").strip().upper()
    if not ativo_raw:
        return None

    txt = ativo_raw

    parts = txt.split()
    if not parts:
        return None

    nome_ativo = parts[0]

    fases = 1.0
    comprimento = 1.0

    if len(parts) >= 3:
        try:
            fases = float(parts[1].replace(",", "."))
        except Exception:
            pass
        try:
            comprimento = float(parts[2].replace(",", "."))
        except Exception:
            pass
    elif len(parts) == 2:
        # Fallback caso tenham omitido fase ou comprimento
        try:
            comprimento = float(parts[1].replace(",", "."))
        except Exception:
            pass

    # Prioriza qtdAtivos calculado pelo frontend; fallback para lógica local
    qtd_ativos_frontend = item.get("qtdAtivos")
    if qtd_ativos_frontend is not None:
        try:
            multiplicador = float(qtd_ativos_frontend)
        except (ValueError, TypeError):
            multiplicador = fases
    elif nome_ativo.startswith("CAZ") or nome_ativo.startswith("M"):
        multiplicador = 1.0
    else:
        multiplicador = fases
    if _RE_MULTIPLEXADO.match(nome_ativo):                                # TASK-282: multiplexado é UM cabo — "PB35 3 100" ou qtdAtivos 3 salvo antes = 100 m
        multiplicador = 1.0

    # Calcula a quantidade final processada (comprimento * multiplicador).
    # A margem de perdas (ex: +5%) agora é gerida pela Tabela de Regras no frontend.
    qtd_final = comprimento * multiplicador

    return {"ativo": nome_ativo, "qtd": qtd_final, "operacao": operacao, "origem": "CABOS", "fases": fases, "comprimento": comprimento}


def tokenizar_outros(ativo_raw: str) -> list:
    """Quebra o texto de uma linha de OUTROS em tokens alternados [qtd, ativo, qtd, ativo, ...].

    TASK-079: o que está entre parênteses ("N1(XLPE,DT)", "N1(poste=CC, cabo=COBRE)") é protegido — nenhum "-", "*" ou espaço
    de dentro dele é tratado como separador/sinal.
    """
    txt = (ativo_raw or "").strip()
    if not txt:
        return []
    protegidos = []

    def _guarda(m):
        protegidos.append(m.group(0))
        return f"\x00{len(protegidos) - 1}\x00"

    txt = re.sub(r"\([^()]*\)|\[[^\[\]]*\]", _guarda, txt)             # TASK-108: o que está entre [ ] (nome literal) também é protegido
    # Se inicia com DT ou CV sem quantidade, adiciona "1-"
    if re.match(r'^(DT|CV)', txt, re.IGNORECASE) and not re.match(r'^\d', txt):
        txt = "1-" + txt
    # "-" → " " (separa quantidade do ativo)
    txt = txt.replace("-", " ")
    # "*" → "-" (representa negativo / linha viva)
    txt = txt.replace("*", "-")
    return [re.sub(r"\x00(\d+)\x00", lambda m: protegidos[int(m.group(1))], tok) for tok in txt.split()]


def _classico_outros(texto: str) -> list:
    """Formato ANTIGO de uma linha de OUTROS ("[qtd]-[ativo] [qtd]-[ativo] ..."): [{"ativo", "qtd"}].

    Tolerante por desenho: quantidade não numérica vira 1.0 e um token sobrando no fim é descartado.
    """
    # Posições pares = quantidades, posições ímpares = ativos
    tokens = tokenizar_outros(texto)
    resultado = []
    i = 0
    while i + 1 < len(tokens):
        try:
            qtd = float(tokens[i].replace(",", "."))
        except ValueError:
            qtd = 1.0
        resultado.append({"ativo": tokens[i + 1].upper(), "qtd": qtd})
        i += 2
    return resultado


def extrair_ativos_outros(item: dict, ctx: dict = None) -> list:
    """Interpreta uma linha de OUTROS e devolve a lista de ativos {ativo, qtd, operacao, origem}.

    TASK-081: aceita o formato ANTIGO (``2-N3 1-T3``) e o COMPACTO (``11600D, 2 N3, T3``) — nunca misturados —, resolve apelidos e notação
    compacta de poste, preenche o parâmetro ``poste`` das estruturas e aplica a regra do M/*M (poste ignorado, demais itens I/*I).
    ``ctx`` (opcional) = contexto_da_base(...). Linha com erro de formato devolve só o que se entende sem ambiguidade (nada).
    """
    return interpretar_outros(item, ctx)[0]


def _descartes_formato_antigo(texto: str) -> list:
    """TASK-105: o que o formato antigo ("qtd-ativo qtd-ativo") descarta ou assume em silêncio — mesmas regras da camada 1 (C1-OUT-ORFAO / C1-OUT-NUM),
    mais o "-" dentro do ativo ("1-U3-TM": o "-" só separa quantidade de ativo)."""
    txt = (texto or "").strip()
    avisos = []
    for tok in re.sub(r"\([^()]*\)|\[[^\[\]]*\]", "()", txt).split():
        m = re.match(r"^[*-]?\d+(?:[.,]\d+)?-(.+)$", tok)
        if m and "-" in m.group(1):
            avisos.append(f"'{tok}': o '-' dentro do ativo '{m.group(1)}' não é suportado no formato antigo (ele só separa quantidade de ativo); use vírgula + espaço (ex.: '{m.group(1)}, 2 N1')")
    tokens = tokenizar_outros(txt)
    if len(tokens) % 2 == 1:
        avisos.append(f"token sem par '{tokens[-1]}' descartado; use <qtd>-<ativo>")
    for i in range(0, len(tokens) - 1, 2):
        try:
            float(tokens[i].replace(",", "."))
        except ValueError:
            avisos.append(f"quantidade '{tokens[i]}' não numérica antes de '{tokens[i + 1]}': assumido 1")
    return avisos


def interpretar_outros(item: dict, ctx: dict = None) -> tuple:
    """(ativos, problemas) de uma linha de OUTROS: ``problemas`` = erros de formato (a linha não calcula) e, no formato antigo, o que foi
    descartado/assumido em silêncio (TASK-105) — o cálculo os mostra em ``nao_encontrados``."""
    operacao = item.get("operacao", "").strip().upper()
    texto = item.get("ativo", "")
    r = interpretar_linha(texto, operacao, _classico_outros, ctx)
    problemas = [e["msg"] for e in r["erros"]]
    if r["formato"] == "antigo" and not r["erros"]:
        from services.anotacao_outros import proteger_hifens
        problemas += _descartes_formato_antigo(proteger_hifens(texto, ctx))           # TASK-288: nome conhecido com "-" não é aviso
    return [{"ativo": i["ativo"], "qtd": i["qtd"], "operacao": i["operacao"], "origem": "OUTROS"} for i in r["itens"]], problemas


def _valores_por_nome(nomes, params) -> dict:
    """{NOME na tela: valor|None} — parâmetro repetido (``cabo``, ``cabo#2``) fica com o 1º; use nomes diferentes (cabo, cabo2) para chamar cada um."""
    saida = {}
    for n in nomes:
        saida.setdefault(nome_tela(n), params.get(n))
    return saida


def _avisos_do_pedido(avisos, ped):
    """TASK-165: avisos de parâmetro de obra (uma vez por parâmetro e valor)."""
    for m in ped.get("avisos") or []:
        if m not in avisos:
            avisos.append(m)


def _expandir_compostos(itens, compostos, avisos, profundidade_max=10, formais=None, assinaturas=None, nao_encontrados=None, nivel0=0, obra=None) -> list:
    """TASK-110: cada pedido de um ativo composto (``3-N1C``) vira os itens dele (``3-N1(C)``, ``6-N2(C)``), com a quantidade multiplicada pela do item;
    compostos dentro de compostos expandem em cadeia. Ciclo ou cadeia funda demais: avisa e o composto não conta.
    TASK-134: composto com PARÂMETROS (``formais`` = {NOME: {nomes, padroes, itens}}): o pedido ``CF(S04,A35P)`` (ou ``CF``, com os padrões) é resolvido pela assinatura do
    composto e os valores entram nos itens no lugar do nome do parâmetro (``TERM(cabo)`` → ``TERM(S04)``)."""
    formais = formais or {}
    saida = []

    def expande(av, nivel, pilha):
        base = nome_base(av["ativo"])
        tem_params = "(" in sem_colchetes(av["ativo"])
        if base in formais:
            if base in pilha or nivel >= profundidade_max:
                avisos.append(f"Composto {base} se referencia em ciclo ({' → '.join(pilha + (base,))}): não foi calculado.")
                return
            ped = resolver_pedido(sem_colchetes(av["ativo"]), assinaturas or {}, obra)
            _avisos_do_pedido(avisos, ped)
            if ped["erros"]:
                if nao_encontrados is not None:
                    nao_encontrados.append(f"{sem_colchetes(av['ativo'])} ({'; '.join(ped['erros'])})")
                return
            valores = _valores_por_nome(formais[base]["nomes"], ped["params"])
            if ped["faltando"] and not _removendo(av):
                avisos.append(f"{ped['texto']}: faltou informar {', '.join(nome_tela(n) for n in ped['faltando'])} — os itens que dependem disso não foram calculados.")
            for it in formais[base]["itens"]:
                texto, faltando = substituir_variaveis(it["ativo"], valores)
                if faltando:
                    if not _removendo(av):
                        avisos.append(f"{base}: o item {it['ativo']} não foi calculado (faltou informar {', '.join(faltando)}).")
                    continue
                expande(dict(av, ativo=texto, qtd=av["qtd"] * it["qtd"]), nivel + 1, pilha + (base,))
            return
        itens_do_composto = compostos.get(base) if not tem_params else None
        if itens_do_composto is None:
            saida.append(dict(av, _nivel=nivel) if nivel else av)
            return
        if base in pilha or nivel >= profundidade_max:
            avisos.append(f"Composto {base} se referencia em ciclo ({' → '.join(pilha + (base,))}): não foi calculado.")
            return
        for it in itens_do_composto:
            expande(dict(av, ativo=it["ativo"], qtd=av["qtd"] * it["qtd"]), nivel + 1, pilha + (base,))

    for av in itens:
        expande(av, nivel0, ())
    return saida


def _entidade(av, descs, assinaturas, obra) -> dict:
    """TASK-256: um ativo do pedido como o relatório mostra: nome normalizado, parâmetros resolvidos (informados + padrões da declaração e da obra) e a descrição."""
    nome = sem_colchetes((av.get("ativo") or "").strip().upper())
    base = nome_base(nome)
    texto, params = nome, {}
    if base in assinaturas or "(" in nome:
        ped = resolver_pedido(nome, assinaturas, obra)
        texto, params = ped["texto"], {nome_tela(k): v for k, v in ped["params"].items() if v not in (None, "")}
    desc = descs.get(base) or descs.get(nome, "")
    e = {"ativo": base, "texto": texto, "params": params, "desc": desc, "qtd": av.get("qtd", 0), "operacao": av.get("operacao", ""), "origem": av.get("origem", ""), "itens": {}}
    for k in ("fases", "comprimento"):
        if k in av:
            e[k] = av[k]
    return e


def _fator_do_uso(row, qual, params, avisos) -> float:
    """TASK-109: fator da linha para ESTE uso — a fórmula (``=NUM(fios)/8``, com os parâmetros do pedido) se houver, senão o número. Fórmula com
    erro (parâmetro não informado, texto sem número…) avisa e a linha não soma neste uso."""
    formula = (row.get(f"formula_{qual}") or "").strip().replace("&quot;", '"')      # reparo de fórmulas gravadas com aspas escapadas em dobro
    if not formula:
        return float(row.get(f"fator_{qual}") or 0)
    try:
        return avaliar(formula, params)
    except FormulaErro as e:
        avisos.append(f"FATOR {qual.upper()} da linha {row.get('codigo')} ({formula}): {e} — a linha não soma neste pedido.")
        return 0.0


def _linha_vale_no_projeto(row, req_proj) -> bool:
    row_proj = (row.get("projeto") or "").strip().upper()
    if not row_proj:
        return True
    return not req_proj or req_proj in [p.strip() for p in row_proj.split("/")]


def _preparar_parametros(orcamento_rows, req_proj):
    """TASK-079: ativos com parâmetros na base. Devolve (linhas, assinaturas, grupos).

    Cada GRUPO (``N1(cabo=XLPE)``) vira uma chave própria ``N1#CABO=XLPE`` no índice por ativo; a linha de declaração
    (``N1=N1(…)``) vira o grupo comum ``N1`` (se tiver código/componente) ou some (se for só declaração). Base sem parâmetros
    passa intacta. ``grupos`` = {base: {chave: {NOME: VALOR}}} só com as linhas válidas para o projeto do pedido.
    """
    validas = [r for r in orcamento_rows if _linha_vale_no_projeto(r, req_proj)]
    assinaturas = assinaturas_das_linhas(validas)                     # TASK-113: inclui os parâmetros que só existem na fórmula do fator
    if not assinaturas and not any("(" in (r.get("ativo") or "") or "," in (r.get("ativo") or "") or "[" in (r.get("ativo") or "") for r in orcamento_rows):
        return orcamento_rows, assinaturas, {}

    def _chave(a):
        return a["base"] + "#" + ",".join(f"{p['nome']}{p['op']}{p['valor']}" for p in sorted(a["params"], key=lambda p: p["nome"]))

    linhas, grupos = [], {}
    for r in orcamento_rows:
        verificar_prazo()
        cel = (r.get("ativo") or "").strip()
        a = analisar_celula_base(cel) if cel and ("(" in cel or "=" in cel or "," in cel or "[" in cel) else None
        if a is None or a["erro"]:
            linhas.append(r)
            continue
        if a["tipo"] == "composto":
            continue                                       # TASK-110: ativo composto é só definição (compostos_do_projeto); nunca entra no cálculo
        novo = dict(r)
        if a["tipo"] == "simples":                         # TASK-081: "DT11/300, 11300D" → o nome oficial é o 1º
            novo["ativo"] = a["base"]
            linhas.append(novo)
            continue
        if a["tipo"] == "declaracao":
            if not ((r.get("codigo") or "").strip() or (r.get("componente") or "").strip()):
                continue                                   # linha só de declaração: nunca entra no cálculo
            if a.get("condicionada"):                      # TASK-102: declaração com condições (N1=N1(poste=%D, tipocabo=A)) = declaração E 1º grupo
                novo["ativo"] = _chave(a)
                if r in validas:
                    grupos.setdefault(a["base"], {})[novo["ativo"]] = restricoes_do_grupo(a)
                linhas.append(novo)
                continue
            novo["ativo"] = a["base"]                      # a declaração é a 1ª linha do grupo comum
        else:
            novo["ativo"] = _chave(a)
            if r in validas:
                grupos.setdefault(a["base"], {})[novo["ativo"]] = restricoes_do_grupo(a)
        linhas.append(novo)
    return linhas, assinaturas, grupos


def _removendo(av) -> bool:
    """TASK-247: item de retirada (R, *R) — não gera aviso de parâmetro faltando (o cálculo continua igual)."""
    return str((av or {}).get("operacao") or "").strip().upper() in ("R", "*R")


# ── TASK-250: a preparação da base (índices, apelidos, assinaturas, compostos) não muda de um cálculo para outro ──
# Antes era refeita a CADA cálculo (≈1 s numa base de ~4 mil linhas, mesmo para uma linha só; o Montar Orçamento calcula 3 vezes:
# validação de cabos, de outros e o Resultado). Agora fica em cache pela impressão digital do CONTEÚDO da base + projeto + convenção
# de postes: qualquer linha alterada, incluída ou excluída muda a chave e a preparação é refeita. O que vai no cache é só lido depois.
_CACHE_PREPARO = {}
_CACHE_PREPARO_MAX = 6
_trava_preparo = __import__("threading").Lock()


def _impressao_da_base(orcamento_rows) -> int:
    from services.anotacao_outros import impressao_da_base
    return impressao_da_base(orcamento_rows)


def _preparo_da_base(orcamento_rows, req_proj, convencao_postes):
    try:
        chave = (_impressao_da_base(orcamento_rows), req_proj, json.dumps(convencao_postes, sort_keys=True, default=str))
    except TypeError:
        chave = None
    if chave is not None:
        with _trava_preparo:
            achado = _CACHE_PREPARO.get(chave)
        if achado is not None:
            return achado
    compostos = compostos_do_projeto(orcamento_rows, req_proj)          # TASK-110: N1C:=N1(C) + 2*N2(C)
    _param = compostos_parametrizados(orcamento_rows, req_proj)         # TASK-134: CF(cabo,cabo2):=… e CHAVE_FACA(cabo=%S04%):=…
    ctx_outros = contexto_da_base(orcamento_rows, req_proj, convencao_postes)          # TASK-081: apelidos, postes e assinaturas (antes de normalizar a base)
    linhas, assinaturas, grupos_param = _preparar_parametros(orcamento_rows, req_proj)
    preparo = (compostos, _param, ctx_outros, linhas, assinaturas, grupos_param)
    if chave is not None:
        with _trava_preparo:
            if len(_CACHE_PREPARO) >= _CACHE_PREPARO_MAX:
                _CACHE_PREPARO.pop(next(iter(_CACHE_PREPARO)))
            _CACHE_PREPARO[chave] = preparo
    return preparo


def limpar_cache_preparo():
    with _trava_preparo:
        _CACHE_PREPARO.clear()


def processar_calculo(req_cabos: list, req_outros: list, req_projeto: str, orcamento_rows: list, obra=None, convencao_postes=None, perfil_exportacao=None,
                      com_entidades=False) -> dict:
    """`com_entidades` (TASK-256): a saída traz também "entidades" — cada ativo do pedido (antes de expandir compostos), com os parâmetros resolvidos e os códigos
    que ele gerou (relatório do Excel e preenchimento da ICP). Sem a opção a saída é a de sempre."""
    req_proj = (req_projeto or "").strip().upper()
    valores_obra = montar_obra(obra, req_proj, perfil_exportacao)                          # TASK-165: OBRA.MUNICIPIO/BAIRRO/UTD/UTEP/REGIAO/CONTEXTO ({} quando a obra não tem nada)
    compostos, _param, ctx_outros, orcamento_rows, assinaturas, grupos_param = _preparo_da_base(orcamento_rows, req_proj, convencao_postes)
    compostos_formais, compostos_de_grupo = _param["formais"], _param["grupos"]
    avisos = []

    # ── 1. Índice ATIVO → linhas do orçamento (O(1) lookup com Fallback de Projeto) ──
    
    raw_by_ativo = {}
    for r in orcamento_rows:
        verificar_prazo()
        key = (r.get("ativo") or "").strip().upper()
        if key:
            raw_by_ativo.setdefault(key, []).append(dict(r))

    orcamento_dict = {}
    for key, rows in raw_by_ativo.items():
        verificar_prazo()
        exact_matches = []
        generic_matches = []
        fallback_matches = []

        for r in rows:
            row_proj = (r.get("projeto") or "").strip().upper()
            if not row_proj:
                generic_matches.append(r)
            else:
                valid_projs = [p.strip() for p in row_proj.split("/")]
                if req_proj and req_proj in valid_projs:
                    exact_matches.append(r)
                else:
                    fallback_matches.append(r)

        if exact_matches:
            orcamento_dict[key] = exact_matches
        elif generic_matches:
            orcamento_dict[key] = generic_matches
        elif fallback_matches and not req_proj:                                # TASK-136: com projeto escolhido, ativo cadastrado só em OUTRO projeto não vale (antes era "achado" sem itens)
            orcamento_dict[key] = fallback_matches
        elif not req_proj:
            orcamento_dict[key] = rows

    # ── 2. Extrair tabela interna [ativo, qtd, operacao] ────────────────────
    ativos_qtd = []

    # 2a. CABOS: Regra rígida de formato "ATIVO FASE COMPRIMENTO"
    for item in req_cabos:
        verificar_prazo()
        av = extrair_ativo_cabo(item)
        if av:
            ativos_qtd.append(av)

    # 2b. OUTROS: texto separado por espaços no modelo "[qtd]-[ativo] [qtd]-[ativo] ..."
    erros_formato = []
    for item in req_outros:
        verificar_prazo()
        ativos, erros = interpretar_outros(item, ctx_outros)
        ativos_qtd.extend(ativos)
        if erros:
            erros_formato.append(f"{(item.get('ativo') or '').strip()} ({'; '.join(erros)})")

    entidades = []
    if com_entidades:
        descs = {}
        for r in orcamento_rows:
            for chave in (r.get("componente"), r.get("ativo")):
                chave = (chave or "").strip().upper()
                if chave and r.get("desc_ativo"):
                    descs.setdefault(chave, r["desc_ativo"])
        for i, av in enumerate(ativos_qtd):
            av["_ent"] = i                                                   # vai junto nas cópias (compostos e grupos que chamam ativos)
            entidades.append(_entidade(av, descs, assinaturas, valores_obra))

    nao_encontrados_compostos = []
    if compostos or compostos_formais:
        ativos_qtd = _expandir_compostos(ativos_qtd, compostos, avisos, formais=compostos_formais, assinaturas=assinaturas, nao_encontrados=nao_encontrados_compostos, obra=valores_obra)

    # ── 3. Cross-reference: Ativo → 1º match → Componente → todos os Códigos ─
    
    # Filtrar orcamento_rows (todas as linhas) pelo projeto
    valid_rows = []
    for r in orcamento_rows:
        verificar_prazo()
        row_proj = (r.get("projeto") or "").strip().upper()
        if not row_proj:
            valid_rows.append(r)
        else:
            valid_projs = [p.strip() for p in row_proj.split("/")]
            if not req_proj or req_proj in valid_projs:
                valid_rows.append(r)

    # Índice auxiliar: COMPONENTE → lista de todas as linhas daquele componente
    componente_dict = {}
    for row in valid_rows:
        comp = row.get("componente", "").strip().upper()
        if comp:
            componente_dict.setdefault(comp, []).append(row)

    # Mapa garantido: codigo → row representativa (prioriza as que têm MDO)
    codigo_lookup = {}
    for row in valid_rows:
        codigo = row.get("codigo")
        if not codigo:
            continue
        if codigo not in codigo_lookup:
            codigo_lookup[codigo] = row
        elif (row.get("mdo") or "").strip() and not (codigo_lookup[codigo].get("mdo") or "").strip():
            codigo_lookup[codigo] = row

    componentes_qtd = []
    nao_encontrados = list(erros_formato) + nao_encontrados_compostos

    def _buscar(nome_ativo, aceita):
        """Cascata de busca (ativo → componente → código). A DESCRIÇÃO (DESC ATIVO) não resolve nome nenhum (TASK-122). Retorna ("linhas", [rows]) | ("codigo", row) | None."""
        linhas = [r for r in orcamento_dict.get(nome_ativo, []) if aceita(r)]  # Passo 1: ATIVO (e apelidos)
        if not linhas and nome_ativo in componente_dict:                      # Passo 2: COMPONENTE exato
            linhas = [r for r in componente_dict[nome_ativo] if aceita(r)]
        if linhas:
            return ("linhas", linhas)
        if nome_ativo in codigo_lookup and aceita(codigo_lookup[nome_ativo]):  # Passo 3: CÓDIGO direto
            return ("codigo", codigo_lookup[nome_ativo])
        return None

    def _processar_um(nome_ativo, av, rotulo, params=None):
        """Resolve UMA chave do índice (cascata completa). Retorna (achou, dica_de_linha_viva_morta|None)."""
        origem_req = av.get("origem", "").upper()
        operacao_req = av["operacao"]

        def _matches_origem(row):
            row_origem = (row.get("origem") or "").strip().upper()
            return not row_origem or row_origem == origem_req

        def _aceita(row):                       # origem + linha viva/morta (TASK-078)
            return _matches_origem(row) and passa_lv(row.get("lv"), operacao_req)

        achado = _buscar(nome_ativo, _aceita)
        if achado is None:
            if _buscar(nome_ativo, _matches_origem) is not None:
                # existe na base, mas só com o outro tipo de linha: dica para quem corrige o orçamento
                return False, f"só existe para linha {'morta' if operacao_viva(operacao_req) else 'viva'}"
            return False, None

        if achado[0] == "codigo":
            row_clone = dict(achado[1])
            row_clone["fator_i"] = 1.0
            row_clone["fator_r"] = 1.0
            row_clone["arred"] = "NORMAL"                                   # código direto: fatores e arredondamento neutros
            row_clone["formula_i"] = row_clone["formula_r"] = ""
            componentes_qtd.append({"qtd": av["qtd"], "operacao": av["operacao"], "row": row_clone, "params": params or {}, "ent": av.get("_ent")})
            return True, None

        linhas_ativo = achado[1]
        # Pega o COMPONENTE do ativo: o do primeiro match que tiver (a linha de declaração "N3_2, N32" pode vir SEM componente, com os itens logo abaixo
        # trazendo-o — antes o cálculo olhava só a primeira linha e devolvia tudo vazio, sem erro nem aviso)
        componente = next((c for c in ((r.get("componente") or "").strip().upper() for r in linhas_ativo) if c), "")
        if not componente:
            return True, None

        # Agora busca TODOS os códigos desse componente filtrados pela origem e pelo tipo de linha
        # Para cada código, garante que a row escolhida tem mdo preenchido (se existir)
        linhas_componente = [r for r in componente_dict.get(componente, []) if _aceita(r)]

        # Agrupa linhas por codigo, priorizando as que têm mdo não-vazio
        melhor_row_por_codigo = {}
        for row in linhas_componente:
            codigo = row["codigo"]
            mdo_row = (row.get("mdo") or "").strip()
            if codigo not in melhor_row_por_codigo:
                melhor_row_por_codigo[codigo] = row
            elif mdo_row and not (melhor_row_por_codigo[codigo].get("mdo") or "").strip():
                # Substitui por essa que tem mdo preenchido
                melhor_row_por_codigo[codigo] = row

        for codigo, row in melhor_row_por_codigo.items():
            componentes_qtd.append({
                "qtd":      av["qtd"],
                "operacao": av["operacao"],
                "row":      row,
                "params":   params or {},                                  # TASK-109: parâmetros do pedido (para a fórmula do fator)
                "ent":      av.get("_ent"),                                # TASK-256: ativo do pedido que gerou o item
            })
        return True, None

    fila, posicao = list(ativos_qtd), 0                    # TASK-134: o grupo que CHAMA ativos acrescenta itens à fila
    while posicao < len(fila):
        av = fila[posicao]
        posicao += 1
        if av.get("_nivel", 0) > 10:
            avisos.append(f"{av['ativo']}: cadeia de ativos chamados funda demais (ciclo?): não foi calculado.")
            continue
        nome_ativo = av["ativo"]
        base = nome_base(nome_ativo)
        nome_ativo = sem_colchetes(nome_ativo)             # TASK-108: [S336,4] procura "S336,4" (o nome literal da base)

        if base in assinaturas or "(" in nome_ativo:
            # TASK-079: ativo com parâmetros → grupo comum + grupos que valem para os parâmetros pedidos
            pedido = resolver_pedido(nome_ativo, assinaturas, valores_obra)
            _avisos_do_pedido(avisos, pedido)
            if pedido["erros"]:
                nao_encontrados.append(f"{nome_ativo} ({'; '.join(pedido['erros'])})")
                continue
            if pedido["faltando"] and not _removendo(av):                  # TASK-247: R e *R não avisam parâmetro faltando
                sig = assinaturas[base]
                avisos.append(
                    f"{pedido['texto']}: faltou informar " + "; ".join(f"{n} ({', '.join(sig['valores'].get(n, []))})" for n in pedido["faltando"])
                    + f" — calculado só o que não depende disso. Ex.: {base}({','.join(sig['padroes'].get(n) or sig['valores'].get(n, ['?'])[0] for n in sig['nomes'])})."
                )
            chaves = [base] if orcamento_dict.get(base) else []
            chaves += [k for k, params in grupos_param.get(base, {}).items() if linha_vale(params, pedido["params"])]
            achou, dica = False, None
            for chave in chaves:
                ok, d = _processar_um(chave, av, pedido["texto"], pedido["params"])
                achou = achou or ok
                dica = dica or d
            chamados = [g for g in compostos_de_grupo.get(base, []) if linha_vale(g["restricoes"], pedido["params"])]
            if chamados:                                   # TASK-134: CHAVE_FACA(cabo=%S04%):=TERM(cabo) — os itens entram no cálculo (o nome do parâmetro vira o valor pedido)
                achou = True
                valores = _valores_por_nome(assinaturas[base]["nomes"], pedido["params"])
                nivel = av.get("_nivel", 0) + 1
                for g in chamados:
                    for it in g["itens"]:
                        texto, faltando = substituir_variaveis(it["ativo"], valores)
                        if faltando:
                            if not _removendo(av):
                                avisos.append(f"{pedido['texto']}: o item {it['ativo']} não foi calculado (faltou informar {', '.join(faltando)}).")
                            continue
                        fila.extend(_expandir_compostos([dict(av, ativo=texto, qtd=av["qtd"] * it["qtd"])], compostos, avisos, formais=compostos_formais, assinaturas=assinaturas,
                                                        nao_encontrados=nao_encontrados, nivel0=nivel, obra=valores_obra))
            if not achou:
                nao_encontrados.append(f"{nome_ativo} ({dica or 'variante não cadastrada'})")
            continue

        achou, dica = _processar_um(nome_ativo, av, nome_ativo)
        if not achou:
            nao_encontrados.append(f"{nome_ativo} ({dica})" if dica else nome_ativo)

    # ── 4. Soma I e Soma R por CÓDIGO (equivalente ao SOMASE do Excel) ───────
    codigos = {}
    for c in componentes_qtd:
        verificar_prazo()
        row     = c["row"]
        codigo  = row["codigo"]
        # MDO: da linha, ou fallback pelo código — nunca fica vazio (usa "-" se não achar em lugar nenhum)
        fallback_mdo = codigo_lookup.get(codigo, {}).get("mdo", "")
        mdo     = (row.get("mdo") or "").strip() or (fallback_mdo or "").strip() or "-"
        key     = (codigo, mdo)
        is_inst = c["operacao"] in ("I", "*I")
        fator_i = _fator_do_uso(row, "i", c.get("params"), avisos)
        fator_r = _fator_do_uso(row, "r", c.get("params"), avisos)
        if key not in codigos:
            codigos[key] = {
                "mdo":       mdo,
                "codigo":    codigo,
                "desc_codigo": row.get("desc_codigo", ""),
                "filtro":    row.get("filtro", ""),
                "soma_i":    0.0,
                "soma_r":    0.0,
            }
        arred = row.get("arred")                                                # TASK-107: arredonda a quantidade de CADA uso da linha (NORMAL = não arredonda)
        qtd_uso = aplicar_arred(c["qtd"] * (fator_i if is_inst else fator_r), arred)
        codigos[key]["soma_i" if is_inst else "soma_r"] += qtd_uso
        if com_entidades and c.get("ent") is not None and qtd_uso:
            entidades[c["ent"]].setdefault("filtro", row.get("filtro") or "")
            itens_ent = entidades[c["ent"]]["itens"]
            k_ent = (codigo, mdo, "I" if is_inst else "R")
            itens_ent[k_ent] = itens_ent.get(k_ent, 0.0) + qtd_uso

    # ── 5. Montar resultado com uma linha por operação presente ──────────────
    resultado = []
    for key in codigos.keys():
        v = codigos[key]
        if v["soma_i"] > 0:
            resultado.append({"operacao": "I", "mdo": v["mdo"], "codigo": v["codigo"],
                               "desc_codigo": v["desc_codigo"], "filtro": v["filtro"], "total": round(v["soma_i"], 2)})
        if v["soma_r"] > 0:
            resultado.append({"operacao": "R", "mdo": v["mdo"], "codigo": v["codigo"],
                               "desc_codigo": v["desc_codigo"], "filtro": v["filtro"], "total": round(v["soma_r"], 2)})

    def get_mdo_rank(mdo_val):
        m = (mdo_val or "").strip().upper()
        # Vazio ou '-' = MAO-DE-OBRA (padrão), rank 1
        if m in ("", "-", "MAO-DE-OBRA", "MÃO-DE-OBRA", "MAO DE OBRA"):
            return 1
        elif m == "MATERIAL":
            return 2
        return 3

    # Ordenar: MDO explícito (MAO-DE-OBRA = 1 < MATERIAL = 2), Operação A-Z (I < R), Descrição A-Z
    resultado.sort(key=lambda x: (get_mdo_rank(x["mdo"]), x["operacao"], x["desc_codigo"].upper()))

    saida = {"resultado": resultado, "nao_encontrados": list(set(nao_encontrados))}
    if com_entidades:
        for e in entidades:
            e["itens"] = [{"codigo": k[0], "mdo": k[1], "operacao": k[2], "qtd": round(v, 6)} for k, v in e["itens"].items()]
        saida["entidades"] = entidades
    if avisos:
        saida["avisos"] = list(dict.fromkeys(avisos))
    return saida
