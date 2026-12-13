"""
services/mcp_orcacore/nucleo.py — As ferramentas do agente de orçamento como funções Python (TASK-312/313/314).

Camada fina sobre o que o OrçaCore já tem: as obras salvas (routers/obras), o contexto do projeto e o porte fiel da Totalizadora
(services/autonomo), o cálculo (`processar_calculo`), a validação da tela, a cava em rocha e o "Conferir com a ICP" (`preencher_icp`).
Nenhuma regra de orçamento é reescrita aqui; nada aqui é importado pelo resto do OrçaCore.

Leitura: sempre disponível. Escrita (TASK-313): só com ORCACORE_MCP_ESCRITA=1, só na obra do próprio usuário, no máximo LIMITE_LINHAS
linhas por chamada, sempre com a versão anterior guardada (`desfazer`). Nunca altera a base, a vinculação ou a configuração do projeto,
e nunca envia nada para fora (a exportação só grava arquivos numa pasta local).

As respostas são resumos: o agente pede o detalhe com outra chamada (`detalhar_resultado`, `abrir_obra` com limite maior).
"""
import json
import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime

LIMITE_LINHAS = 10                 # linhas alteradas por chamada de escrita
LIMITE_LISTA = 400                 # linhas devolvidas por abrir_obra (o agente pede mais com `limite`)
OPERACOES = ("I", "R", "M", "F", "*I", "*R", "*M")
_RAIZ = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
MANUAL = os.path.join(_RAIZ, "data", "mcp", "manual_agente.md")                 # parte comum a todos os projetos
PASTA_PROJETOS = os.path.join(_RAIZ, "data", "mcp", "projetos")                  # TASK-315: <código>.md = o que vale só naquele projeto


class ErroMCP(ValueError):
    """Pedido recusado com uma mensagem em português para o agente (vira o erro da ferramenta)."""


@dataclass
class Sessao:
    """Quem está usando o agente (o mesmo usuário do OrçaCore) e o projeto (código) em que ele trabalha."""
    user: dict
    projeto: str
    _ctx: dict = field(default_factory=dict, repr=False)

    @property
    def uid(self):
        return (self.user or {}).get("user_id")


class Fonte:
    """De onde vêm os dados — a do OrçaCore por padrão; os testes trocam por uma falsa."""

    def contexto(self, projeto_codigo, user_id):
        from services.autonomo.pipeline import carregar_contexto
        return carregar_contexto(projeto_codigo, user_id)

    def base_validacao(self):
        from services.sync_service import get_merged_orcamento
        return get_merged_orcamento(None)            # TASK-123: a validação da tela confere com a base oficial

    def listar(self, user, projeto):
        from routers.obras import listar_visiveis
        return listar_visiveis(user, projeto)

    def buscar(self, user, obra_id, projeto):
        from routers.obras import buscar_obra
        return buscar_obra(user, obra_id, projeto)

    def dono(self, obra_id):
        from routers.obras import _existente
        existe, dono, _publica, _tipo = _existente(obra_id)
        return existe, dono

    def gravar(self, user, registro):
        from routers.obras import gravar_obra
        gravar_obra(user, registro)

    def postes(self, projeto):
        from routers.vinculacao_config import postes_do_projeto
        return postes_do_projeto(projeto)

    def perfil(self, projeto):
        from routers.vinculacao_config import perfil_do_projeto
        return perfil_do_projeto(projeto)

    def nomes_relatorio(self, projeto):
        from routers.vinculacao_config import nomes_relatorio_do_projeto
        return nomes_relatorio_do_projeto(projeto)

    def cava(self, projeto):
        from services import cava_rocha
        return cava_rocha.dados_do_projeto(projeto)


FONTE = Fonte()


# ── utilidades ───────────────────────────────────────────────────────────────────────────────────────
def _norm(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", t).strip().upper()


def escrita_ligada() -> bool:
    return str(os.environ.get("ORCACORE_MCP_ESCRITA", "")).strip().lower() in ("1", "sim", "true", "yes")


def _exigir_escrita():
    if not escrita_ligada():
        raise ErroMCP("As ferramentas de escrita estão desligadas (etapa 1, só leitura). Para ligar, configure ORCACORE_MCP_ESCRITA=1 no servidor MCP.")


def _ctx(s: Sessao, fonte: Fonte):
    chave = (s.projeto, s.uid)
    if chave not in s._ctx:
        s._ctx[chave] = fonte.contexto(s.projeto, s.uid)
    return s._ctx[chave]


def _snap(obra) -> dict:
    try:
        snap = json.loads(obra.get("dados_json") or "{}") if isinstance(obra.get("dados_json"), str) else (obra.get("dados_json") or {})
    except ValueError:
        raise ErroMCP("Os dados desta obra estão corrompidos (JSON inválido).")
    if not isinstance(snap, dict):
        raise ErroMCP("Os dados desta obra não têm o formato esperado.")
    for t in ("cabos", "outros"):
        if not isinstance(snap.get(t), dict) or not isinstance(snap[t].get("data"), list):
            snap[t] = {"bodyId": f"body-{t}", "data": []}
    return snap


def _id(tabela, i) -> str:
    return ("C" if tabela == "cabos" else "O") + str(i + 1)


def _local(id_linha):
    m = re.fullmatch(r"\s*([CcOo])\s*(\d+)\s*", str(id_linha or ""))
    if not m or int(m.group(2)) < 1:
        raise ErroMCP(f"Id de linha inválido: '{id_linha}'. Use C<n> (Cabos) ou O<n> (Demais Ativos), como em abrir_obra.")
    return ("cabos" if m.group(1).upper() == "C" else "outros"), int(m.group(2)) - 1


def _linha_txt(r) -> dict:
    return {"operacao": str((r or {}).get("operacao") or ""), "ativo": str((r or {}).get("ativo") or "")}


def _obra(s: Sessao, obra_ref, fonte: Fonte) -> dict:
    """A obra pelo id; se não achar, pelo nome (trecho único entre as obras visíveis)."""
    ref = str(obra_ref or "").strip()
    if not ref:
        raise ErroMCP("Informe a obra (id ou parte do nome; veja listar_obras).")
    obra = fonte.buscar(s.user, ref, s.projeto)
    if obra:
        return obra
    alvo = _norm(ref)
    achadas = [o for o in fonte.listar(s.user, s.projeto) if alvo and alvo in _norm(o.get("nome"))]
    if len(achadas) == 1:
        obra = fonte.buscar(s.user, achadas[0]["id"], s.projeto)
        if obra:
            return obra
    if len(achadas) > 1:
        raise ErroMCP(f"'{ref}' combina com {len(achadas)} obras: " + "; ".join(f"{o['id']} ({o['nome']})" for o in achadas[:10]))
    raise ErroMCP(f"Obra '{ref}' não encontrada entre as obras visíveis no projeto {s.projeto}.")


def _params_obra(municipio=None, bairro=None, snap=None) -> dict:
    """OBRA.* do cálculo: o que o agente informou; na falta, o que a obra guarda (bloco `projeto_trabalho.sap` do .obra, quando existe)."""
    sap = ((snap or {}).get("projeto_trabalho") or {}).get("sap") if isinstance((snap or {}).get("projeto_trabalho"), dict) else None
    sap = sap if isinstance(sap, dict) else {}
    saida = {k: str(v).strip() for k, v in sap.items() if k in ("municipio", "bairro", "utd", "utep") and str(v or "").strip()}
    if municipio:
        saida["municipio"] = str(municipio).strip()
    if bairro:
        saida["bairro"] = str(bairro).strip()
    return saida


def _calcular(s: Sessao, cabos, outros, obra_params, fonte: Fonte, com_entidades=False) -> dict:
    """Totalizadora (porte fiel da tela) + cálculo, como o Montar Orçamento."""
    from services.autonomo.pipeline import _cfg_vinculo
    from services.autonomo.totalizadora import montar_totalizadora, normalizar_para_json, payload_calculo
    from services.autonomo.vinculacao import itens_vinculo_para_totalizadora
    from services.orcamento_calc import processar_calculo
    ctx = _ctx(s, fonte)
    tot = montar_totalizadora(cabos, outros, ctx.regras_conversao, ctx.base_orcamento, ctx.projeto_nome,
                              itens_vinculo=itens_vinculo_para_totalizadora(cabos, outros), cfg_vinculo=_cfg_vinculo(ctx), obra=obra_params or None)
    payload = payload_calculo(tot)
    calc = processar_calculo(payload["cabos"], payload["outros"], ctx.projeto_nome, ctx.base_orcamento, obra=obra_params or None,
                             convencao_postes=fonte.postes(ctx.projeto_nome), perfil_exportacao=fonte.perfil(ctx.projeto_nome), com_entidades=com_entidades)
    return {"payload": payload, "calc": calc, "totalizadora": normalizar_para_json(tot), "ctx": ctx}


def _listas_sap(resultado) -> dict:
    """ODI (instalação) e ODD (retirada) como a tela do Resultado: uma linha por (MDO, código), quantidade somada."""
    saida = {"odi": {}, "odd": {}}
    for r in resultado or []:
        lista = "odd" if r.get("operacao") == "R" else "odi"
        chave = (str(r.get("mdo") or ""), str(r.get("codigo") or ""))
        item = saida[lista].setdefault(chave, {"mdo": chave[0], "codigo": chave[1], "desc": str(r.get("desc_codigo") or ""), "qtd": 0.0})
        item["qtd"] += float(r.get("total") or 0)
    return {k: [dict(v, qtd=round(v["qtd"], 4)) for v in d.values() if v["codigo"]] for k, d in saida.items()}


def _eh_mdo(mdo) -> bool:
    return "OBRA" in _norm(mdo) or _norm(mdo).startswith("MDO")


# ── leitura (TASK-312) ───────────────────────────────────────────────────────────────────────────────
def listar_obras(s: Sessao, filtro: str = "", limite: int = 30, fonte: Fonte = FONTE) -> dict:
    alvo = _norm(filtro)
    obras = [o for o in fonte.listar(s.user, s.projeto) if not alvo or alvo in _norm(o.get("nome")) or alvo in _norm(o.get("id"))]
    return {"projeto": s.projeto, "total": len(obras),
            "obras": [{"id": o.get("id"), "nome": o.get("nome"), "data": o.get("data"), "minha": bool(o.get("minha", True))} for o in obras[:max(1, limite)]]}


def abrir_obra(s: Sessao, obra: str, limite: int = LIMITE_LISTA, fonte: Fonte = FONTE) -> dict:
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    tabelas = {}
    for t in ("cabos", "outros"):
        linhas = snap[t]["data"]
        tabelas[t] = [dict(id=_id(t, i), **_linha_txt(r)) for i, r in enumerate(linhas)][:max(1, limite)]
    return {"id": o.get("id"), "nome": o.get("nome"), "data": o.get("data"), "minha": bool(o.get("minha", True)),
            "dados_do_projeto": _params_obra(snap=snap), "total_cabos": len(snap["cabos"]["data"]), "total_outros": len(snap["outros"]["data"]),
            "cabos": tabelas["cabos"], "outros": tabelas["outros"]}


def validar_obra(s: Sessao, obra: str, limite: int = 60, fonte: Fonte = FONTE) -> dict:
    """Os mesmos avisos da tela: linhas (C1/O1), regras do projeto, vínculo cabo↔estrutura e parâmetros da base."""
    from services.autonomo.pipeline import _achados_vinculo
    from services.regras_dominio import avaliar
    from services.validacao_planilhas import resumir, validar_base, validar_planilhas
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    cabos = [dict(r, id=_id("cabos", i)) for i, r in enumerate(snap["cabos"]["data"])]
    outros = [dict(r, id=_id("outros", i)) for i, r in enumerate(snap["outros"]["data"])]
    ctx = _ctx(s, fonte)
    base = fonte.base_validacao()
    achados = validar_planilhas(cabos, outros, base, ctx.projeto_nome) + avaliar(ctx.regras_dominio, cabos, outros, ctx.grupos)
    try:
        achados += _achados_vinculo(ctx, snap["cabos"]["data"], snap["outros"]["data"])
    except Exception:  # noqa: BLE001 — o vínculo é um extra da validação
        pass
    calc = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], _params_obra(snap=snap), fonte)
    try:
        achados += validar_base(calc["payload"]["cabos"], calc["payload"]["outros"], ctx.projeto_nome, base)
    except Exception:  # noqa: BLE001
        pass
    itens = [{"severidade": a.get("severidade"), "linha": a.get("linha_id") or a.get("id") or "", "mensagem": a.get("mensagem")} for a in achados]
    return {"resumo": resumir(achados), "achados": itens[:max(1, limite)], "total": len(itens),
            "nao_encontrados": sorted(calc["calc"].get("nao_encontrados") or [])}


def calcular_orcamento(s: Sessao, obra: str, municipio: str = None, fonte: Fonte = FONTE) -> dict:
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    r = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], _params_obra(municipio, snap=snap), fonte)
    listas = _listas_sap(r["calc"]["resultado"])

    def resumo(lst):
        return {"linhas": len(lst), "materiais": sum(1 for x in lst if not _eh_mdo(x["mdo"])), "servicos": sum(1 for x in lst if _eh_mdo(x["mdo"]))}
    return {"obra": o.get("id"), "projeto": r["ctx"].projeto_nome, "odi": resumo(listas["odi"]), "odd": resumo(listas["odd"]),
            "nao_encontrados": sorted(r["calc"].get("nao_encontrados") or []),
            "dica": "Use detalhar_resultado(codigo=…) ou (ativo=…) para ver as linhas; comparar_com_icp para as diferenças com a ICP."}


def detalhar_resultado(s: Sessao, obra: str, codigo: str = None, ativo: str = None, lista: str = None, municipio: str = None,
                       limite: int = 80, fonte: Fonte = FONTE) -> dict:
    """As linhas do resultado de um código, ou o que um ativo (texto do pedido) gera; sem filtro, a lista ODI/ODD inteira (até `limite`)."""
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    obra_params = _params_obra(municipio, snap=snap)
    if ativo:
        from services.orcamento_calc import processar_calculo
        ctx = _ctx(s, fonte)
        saida = {}
        for op in ("I", "R"):
            c = processar_calculo([], [{"ativo": ativo, "operacao": op}], ctx.projeto_nome, ctx.base_orcamento, obra=obra_params or None,
                                  convencao_postes=fonte.postes(ctx.projeto_nome), perfil_exportacao=fonte.perfil(ctx.projeto_nome))
            saida[op] = [{"codigo": x["codigo"], "desc": x.get("desc_codigo"), "mdo": x.get("mdo"), "qtd": x.get("total")} for x in c["resultado"]]
            if c.get("nao_encontrados"):
                saida[f"nao_encontrados_{op}"] = sorted(c["nao_encontrados"])
        return {"ativo": ativo, "instalacao": saida["I"], "retirada": saida["R"],
                **{k: v for k, v in saida.items() if k.startswith("nao_encontrados")}}
    r = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], obra_params, fonte)
    listas = _listas_sap(r["calc"]["resultado"])
    escolhidas = [lista.lower()] if lista and lista.lower() in ("odi", "odd") else ["odi", "odd"]
    saida = {}
    for k in escolhidas:
        itens = listas[k]
        if codigo:
            itens = [x for x in itens if x["codigo"].upper() == str(codigo).strip().upper()]
        saida[k] = itens[:max(1, limite)]
    return saida


def consultar_ativo(s: Sessao, nome: str, limite: int = 80, fonte: Fonte = FONTE) -> dict:
    """Como a base do projeto define um ativo: o cadastro (parâmetros e apelidos) e as linhas de material/serviço com condição e fatores."""
    ctx = _ctx(s, fonte)
    proj = _norm(ctx.projeto_nome)
    alvo = _norm(nome).split("(")[0].strip()
    if not alvo:
        raise ErroMCP("Informe o nome do ativo.")
    linhas = [r for r in ctx.base_orcamento if _norm(r.get("projeto")) in (proj, "")]
    cadastro, base_nome = None, None
    for r in linhas:
        a = str(r.get("ativo") or "")
        if "=" in a.split("(")[0]:
            nome_base, resto = a.split("=", 1)
            apelidos = [_norm(x) for x in resto.split(",")[1:]]
            if _norm(nome_base) == alvo or alvo in apelidos:
                cadastro, base_nome = a, _norm(nome_base)
                break
    base_nome = base_nome or alvo
    regras = [r for r in linhas if _norm(r.get("ativo")) == base_nome or _norm(r.get("ativo")).startswith(base_nome + "(")]
    if not cadastro and not regras:
        raise ErroMCP(f"O ativo '{nome}' não está na base do projeto {ctx.projeto_nome}.")
    itens = [{"condicao": str(r.get("ativo")), "mdo": r.get("mdo"), "codigo": r.get("codigo"), "desc": r.get("desc_codigo"),
              "fator_i": r.get("formula_i") or r.get("fator_i"), "fator_r": r.get("formula_r") or r.get("fator_r"), "lv": r.get("lv"),
              "arred": r.get("arred")} for r in regras if not str(r.get("ativo") or "").split("(")[0].count("=")]
    return {"ativo": base_nome, "cadastro": cadastro, "linhas": itens[:max(1, limite)], "total_linhas": len(itens)}


def _cava(s: Sessao, snap, municipio, fonte: Fonte) -> dict:
    from services import cava_rocha as cr
    ctx = _ctx(s, fonte)
    dados = fonte.cava(ctx.projeto_nome)
    if not dados:
        return {"tem_cava": False, "mensagem": f"O projeto {ctx.projeto_nome} não tem a tabela de cava em rocha."}
    obra_params = _params_obra(municipio, snap=snap)
    loc = cr.resolver_localidade(obra_params, dados)
    ja = [_id("outros", i) for i, r in enumerate(snap["outros"]["data"]) if cr.eh_linha_cava((r or {}).get("ativo"), dados)]
    base = {"tem_cava": True, "municipio": obra_params.get("municipio") or "", "ativo": dados.get("ativo"), "linhas_cava_na_obra": ja}
    if not obra_params.get("municipio"):
        return dict(base, cavas=0, mensagem="Informe o município da nota (parâmetro municipio).")
    if not loc["localidade"]:
        return dict(base, cavas=0, mensagem=f"O município {obra_params['municipio']} não tem cava em rocha na ICP.")
    outros = [r for r in snap["outros"]["data"] if not cr.eh_linha_cava((r or {}).get("ativo"), dados)]
    calc = _calcular(s, snap["cabos"]["data"], outros, obra_params, fonte)
    tabela = [(l["localidade"], l["indice"]) for l in dados.get("localidades") or []]
    r = cr.calcular(loc["localidade"], cr.qtd_do_resultado(calc["calc"]["resultado"], dados), tabela, tuple(dados.get("contagem") or ()))
    inteiro = lambda x: int(x) if float(x).is_integer() else x  # noqa: E731
    return dict(base, localidade=loc["localidade"], indice=loc["indice"], f=inteiro(r["f"]), cavas=inteiro(r["cavas"]),
                linha=cr.linha_para_outros(r["cavas"], dados))


def prever_cava(s: Sessao, obra: str, municipio: str = None, fonte: Fonte = FONTE) -> dict:
    """Cavas em rocha que a ICP vai prever (mesma conta da ICP, pelo município da nota) e se a obra já tem a linha."""
    o = _obra(s, obra, fonte)
    return _cava(s, _snap(o), municipio, fonte)


def _cabecalho(o, obra_params, nota=None) -> dict:
    cab = {k: v for k, v in obra_params.items() if k in ("municipio", "bairro")}
    cab["nota"] = nota or o.get("nome") or ""
    return cab


def _preencher(s: Sessao, o, caminho_icp, municipio, fonte: Fonte, salvar: bool, nota=None):
    from services.icp_preencher import ErroICP, preencher_icp
    caminho = str(caminho_icp or "").strip().strip('"')
    if not caminho.lower().endswith(".xlsb") or not os.path.isfile(caminho):
        raise ErroMCP("Informe o caminho de uma planilha ICP .xlsb que exista neste computador (caminho_icp).")
    snap = _snap(o)
    obra_params = _params_obra(municipio, snap=snap)
    r = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], obra_params, fonte, com_entidades=True)
    listas = _listas_sap(r["calc"]["resultado"])
    with open(caminho, "rb") as f:
        conteudo = f.read()
    try:
        icp = preencher_icp(conteudo, r["calc"].get("entidades") or [], listas["odi"], listas["odd"], _cabecalho(o, obra_params, nota), salvar=salvar)
    except ErroICP as e:
        raise ErroMCP(f"A ICP não pôde ser preenchida: {e}")
    return icp, r, listas, obra_params


def comparar_com_icp(s: Sessao, obra: str, caminho_icp: str, municipio: str = None, limite: int = 80, fonte: Fonte = FONTE) -> dict:
    """O "Conferir com a ICP": as diferenças entre o orçamento e o que a ICP gera, com os ativos de origem. Não grava arquivo."""
    o = _obra(s, obra, fonte)
    icp, _r, _l, _p = _preencher(s, o, caminho_icp, municipio, fonte, salvar=False)
    difs = icp.get("diferencas") or []
    contagem = {t: sum(1 for d in difs if d.get("tipo") == t) for t in ("qtd_diferente", "so_na_icp", "so_no_orcacore", "linha_repetida")}
    return {"total": len(difs), "por_tipo": contagem, "diferencas": difs[:max(1, limite)], "avisos": (icp.get("avisos") or [])[:40]}


def _secoes(caminho) -> list:
    try:
        with open(caminho, encoding="utf-8") as f:
            texto = f.read()
    except OSError:
        return []
    return [("## " + p).strip() for p in re.split(r"(?m)^## ", texto)[1:]]


def _manual_do_projeto(projeto) -> str:
    """data/mcp/projetos/<código>.md — só código simples (letras, números, _ e -), nunca um caminho."""
    codigo = str(projeto or "").strip()
    return os.path.join(PASTA_PROJETOS, f"{codigo}.md") if re.fullmatch(r"[A-Za-z0-9_-]{1,40}", codigo) else ""


def decisoes_registradas(s: Sessao, tema: str = "") -> dict:
    """O que o agente deve seguir no projeto: o manual comum, o manual do projeto e os aprendizados APROVADOS do projeto (TASK-315).
    Com `tema`, só as seções que o citam. As propostas ainda não aprovadas vêm à parte, só como lembrete (não valem como regra)."""
    from services.mcp_orcacore import aprendizado
    comum = _secoes(MANUAL)
    caminho = _manual_do_projeto(s.projeto)
    do_projeto = _secoes(caminho) if caminho else []
    aprovados = [f"## Aprendizado {a['id']} — {a['tema']} (aprovado em {(a['decidido_em'] or '')[:10]})\n{a['texto']}"
                 for a in reversed(aprendizado.listar(s.projeto, "aprovado", limite=500))]
    secoes = comum + do_projeto + aprovados
    if tema:
        alvo = _norm(tema)
        secoes = [x for x in secoes if alvo in _norm(x)]
    pendentes = aprendizado.listar(s.projeto, "proposta", limite=50)
    return {"projeto": s.projeto, "secoes": secoes, "manual_do_projeto": bool(do_projeto), "aprendizados_aprovados": len(aprovados),
            "propostas_pendentes": [{"id": a["id"], "tema": a["tema"], "texto": a["texto"]} for a in pendentes]}


# ── aprendizado contínuo (TASK-315) ──────────────────────────────────────────────────────────────────
def registrar_aprendizado(s: Sessao, tema: str, texto: str, evidencia: str = "") -> dict:
    """Uma decisão nova do usuário vira PROPOSTA do projeto. Não vale como regra até ser aprovada."""
    from services.mcp_orcacore import aprendizado
    try:
        a = aprendizado.registrar(s.projeto, tema, texto, evidencia, autor=s.uid)
    except aprendizado.ErroAprendizado as e:
        raise ErroMCP(str(e))
    msg = "Já estava registrado." if a.pop("ja_existia") else "Registrado como proposta: vale só depois que o usuário aprovar."
    return dict(a, mensagem=msg)


def listar_aprendizados(s: Sessao, status: str = None) -> dict:
    from services.mcp_orcacore import aprendizado
    try:
        return {"projeto": s.projeto, "aprendizados": aprendizado.listar(s.projeto, status or None)}
    except aprendizado.ErroAprendizado as e:
        raise ErroMCP(str(e))


def decidir_aprendizado(s: Sessao, id_aprendizado: int, decisao: str, motivo: str = "") -> dict:
    """aprovar | rejeitar (uma proposta) · arquivar (um aprovado que deixou de valer). Só quando o usuário pedir."""
    from services.mcp_orcacore import aprendizado
    try:
        return aprendizado.decidir(s.projeto, id_aprendizado, decisao, motivo, por=s.uid)
    except (aprendizado.ErroAprendizado, ValueError, TypeError) as e:
        raise ErroMCP(str(e))


# ── escrita (TASK-313) ───────────────────────────────────────────────────────────────────────────────
def _obra_para_escrita(s: Sessao, obra, fonte: Fonte):
    _exigir_escrita()
    o = _obra(s, obra, fonte)
    existe, dono = fonte.dono(o["id"])
    if existe and dono != s.uid:
        raise ErroMCP("Esta obra é de outro usuário: o agente só altera obras suas. Salve uma cópia no OrçaCore e use a cópia.")
    if o.get("tipo") == "modelo":
        raise ErroMCP("Esta é uma obra-modelo: o agente não altera modelos.")
    return o, _snap(o)


def _gravar(s: Sessao, o, snap, descricao: str, fonte: Fonte) -> None:
    from services.autonomo.montagem import recalcular_qtd_ativos
    from services.mcp_orcacore import historico
    recalcular_qtd_ativos(snap["cabos"]["data"])
    try:
        calc = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], _params_obra(snap=snap), fonte)
        snap["totalizadora"] = {"bodyId": "body-totalizadora", "data": calc["totalizadora"]}
    except Exception:  # noqa: BLE001 — a tela refaz a Totalizadora ao montar; a gravação não depende dela
        pass
    historico.guardar(o["id"], s.uid, descricao, o.get("dados_json") if isinstance(o.get("dados_json"), str) else json.dumps(o.get("dados_json") or {}))
    fonte.gravar(s.user, {"id": o["id"], "nome": o.get("nome") or o["id"], "data": datetime.now().strftime("%d/%m/%Y, %H:%M:%S"),
                          "dados_json": json.dumps(snap, ensure_ascii=False), "projeto": o.get("projeto") or s.projeto,
                          "publica": bool(o.get("publica")), "tipo": "obra"})


def _linha_nova(tabela, operacao, ativo) -> dict:
    op = str(operacao or "").strip().upper()
    if op not in OPERACOES:
        raise ErroMCP(f"Operação '{operacao}' inválida. Use uma de: {', '.join(OPERACOES)}.")
    texto = str(ativo or "").strip()
    if not texto:
        raise ErroMCP("O ativo da linha está vazio.")
    if len(texto) > 300:
        raise ErroMCP("Ativo longo demais (máximo 300 caracteres).")
    linha = {"operacao": op, "ativo": texto, "texto": "AGENTE (MCP)"}
    if tabela == "outros":
        linha["entidade"] = "0"
    return linha


def adicionar_linhas(s: Sessao, obra: str, tabela: str, linhas: list, fonte: Fonte = FONTE) -> dict:
    t = {"cabos": "cabos", "c": "cabos", "outros": "outros", "o": "outros", "demais ativos": "outros"}.get(_norm(tabela).lower())
    if not t:
        raise ErroMCP("tabela: 'cabos' ou 'outros' (Demais Ativos).")
    if not isinstance(linhas, list) or not linhas:
        raise ErroMCP("Informe as linhas: [{operacao, ativo}].")
    if len(linhas) > LIMITE_LINHAS:
        raise ErroMCP(f"No máximo {LIMITE_LINHAS} linhas por chamada.")
    novas = [_linha_nova(t, (x or {}).get("operacao"), (x or {}).get("ativo")) for x in linhas]
    o, snap = _obra_para_escrita(s, obra, fonte)
    inicio = len(snap[t]["data"])
    snap[t]["data"].extend(novas)
    _gravar(s, o, snap, f"adicionar {len(novas)} linha(s) em {t}", fonte)
    return {"obra": o["id"], "adicionadas": [dict(id=_id(t, inicio + i), **_linha_txt(r)) for i, r in enumerate(novas)],
            "desfazer": "desfazer(obra) volta a obra para antes desta chamada."}


def editar_linha(s: Sessao, obra: str, id_linha: str, ativo: str = None, operacao: str = None, fonte: Fonte = FONTE) -> dict:
    if ativo is None and operacao is None:
        raise ErroMCP("Informe o novo ativo e/ou a nova operação.")
    t, i = _local(id_linha)
    o, snap = _obra_para_escrita(s, obra, fonte)
    if i >= len(snap[t]["data"]):
        raise ErroMCP(f"A linha {id_linha} não existe (a tabela tem {len(snap[t]['data'])} linhas).")
    antes = _linha_txt(snap[t]["data"][i])
    nova = _linha_nova(t, operacao if operacao is not None else antes["operacao"], ativo if ativo is not None else antes["ativo"])
    linha = dict(snap[t]["data"][i] or {})
    linha["operacao"], linha["ativo"] = nova["operacao"], nova["ativo"]
    snap[t]["data"][i] = linha
    _gravar(s, o, snap, f"editar {_id(t, i)}", fonte)
    return {"obra": o["id"], "linha": _id(t, i), "antes": antes, "depois": _linha_txt(linha)}


def remover_linhas(s: Sessao, obra: str, ids: list, fonte: Fonte = FONTE) -> dict:
    if not isinstance(ids, list) or not ids:
        raise ErroMCP("Informe os ids das linhas (C<n>/O<n>).")
    if len(ids) > LIMITE_LINHAS:
        raise ErroMCP(f"No máximo {LIMITE_LINHAS} linhas por chamada.")
    alvos = sorted({_local(x) for x in ids}, key=lambda p: (p[0], -p[1]))
    o, snap = _obra_para_escrita(s, obra, fonte)
    for t, i in alvos:
        if i >= len(snap[t]["data"]):
            raise ErroMCP(f"A linha {_id(t, i)} não existe (a tabela {t} tem {len(snap[t]['data'])} linhas).")
    removidas = []
    for t, i in alvos:
        removidas.append(dict(id=_id(t, i), **_linha_txt(snap[t]["data"].pop(i))))
    _gravar(s, o, snap, f"remover {len(removidas)} linha(s)", fonte)
    return {"obra": o["id"], "removidas": removidas, "aviso": "Os ids das linhas seguintes mudaram; chame abrir_obra de novo antes de outra edição."}


def lancar_cava(s: Sessao, obra: str, municipio: str = None, fonte: Fonte = FONTE) -> dict:
    """Escreve (ou atualiza) a linha da cava em rocha em Demais Ativos, como o botão «Lançar em Outros» do modal."""
    from services import cava_rocha as cr
    o, snap = _obra_para_escrita(s, obra, fonte)
    prev = _cava(s, snap, municipio, fonte)
    if not prev.get("tem_cava"):
        raise ErroMCP(prev.get("mensagem") or "Projeto sem cava em rocha.")
    if not prev.get("municipio"):
        raise ErroMCP(prev["mensagem"])
    dados = fonte.cava(_ctx(s, fonte).projeto_nome)
    antes = [_linha_txt(r) for r in snap["outros"]["data"] if cr.eh_linha_cava((r or {}).get("ativo"), dados)]
    snap["outros"]["data"] = [r for r in snap["outros"]["data"] if not cr.eh_linha_cava((r or {}).get("ativo"), dados)]
    if prev.get("linha"):
        snap["outros"]["data"].append(_linha_nova("outros", "I", prev["linha"]))
    if not antes and not prev.get("linha"):
        return {"obra": o["id"], "cavas": 0, "mensagem": prev.get("mensagem") or "Nenhuma cava prevista; nada a lançar."}
    _gravar(s, o, snap, f"lançar cava ({prev.get('cavas', 0)})", fonte)
    return {"obra": o["id"], "cavas": prev.get("cavas", 0), "municipio": prev["municipio"], "linha": prev.get("linha") or "", "removidas": antes}


def desfazer(s: Sessao, obra: str, fonte: Fonte = FONTE) -> dict:
    from services.mcp_orcacore import historico
    o, _snap_atual = _obra_para_escrita(s, obra, fonte)
    ultimo = historico.ultimo(o["id"], s.uid)
    if not ultimo:
        raise ErroMCP("Não há alteração do agente para desfazer nesta obra.")
    id_, descricao, dados_json, criado = ultimo
    fonte.gravar(s.user, {"id": o["id"], "nome": o.get("nome") or o["id"], "data": datetime.now().strftime("%d/%m/%Y, %H:%M:%S"),
                          "dados_json": dados_json, "projeto": o.get("projeto") or s.projeto, "publica": bool(o.get("publica")), "tipo": "obra"})
    historico.remover(id_)
    return {"obra": o["id"], "desfeito": descricao, "de": criado}


def _arquivo_livre(pasta, nome) -> str:
    nome = re.sub(r"[^A-Za-z0-9_. -]+", "_", nome).strip() or "ORCAMENTO"
    caminho = os.path.join(pasta, nome)
    raiz, ext = os.path.splitext(caminho)
    n = 2
    while os.path.exists(caminho):
        caminho = f"{raiz} ({n}){ext}"
        n += 1
    return caminho


def exportar(s: Sessao, obra: str, pasta: str, caminho_icp: str = None, municipio: str = None, nota: str = None, fonte: Fonte = FONTE) -> dict:
    """Grava numa pasta LOCAL o relatório de orçamento (.xlsx detalhado) e, com `caminho_icp`, a ICP preenchida (.xlsb). Nunca envia nada."""
    from services.exportar_relatorio_xlsx import gerar_relatorio_xlsx
    _exigir_escrita()
    destino = os.path.abspath(str(pasta or "").strip().strip('"'))
    if not pasta or not os.path.isdir(destino):
        raise ErroMCP("Informe uma pasta que exista neste computador (pasta).")
    o = _obra(s, obra, fonte)
    base_nome = "NOTA_" + (re.sub(r"[^A-Za-z0-9_.-]+", "_", str(nota or o.get("nome") or "EXPORT")).strip("._-")[:80] or "EXPORT")
    arquivos, mudancas = [], []
    if caminho_icp:
        icp, r, listas, obra_params = _preencher(s, o, caminho_icp, municipio, fonte, salvar=True, nota=nota)
        mudancas = icp.get("mudancas") or []
        cam = _arquivo_livre(destino, f"{base_nome}_ICP.xlsb")
        with open(cam, "wb") as f:
            f.write(icp["arquivo"])
        arquivos.append(cam)
    else:
        snap = _snap(o)
        obra_params = _params_obra(municipio, snap=snap)
        r = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], obra_params, fonte, com_entidades=True)
        listas = _listas_sap(r["calc"]["resultado"])
    snap = _snap(o)
    tabelas = {t: [_linha_txt(x) for x in snap[t]["data"] if str((x or {}).get("ativo") or "").strip()] for t in ("cabos", "outros")}
    proj = r["ctx"].projeto_nome
    rel = gerar_relatorio_xlsx(listas["odi"], listas["odd"], _cabecalho(o, obra_params, nota), r["calc"], fonte.perfil(proj), tabelas=tabelas,
                               convencao_postes=fonte.postes(proj), base=r["ctx"].base_orcamento, projeto=proj, nomes=fonte.nomes_relatorio(proj),
                               mudancas_icp=mudancas)
    cam = _arquivo_livre(destino, f"{base_nome}_RELATORIO_ORCAMENTO.xlsx")
    with open(cam, "wb") as f:
        f.write(rel)
    arquivos.append(cam)
    return {"obra": o["id"], "arquivos": arquivos, "mudancas_icp": len(mudancas)}
