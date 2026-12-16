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
import time
import json
import logging
import os
import re
import threading
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime

logger = logging.getLogger("orcacore.mcp")

LIMITE_LINHAS = 10                 # linhas alteradas por chamada de escrita
LIMITE_EDICOES = 60                # TASK-326: edições/vínculos por chamada em lote (editar_linhas, vincular_varios)
_TRAVA_ESCRITA = threading.RLock()  # TASK-326: escritas uma de cada vez (chamadas paralelas do agente perdiam alterações: ler-alterar-gravar)


def _serializado(f):
    import functools

    @functools.wraps(f)
    def envolto(*a, **k):
        with _TRAVA_ESCRITA:
            return f(*a, **k)
    return envolto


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


OBRA_TELA = "tela"
APELIDOS_TELA = {"tela", "aberta", "obra aberta", "obra da tela", "na tela", "resumo"}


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
        if obra_id == OBRA_TELA:                     # TASK-324: a obra aberta no Resumo (com o que ainda não foi salvo)
            from services import tela_obra
            try:
                return tela_obra.obra(user["user_id"], projeto)
            except tela_obra.ErroTela as e:
                raise ErroMCP(str(e))
        from routers.obras import buscar_obra
        return buscar_obra(user, obra_id, projeto)

    def dono(self, obra_id):
        if obra_id == OBRA_TELA:
            return False, None
        from routers.obras import _existente
        existe, dono, _publica, _tipo = _existente(obra_id)
        return existe, dono

    def gravar(self, user, registro):
        if registro.get("id") == OBRA_TELA:          # TASK-324: vai para a tela (aplicada em ≤ 2 s, com Ctrl+Z); não grava a obra salva
            from services import tela_obra
            try:
                tela_obra.agendar(user["user_id"], registro["dados_json"])
            except tela_obra.ErroTela as e:
                raise ErroMCP(str(e))
            return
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

    def vinculo_config(self, projeto_codigo):
        """(config efetiva normalizada, origem) da vinculação do projeto — TASK-319."""
        from routers.vinculacao_config import obter_config_com_origem
        return obter_config_com_origem(projeto_codigo)

    def salvar_vinculo(self, projeto_codigo, cfg):
        from fastapi import HTTPException
        from routers.vinculacao_config import salvar_config
        try:
            salvar_config(projeto_codigo, cfg)
        except HTTPException as e:
            det = e.detail
            if e.status_code >= 500:
                raise ErroMCP(str(det))                                     # gravada no computador; a nuvem falhou (a mensagem diz isso)
            raise ErroMCP("A vinculação não foi gravada: " + ("; ".join(det.get("erros", [])) if isinstance(det, dict) else str(det)))

    def publicacao(self):
        """O módulo que publica um ativo na base oficial (local + nuvem, com versão anterior) — TASK-318."""
        try:
            from services.sync_service import sync_tabela_master_se_preciso
            sync_tabela_master_se_preciso()
        except Exception:                                                   # noqa: BLE001 — sem nuvem, usa a cópia local
            pass
        from services import publicar_ativo
        return publicar_ativo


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
    if _norm(ref) in {_norm(a) for a in APELIDOS_TELA}:
        ref = OBRA_TELA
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


def abrir_obra(s: Sessao, obra: str, limite: int = LIMITE_LISTA, fonte: Fonte = FONTE, compacto: bool = False) -> dict:
    """`compacto` (TASK-336): cada linha vira um texto «C1 I 3xA185P… 75 m» (≈ metade dos tokens)."""
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    tabelas = {}
    for t in ("cabos", "outros"):
        linhas = snap[t]["data"]
        if compacto:
            tabelas[t] = [f"{_id(t, i)} {_linha_txt(r)['operacao']} {_linha_txt(r)['ativo']}" for i, r in enumerate(linhas)][:max(1, limite)]
        else:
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
    eh_f = lambda r: str(r.get("operacao") or "").strip().upper() == "F"     # TASK-325: F = fictício (fora do orçamento), válido na tela
    cabos_v, outros_v = [r for r in cabos if not eh_f(r)], [r for r in outros if not eh_f(r)]
    achados = validar_planilhas(cabos_v, outros_v, base, ctx.projeto_nome) + avaliar(ctx.regras_dominio, cabos_v, outros_v, ctx.grupos)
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
    if o["id"] != OBRA_TELA:                       # TASK-326: a tela refaz a Totalizadora sozinha; pular o cálculo deixa a edição bem mais rápida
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
    if op == "F":                                                          # fictício: congelada, fora do orçamento e da validação (como a tela)
        linha["congelada"] = True
        linha["_congeladaPorF"] = True
    return linha


@_serializado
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


@_serializado
def criar_obra(s: Sessao, nome: str, copiar_de: str = None, linhas: list = None, municipio: str = None, bairro: str = None,
               fonte: Fonte = FONTE) -> dict:
    """Cria uma obra NOVA do usuário no projeto: vazia ou cópia das tabelas de outra obra visível (`copiar_de`), com até 10 linhas iniciais
    [{tabela: cabos|outros, operacao, ativo}] e o município/bairro dos dados do projeto (usados na cava e no título da ICP). Nada existente muda."""
    import secrets
    _exigir_escrita()
    nome = re.sub(r"\s+", " ", str(nome or "")).strip()[:120]
    if not nome:
        raise ErroMCP("Informe o nome da obra (ex.: o número da nota e a rua).")
    linhas = linhas or []
    if not isinstance(linhas, list) or len(linhas) > LIMITE_LINHAS:
        raise ErroMCP(f"No máximo {LIMITE_LINHAS} linhas iniciais; acrescente o resto com adicionar_linhas.")
    novas = []
    for x in linhas:
        t = {"cabos": "cabos", "c": "cabos", "outros": "outros", "o": "outros", "demais ativos": "outros"}.get(_norm((x or {}).get("tabela")).lower())
        if not t:
            raise ErroMCP("Cada linha inicial precisa de tabela 'cabos' ou 'outros'.")
        novas.append((t, _linha_nova(t, (x or {}).get("operacao"), (x or {}).get("ativo"))))
    if copiar_de:
        origem = _obra(s, copiar_de, fonte)
        snap = _snap(origem)
        snap = {k: snap[k] for k in ("cabos", "outros", "projeto_trabalho") if k in snap}
        if str(origem.get("tipo") or "obra") == "modelo":
            raise ErroMCP("Para partir de um modelo, use a tela do OrçaCore (o modelo tem perguntas a responder).")
    else:
        snap = {"cabos": {"bodyId": "body-cabos", "data": []}, "outros": {"bodyId": "body-outros", "data": []}}
    for t, linha in novas:
        snap[t]["data"].append(linha)
    if municipio or bairro:
        pt = snap.get("projeto_trabalho") if isinstance(snap.get("projeto_trabalho"), dict) else {}
        sap = pt.get("sap") if isinstance(pt.get("sap"), dict) else {}
        if municipio:
            sap["municipio"] = str(municipio).strip()[:80]
        if bairro:
            sap["bairro"] = str(bairro).strip()[:80]
        pt["sap"] = sap
        snap["projeto_trabalho"] = pt
    existentes = {_norm(o.get("nome")) for o in fonte.listar(s.user, s.projeto) if o.get("minha", True)}
    final, n = nome, 2
    while _norm(final) in existentes:
        final, n = f"{nome} ({n})", n + 1
    obra_id = f"obra_{int(datetime.now().timestamp() * 1000)}_{secrets.token_hex(2)}"
    o = {"id": obra_id, "nome": final, "projeto": s.projeto, "publica": False, "dados_json": "{}"}
    from services.autonomo.montagem import recalcular_qtd_ativos
    recalcular_qtd_ativos(snap["cabos"]["data"])
    try:
        calc = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], _params_obra(snap=snap), fonte)
        snap["totalizadora"] = {"bodyId": "body-totalizadora", "data": calc["totalizadora"]}
    except Exception:  # noqa: BLE001
        pass
    fonte.gravar(s.user, {"id": obra_id, "nome": final, "data": datetime.now().strftime("%d/%m/%Y, %H:%M:%S"),
                          "dados_json": json.dumps(snap, ensure_ascii=False), "projeto": s.projeto, "publica": False, "tipo": "obra"})
    return {"obra": obra_id, "nome": final, "projeto": s.projeto, "copiada_de": (copiar_de or None),
            "cabos": len(snap["cabos"]["data"]), "outros": len(snap["outros"]["data"]),
            "dica": "Continue com adicionar_linhas (até 10 por vez), depois validar_obra e calcular_orcamento. Abra a obra na tela para ver."}


@_serializado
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
    if nova["operacao"] == "F":
        linha["congelada"] = linha["_congeladaPorF"] = True
    elif linha.pop("_congeladaPorF", None):                                # deixou de ser F: descongela (só o que o F congelou)
        linha.pop("congelada", None)
    snap[t]["data"][i] = linha
    _gravar(s, o, snap, f"editar {_id(t, i)}", fonte)
    return {"obra": o["id"], "linha": _id(t, i), "antes": antes, "depois": _linha_txt(linha)}


@_serializado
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


@_serializado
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


@_serializado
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


# ───────────────────────── base de orçamento (TASK-318) ─────────────────────────
LIMITE_SIMULACAO = 8
TEMPO_BUSCA_SIMULACAO = 12.0   # TASK-334: procurar obras que usam o ativo/estrutura para de procurar depois disto (segundos)


def _linhas_com_ativo(base):
    """(nome oficial do ativo, linha) na ordem da base; linha com ATIVO em branco herda o de cima."""
    from services.ativo_parametros import nome_base
    atual = None
    for r in base:
        cel = str(r.get("ativo") or "").strip()
        if cel:
            try:
                atual = nome_base(cel)
            except Exception:                                               # noqa: BLE001
                atual = _norm(cel).split("(")[0]
        yield atual, r


def buscar_na_base(s: Sessao, texto: str, limite: int = 30, fonte: Fonte = FONTE) -> dict:
    """Ativos da base do projeto cujo nome, apelido, descrição, código SAP ou descrição do código contêm `texto`."""
    alvo = _norm(texto)
    if len(alvo) < 2:
        raise ErroMCP("Informe pelo menos 2 letras para buscar na base.")
    ctx = _ctx(s, fonte)
    proj = _norm(ctx.projeto_nome)
    achados = {}
    for nome, r in _linhas_com_ativo(ctx.base_orcamento):
        if _norm(r.get("projeto")) not in (proj, "") or not nome:
            continue
        campos = {"ativo": r.get("ativo"), "descricao": r.get("desc_ativo"), "codigo": r.get("codigo"), "desc_codigo": r.get("desc_codigo")}
        onde = [k for k, v in campos.items() if alvo in _norm(v)]
        a = achados.setdefault(nome, {"ativo": nome, "descricao": "", "linhas": 0, "encontrado_em": set(), "codigos": set()})
        a["linhas"] += 1
        if not a["descricao"] and str(r.get("desc_ativo") or "").strip():
            a["descricao"] = str(r.get("desc_ativo")).strip()
        if onde:
            a["encontrado_em"].update(onde)
            if "codigo" in onde or "desc_codigo" in onde:
                a["codigos"].add(f"{r.get('codigo')} {str(r.get('desc_codigo') or '')[:50]}".strip())
        if alvo in _norm(nome):
            a["encontrado_em"].add("nome")
    lista = [dict(a, encontrado_em=sorted(a["encontrado_em"]), codigos=sorted(a["codigos"])[:8]) for a in achados.values() if a["encontrado_em"]]
    lista.sort(key=lambda a: ("nome" not in a["encontrado_em"], a["ativo"]))
    return {"projeto": ctx.projeto_nome, "total": len(lista), "ativos": lista[:max(1, min(limite, 100))],
            "dica": "ler_ativo_base(nome) mostra todas as linhas de um ativo, prontas para propor uma mudança."}


def ler_ativo_base(s: Sessao, nome: str, fonte: Fonte = FONTE) -> dict:
    """As linhas do ativo na base OFICIAL do projeto (todos os campos), com a assinatura para publicar e se há versão anterior."""
    ctx = _ctx(s, fonte)
    nome = str(nome or "").strip()
    if not nome:
        raise ErroMCP("Informe o nome do ativo.")
    v = fonte.publicacao().versao(ctx.projeto_nome, nome)
    if not v["linhas"]:
        raise ErroMCP(f"O ativo '{nome}' não está na base oficial do projeto {ctx.projeto_nome} (para criar, use propor_mudanca_base com as linhas novas).")
    return {"projeto": ctx.projeto_nome, "ativo": nome, **v,
            "campos": "ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r (número ou fórmula), filtro, lv, arred"}


def verificar_ativo(s: Sessao, texto: str, fonte: Fonte = FONTE) -> dict:
    """Confere um pedido de ativo com parâmetros (ex.: N3(cabo=S04,poste=12600F)) contra a base: avisos de nome/parâmetro e o que ele gera."""
    from services.orcamento_calc import processar_calculo
    from services.validacao_planilhas import validar_base
    texto = str(texto or "").strip()
    if not texto:
        raise ErroMCP("Informe o ativo como seria escrito na obra.")
    ctx = _ctx(s, fonte)
    avisos = []
    try:
        avisos = [{"severidade": a.get("severidade"), "mensagem": a.get("mensagem")}
                  for a in validar_base([], [{"ativo": texto, "operacao": "I"}], ctx.projeto_nome, ctx.base_orcamento)]
    except Exception as e:                                                  # noqa: BLE001
        avisos = [{"severidade": "aviso", "mensagem": f"Não foi possível validar: {e}"}]
    gera = {}
    for op in ("I", "R"):
        c = processar_calculo([], [{"ativo": texto, "operacao": op}], ctx.projeto_nome, ctx.base_orcamento)
        gera[op] = [{"codigo": x["codigo"], "desc": x.get("desc_codigo"), "mdo": x.get("mdo"), "qtd": x.get("total")} for x in c["resultado"]]
        if c.get("nao_encontrados"):
            avisos.append({"severidade": "erro", "mensagem": f"Não encontrado na base ({op}): " + ", ".join(sorted(c["nao_encontrados"]))})
    return {"ativo": texto, "ok": not avisos and bool(gera["I"] or gera["R"]), "avisos": avisos,
            "instalacao": gera["I"], "retirada": gera["R"],
            **({"alerta": "Não gera nada em I nem em R: confira o nome e os parâmetros."} if not (gera["I"] or gera["R"]) else {})}


def _usa_ativo(snap, nomes) -> bool:
    for t in ("cabos", "outros"):
        for r in snap[t]["data"]:
            txt = _norm((r or {}).get("ativo"))
            if any(re.search(r"(^|[^A-Z0-9_])" + re.escape(n) + r"($|[^A-Z0-9_])", txt) for n in nomes):
                return True
    return False


def _simular(s: Sessao, nomes, nova_base, obras, limite, fonte: Fonte) -> dict:
    """Recalcula obras do projeto com a base atual e com a proposta; devolve só o que muda em cada uma."""
    import dataclasses
    ctx = _ctx(s, fonte)
    if obras:
        alvo = [str(o).strip() for o in obras if str(o).strip()][:LIMITE_SIMULACAO]
    else:
        alvo = []
        if int(limite or 0) <= 0:          # TASK-334: limite 0 = sem simulação (prévia rápida)
            return {"obras": [], "obs": "Simulação desligada (limite_obras=0)."}
        t0 = time.time()
        for o in fonte.listar(s.user, s.projeto):
            if len(alvo) >= min(limite, LIMITE_SIMULACAO) or time.time() - t0 > TEMPO_BUSCA_SIMULACAO:
                break
            ob = fonte.buscar(s.user, o["id"], s.projeto)
            try:
                if ob and _usa_ativo(_snap(ob), nomes):
                    alvo.append(o["id"])
            except ErroMCP:
                continue
    ctx_novo = dataclasses.replace(ctx, base_orcamento=nova_base)
    resultado = []
    for ref in alvo:
        try:
            o = _obra(s, ref, fonte)
            snap = _snap(o)
            params = _params_obra(snap=snap)
            antes = _listas_sap(_calcular(s, snap["cabos"]["data"], snap["outros"]["data"], params, fonte)["calc"]["resultado"])
            s._ctx[(s.projeto, s.uid)], guardado = ctx_novo, ctx
            try:
                depois = _listas_sap(_calcular(s, snap["cabos"]["data"], snap["outros"]["data"], params, fonte)["calc"]["resultado"])
            finally:
                s._ctx[(s.projeto, s.uid)] = guardado
            mudou = []
            for lista in ("odi", "odd"):
                a = {(x["mdo"], x["codigo"]): x for x in antes[lista]}
                d = {(x["mdo"], x["codigo"]): x for x in depois[lista]}
                for k in sorted(set(a) | set(d)):
                    qa, qd = (a.get(k) or {}).get("qtd", 0), (d.get(k) or {}).get("qtd", 0)
                    if abs(qa - qd) > 1e-9:
                        mudou.append({"lista": lista, "codigo": k[1], "desc": (d.get(k) or a.get(k))["desc"], "antes": qa, "depois": qd})
            resultado.append({"obra": o["id"], "nome": o.get("nome"), "mudancas": mudou[:60], "total_mudancas": len(mudou)})
        except ErroMCP as e:
            resultado.append({"obra": ref, "erro": str(e)})
    return {"obras": resultado, "obs": "Sem obras listadas: nenhuma obra visível do projeto usa este ativo." if not alvo else ""}


CAMPOS_CHAVE_BASE = ("ativo", "mdo", "codigo", "lv")


def _chave_linha_base(r) -> tuple:
    return tuple(str((r or {}).get(c) or "").strip().upper() for c in CAMPOS_CHAVE_BASE)


def linhas_com_ajuste(s: Sessao, nome: str, acrescentar: list = None, remover: list = None, fonte: Fonte = FONTE) -> list:
    """TASK-336: a definição completa do ativo = as linhas atuais da base OFICIAL − `remover` + `acrescentar`, sem o agente reenviar tudo.
    `remover`: linhas identificadas por ativo + codigo (+ mdo e lv, se preciso); trocar = remover a antiga e acrescentar a nova."""
    ctx = _ctx(s, fonte)
    atuais = [dict(r) for r in (fonte.publicacao().versao(ctx.projeto_nome, nome).get("linhas") or [])]
    saida = list(atuais)
    for alvo in (remover or []):
        filtro = {c: str(alvo.get(c) or "").strip().upper() for c in CAMPOS_CHAVE_BASE if str(alvo.get(c) or "").strip()}
        if not filtro.get("ativo"):
            raise ErroMCP(f"remover: informe ao menos ativo e codigo da linha ({alvo}).")
        achou = [r for r in saida if all(_chave_linha_base(r)[CAMPOS_CHAVE_BASE.index(c)] == v for c, v in filtro.items())]
        if not achou:
            raise ErroMCP(f"remover: nenhuma linha do ativo casa com {filtro}.")
        if len(achou) > 1:
            raise ErroMCP(f"remover: {len(achou)} linhas casam com {filtro}; informe também mdo e lv.")
        saida.remove(achou[0])
    for r in (acrescentar or []):
        saida.append(dict({"projeto": ctx.projeto_nome, "arred": "NORMAL", "lv": "A"}, **r))
    if not saida:
        raise ErroMCP("O ajuste deixa o ativo sem nenhuma linha.")
    return saida


def _linha_curta(r) -> dict:
    return {k: r.get(k) for k in ("ativo", "mdo", "codigo", "desc_codigo", "fator_i", "fator_r", "lv") if r.get(k) not in (None, "")}


def propor_mudanca_base(s: Sessao, nome: str, linhas: list, renomear_de: str = None, obras: list = None, limite_obras: int = 5,
                        fonte: Fonte = FONTE, compacto: bool = False) -> dict:
    """Prévia SEM gravar: valida as linhas novas do ativo como a importação da base, mostra o diff com a base oficial, quem chama o ativo e
    simula o efeito nas obras do projeto que o usam (ou nas `obras` indicadas). A `assinatura` devolvida é exigida para publicar."""
    from services.ativo_parametros import nome_base
    from services.rascunho_ativo import _sem_ativos
    ctx = _ctx(s, fonte)
    nome = str(nome or "").strip()
    if not nome or not isinstance(linhas, list) or not linhas:
        raise ErroMCP("Informe o nome do ativo e as linhas novas (a definição completa do ativo, como em ler_ativo_base).")
    pub = fonte.publicacao()
    p = pub.previa(ctx.projeto_nome, nome, linhas, renomear_de=renomear_de)
    diff = p.get("diff")
    if compacto and isinstance(diff, dict):         # TASK-336: diff só com os campos que importam; «iguais» só como número
        diff = {"novas": [_linha_curta(r) for r in diff.get("novas") or []], "removidas": [_linha_curta(r) for r in diff.get("removidas") or []],
                "alteradas": diff.get("alteradas") or [], "iguais": diff.get("iguais")}
    saida = {"projeto": ctx.projeto_nome, "ativo": nome, "erros": p.get("erros") or [], "avisos": p.get("avisos") or [],
             "diff": diff, "chamadores": p.get("chamadores"), "existe": p.get("existe"), "assinatura": p.get("assinatura"),
             "componentes_gerados": p.get("componentes_gerados", 0)}
    if renomear_de:
        saida["renomeacao"] = p.get("renomeacao")
    if saida["erros"]:
        saida["proximo_passo"] = "Corrija os erros e proponha de novo. Nada foi gravado."
        return saida
    nomes = {_norm(nome)} | ({_norm(renomear_de)} if renomear_de else set())
    tirar = {nome_base(n) for n in nomes}
    nova_base = _sem_ativos(ctx.base_orcamento, tirar, ctx.projeto_nome) + [dict(x) for x in p.get("linhas") or []]
    saida["simulacao"] = _simular(s, nomes, nova_base, obras, limite_obras, fonte)
    saida["proximo_passo"] = ("Mostre ao usuário o diff e a simulação. Só com a aprovação dele (e se ele for admin), chame publicar_mudanca_base "
                              "com as MESMAS linhas e esta assinatura. Nada foi gravado.")
    return saida


def _exigir_admin(s: Sessao):
    if str((s.user or {}).get("role") or "").lower() != "admin":
        raise ErroMCP("Só um administrador do OrçaCore pode mudar a base de orçamento. A prévia (propor_mudanca_base) continua disponível.")


def publicar_mudanca_base(s: Sessao, nome: str, linhas: list, assinatura: str, renomear_de: str = None, fonte: Fonte = FONTE) -> dict:
    """Grava a definição nova do ativo na base OFICIAL do projeto (local + nuvem). Exige escrita ligada, usuário admin e a assinatura da prévia."""
    _exigir_escrita()
    _exigir_admin(s)
    if not str(assinatura or "").strip():
        raise ErroMCP("Informe a assinatura devolvida por propor_mudanca_base (prove que a prévia foi vista).")
    ctx = _ctx(s, fonte)
    pub = fonte.publicacao()
    try:
        r = pub.publicar({"user_id": s.uid, "email": (s.user or {}).get("email")}, ctx.projeto_nome, nome, linhas,
                         esperada=str(assinatura).strip(), forcar=False, renomear_de=renomear_de)
    except pub.ErroPublicacao as e:
        extra = ""
        if getattr(e, "status", 0) == 409:
            extra = " Leia o ativo de novo (ler_ativo_base), refaça a prévia e mostre ao usuário antes de publicar."
        raise ErroMCP(e.mensagem + extra)
    _auditar(s, "PUBLICAR_ATIVO_MCP", ctx.projeto_nome, nome, f"linhas={r.get('linhas')}, removidas={r.get('removidas')}, nuvem={r.get('nuvem')}")
    s._ctx.clear()                                                          # a base mudou: recarrega no próximo uso
    return {"projeto": ctx.projeto_nome, "ativo": nome, **r,
            "dica": "Para voltar, desfazer_mudanca_base(nome). Registre a decisão com registrar_aprendizado."}


def desfazer_mudanca_base(s: Sessao, nome: str, fonte: Fonte = FONTE) -> dict:
    """Volta o ativo à versão anterior à última publicação (de novo, refaz)."""
    _exigir_escrita()
    _exigir_admin(s)
    ctx = _ctx(s, fonte)
    pub = fonte.publicacao()
    try:
        r = pub.desfazer({"user_id": s.uid, "email": (s.user or {}).get("email")}, ctx.projeto_nome, nome)
    except pub.ErroPublicacao as e:
        raise ErroMCP(e.mensagem)
    _auditar(s, "DESFAZER_ATIVO_MCP", ctx.projeto_nome, nome, f"linhas={r.get('linhas')}, removidas={r.get('removidas')}, nuvem={r.get('nuvem')}")
    s._ctx.clear()
    return {"projeto": ctx.projeto_nome, "ativo": nome, **r}


def _auditar(s: Sessao, acao, projeto, nome, detalhe):
    try:
        from routers.admin import _audit
        _audit({"user_id": s.uid, "email": (s.user or {}).get("email"), "role": "admin"}, acao, "tabela_orcamento_master",
               f"{str(projeto).strip().upper()}|{str(nome).strip().upper()}", detalhe + " (via agente MCP)")
    except Exception:                                                       # noqa: BLE001 — auditoria nunca impede a gravação
        logger.warning("Não foi possível auditar %s %s", acao, nome)


# ───────────────────────── regras de vínculo (TASK-319) ─────────────────────────
CAMPOS_REGRA_VINCULO = ("padrao: código(s) da estrutura, lista 'N1, B1MT' ou regex; qtd_cabos ou qtd_min/qtd_max; lados IGUAIS|LIVRE|DERIVACAO; "
                        "amarracao; aceita_i; cabos (regex/lista de cabos aceitos); parametros ('cabo=ativo, tipocabo=valor_cabo'); "
                        "se_diferem BLOQUEAR|MAIOR|AVISAR; se_faltar AVISAR|BLOQUEAR; ocupa; herda POSTE; nivel MT|BT; ordem ORIGEM|MAIOR_PRIMEIRO; "
                        "distintos; cabos_vaos (uma regex por vão); define [{linha_tem|cabo, param: nome=valor}]; max_reais; obs; ativa")


def _assinatura_vinculo(estruturas) -> str:
    import hashlib
    return hashlib.sha1(json.dumps(estruturas, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def _cfg_vinculo_atual(s: Sessao, fonte: Fonte):
    cfg, origem = fonte.vinculo_config(s.projeto)
    from services.vinculacao_regras import normalizar_config
    return normalizar_config(cfg), origem


def ler_regras_vinculo(s: Sessao, filtro: str = "", estrutura: str = None, fonte: Fonte = FONTE) -> dict:
    """A Tabela de Estruturas da vinculação do projeto (regra #n = posição; vale a PRIMEIRA que casa). `estrutura` = código
    (ex.: N3, SUH_REAP) → diz qual regra se aplica a ele; `filtro` = trecho do padrão ou da observação."""
    from services.vinculacao_regras import info_estrutura
    cfg, origem = _cfg_vinculo_atual(s, fonte)
    regras = [dict(r, n=i + 1) for i, r in enumerate(cfg["estruturas"])]
    saida = {"projeto": s.projeto, "origem": origem, "total": len(regras), "assinatura": _assinatura_vinculo(cfg["estruturas"]),
             "campos": CAMPOS_REGRA_VINCULO}
    if estrutura:
        ie = info_estrutura(estrutura, cfg)
        saida["estrutura"] = {"codigo": ie["codigo"], "regra": (ie["regra"] + 1) if ie["regra"] is not None else None,
                              "efeito": {k: ie[k] for k in ("qtd", "qtd_min", "lados", "amarracao", "aceita_i", "cabos", "parametro", "parametros",
                                                           "se_diferem", "ocupa", "herda", "nivel", "se_faltar", "cabos_vaos", "define")}}
        if ie["regra"] is None:
            saida["estrutura"]["obs"] = "Nenhuma regra casa com esta estrutura: ela não recebe cabo pela vinculação."
    alvo = _norm(filtro)
    if alvo:
        regras = [r for r in regras if alvo in _norm(json.dumps(r.get("padrao"), ensure_ascii=False)) or alvo in _norm(r.get("obs"))]
    saida["regras"] = regras[:120]
    return saida


def _cfg_proposto(cfg, acao, numero, regra):
    import copy
    novo = copy.deepcopy(cfg)
    lista = novo["estruturas"]
    acao = str(acao or "").strip().lower()
    if acao not in ("adicionar", "alterar", "remover"):
        raise ErroMCP("acao precisa ser adicionar, alterar ou remover.")
    if acao in ("alterar", "remover"):
        if not isinstance(numero, int) or not 1 <= numero <= len(lista):
            raise ErroMCP(f"Informe o número da regra (1 a {len(lista)}), como ler_regras_vinculo mostra.")
    if acao in ("adicionar", "alterar"):
        if not isinstance(regra, dict) or not str(regra.get("padrao") or "").strip():
            raise ErroMCP("Informe a regra completa (objeto com pelo menos 'padrao').")
        regra = {k: v for k, v in regra.items() if k != "n"}
    antes = None
    if acao == "adicionar":
        pos = numero if isinstance(numero, int) and 1 <= numero <= len(lista) + 1 else len(lista) + 1
        lista.insert(pos - 1, regra)
        depois, numero = regra, pos
    elif acao == "alterar":
        antes, depois = lista[numero - 1], regra
        lista[numero - 1] = regra
    else:
        antes, depois = lista.pop(numero - 1), None
    return novo, {"acao": acao, "regra": numero, "antes": antes, "depois": depois}


def _efeito_vinculo(s: Sessao, ctx, snap, fonte):
    from services.autonomo.pipeline import _achados_vinculo
    r = _calcular(s, snap["cabos"]["data"], snap["outros"]["data"], _params_obra(snap=snap), fonte)
    ativos = sorted(str(x.get("ativo") or "") for x in r["payload"]["outros"] if str(x.get("ativo") or "").strip())
    try:
        avisos = sorted({str(a.get("mensagem")) for a in _achados_vinculo(ctx, snap["cabos"]["data"], snap["outros"]["data"])})
    except Exception:                                                       # noqa: BLE001
        avisos = []
    return _listas_sap(r["calc"]["resultado"]), ativos, avisos


def _obra_tem_estrutura(snap, padroes) -> bool:
    from services.autonomo.vinculacao import codigos_estrutura
    from services.vinculacao_regras import casa
    for r in snap["outros"]["data"]:
        for cod in codigos_estrutura(str((r or {}).get("ativo") or "")):
            if any(p not in (None, "", []) and casa(p, cod) for p in padroes):
                return True
    return False


def _simular_vinculo(s: Sessao, cfg_novo, padroes, obras, limite, fonte: Fonte) -> dict:
    import dataclasses
    from collections import Counter
    ctx = _ctx(s, fonte)
    if obras:
        alvo = [str(o).strip() for o in obras if str(o).strip()][:LIMITE_SIMULACAO]
    else:
        alvo = []
        if int(limite or 0) <= 0:          # TASK-334: limite 0 = sem simulação (prévia rápida)
            return {"obras": [], "obs": "Simulação desligada (limite_obras=0)."}
        t0 = time.time()
        for o in fonte.listar(s.user, s.projeto):
            if len(alvo) >= min(limite, LIMITE_SIMULACAO) or time.time() - t0 > TEMPO_BUSCA_SIMULACAO:
                break
            ob = fonte.buscar(s.user, o["id"], s.projeto)
            try:
                if ob and _obra_tem_estrutura(_snap(ob), padroes):
                    alvo.append(o["id"])
            except ErroMCP:
                continue
    ctx_novo = dataclasses.replace(ctx, vinculacao_cfg=cfg_novo)
    chave = (s.projeto, s.uid)
    resultado = []
    for ref in alvo:
        try:
            o = _obra(s, ref, fonte)
            snap = _snap(o)
            la, aa, va = _efeito_vinculo(s, ctx, snap, fonte)
            s._ctx[chave] = ctx_novo
            try:
                ld, ad, vd = _efeito_vinculo(s, ctx_novo, snap, fonte)
            finally:
                s._ctx[chave] = ctx
            ca, cd = Counter(aa), Counter(ad)
            mudou = []
            for lista in ("odi", "odd"):
                a = {(x["mdo"], x["codigo"]): x for x in la[lista]}
                d = {(x["mdo"], x["codigo"]): x for x in ld[lista]}
                for k in sorted(set(a) | set(d)):
                    qa, qd = (a.get(k) or {}).get("qtd", 0), (d.get(k) or {}).get("qtd", 0)
                    if abs(qa - qd) > 1e-9:
                        mudou.append({"lista": lista, "codigo": k[1], "desc": (d.get(k) or a.get(k))["desc"], "antes": qa, "depois": qd})
            resultado.append({"obra": o["id"], "nome": o.get("nome"),
                              "ativos_que_saem": sorted((ca - cd).elements())[:40], "ativos_que_entram": sorted((cd - ca).elements())[:40],
                              "avisos_novos": sorted(set(vd) - set(va))[:30], "avisos_que_somem": sorted(set(va) - set(vd))[:30],
                              "orcamento": mudou[:60]})
        except ErroMCP as e:
            resultado.append({"obra": ref, "erro": str(e)})
    return {"obras": resultado, "obs": "" if alvo else "Nenhuma obra visível do projeto tem estrutura que case com a regra."}


def propor_regra_vinculo(s: Sessao, acao: str, numero: int = None, regra: dict = None, obras: list = None, limite_obras: int = 5,
                         fonte: Fonte = FONTE) -> dict:
    """Prévia SEM gravar de uma mudança na Tabela de Estruturas: adicionar (na posição `numero` ou no fim), alterar ou remover a regra #numero.
    Valida como a tela, mostra o antes/depois e simula nas obras que têm a estrutura (ativos com os parâmetros preenchidos, avisos e orçamento)."""
    from services.vinculacao_regras import normalizar_config, validar_config
    cfg, _origem = _cfg_vinculo_atual(s, fonte)
    novo, mudanca = _cfg_proposto(cfg, acao, numero, regra)
    erros = validar_config(novo)
    saida = {"projeto": s.projeto, "mudanca": mudanca, "erros": erros, "assinatura": _assinatura_vinculo(cfg["estruturas"])}
    if mudanca["acao"] == "adicionar" and mudanca["regra"] < len(novo["estruturas"]):
        saida["aviso_ordem"] = (f"A regra entra na posição {mudanca['regra']}: vale a PRIMEIRA que casa, então ela passa na frente das regras "
                                f"{mudanca['regra'] + 1} em diante.")
    if erros:
        saida["proximo_passo"] = "Corrija os erros e proponha de novo. Nada foi gravado."
        return saida
    padroes = [x.get("padrao") for x in (mudanca["antes"], mudanca["depois"]) if isinstance(x, dict)]
    saida["simulacao"] = _simular_vinculo(s, normalizar_config(novo), padroes, obras, limite_obras, fonte)
    saida["proximo_passo"] = ("Mostre ao usuário o antes/depois e a simulação. Só com a aprovação dele (admin), publicar_regra_vinculo com a MESMA "
                              "acao, numero, regra e esta assinatura. Nada foi gravado.")
    return saida


def _guardar_vinculo_anterior(projeto, cfg, usuario):
    import database
    conn = database.get_connection()
    try:
        conn.execute("""CREATE TABLE IF NOT EXISTS mcp_vinculo_anterior (projeto TEXT PRIMARY KEY, config_json TEXT NOT NULL,
                        usuario TEXT, criado_em TEXT NOT NULL)""")
        conn.execute("INSERT OR REPLACE INTO mcp_vinculo_anterior (projeto, config_json, usuario, criado_em) VALUES (?, ?, ?, ?)",
                     (projeto, json.dumps(cfg, ensure_ascii=False), usuario, datetime.now().isoformat(timespec="seconds")))
        conn.commit()
    finally:
        conn.close()


def _vinculo_anterior(projeto):
    import database
    conn = database.get_connection()
    try:
        conn.execute("""CREATE TABLE IF NOT EXISTS mcp_vinculo_anterior (projeto TEXT PRIMARY KEY, config_json TEXT NOT NULL,
                        usuario TEXT, criado_em TEXT NOT NULL)""")
        r = conn.execute("SELECT config_json FROM mcp_vinculo_anterior WHERE projeto = ?", (projeto,)).fetchone()
    finally:
        conn.close()
    return json.loads(r[0]) if r else None


def publicar_regra_vinculo(s: Sessao, acao: str, assinatura: str, numero: int = None, regra: dict = None, fonte: Fonte = FONTE) -> dict:
    """(Admin) Grava na vinculação do projeto a mudança vista na prévia. Exige escrita ligada e a assinatura da prévia (a tabela não pode ter mudado)."""
    from services.vinculacao_regras import validar_config
    _exigir_escrita()
    _exigir_admin(s)
    cfg, _origem = _cfg_vinculo_atual(s, fonte)
    if not str(assinatura or "").strip():
        raise ErroMCP("Informe a assinatura devolvida por propor_regra_vinculo (prove que a prévia foi vista).")
    if str(assinatura).strip() != _assinatura_vinculo(cfg["estruturas"]):
        raise ErroMCP("A Tabela de Estruturas mudou desde a prévia. Leia de novo (ler_regras_vinculo), refaça a prévia e mostre ao usuário.")
    novo, mudanca = _cfg_proposto(cfg, acao, numero, regra)
    erros = validar_config(novo)
    if erros:
        raise ErroMCP("A mudança foi recusada: " + " | ".join(erros[:6]))
    _guardar_vinculo_anterior(s.projeto, cfg, (s.user or {}).get("email"))
    fonte.salvar_vinculo(s.projeto, novo)
    _auditar_cfg(s, "VINCULO_MCP", f"{mudanca['acao']} regra {mudanca['regra']}")
    s._ctx.clear()
    return {"projeto": s.projeto, "status": "ok", **mudanca, "assinatura": _assinatura_vinculo(novo["estruturas"]),
            "dica": "Para voltar, desfazer_regra_vinculo(). Registre a decisão com registrar_aprendizado."}


def desfazer_regra_vinculo(s: Sessao, fonte: Fonte = FONTE) -> dict:
    """(Admin) Volta a vinculação do projeto ao que era antes da última publicação pelo agente (de novo, refaz)."""
    _exigir_escrita()
    _exigir_admin(s)
    ant = _vinculo_anterior(s.projeto)
    if ant is None:
        raise ErroMCP("Não há versão anterior da vinculação guardada pelo agente neste projeto.")
    atual, _origem = _cfg_vinculo_atual(s, fonte)
    _guardar_vinculo_anterior(s.projeto, atual, (s.user or {}).get("email"))
    fonte.salvar_vinculo(s.projeto, ant)
    _auditar_cfg(s, "DESFAZER_VINCULO_MCP", "volta à versão anterior")
    s._ctx.clear()
    return {"projeto": s.projeto, "status": "ok", "regras": len(ant.get("estruturas") or []),
            "assinatura": _assinatura_vinculo(ant.get("estruturas") or [])}


def _auditar_cfg(s: Sessao, acao, detalhe):
    try:
        from routers.admin import _audit
        _audit({"user_id": s.uid, "email": (s.user or {}).get("email"), "role": "admin"}, acao, "vinculacao_config", str(s.projeto),
               detalhe + " (via agente MCP)")
    except Exception:                                                       # noqa: BLE001
        logger.warning("Não foi possível auditar %s", acao)


# ───────────────────────── vínculo cabo ↔ estrutura da obra (TASK-322) ─────────────────────────
ESTADOS_VINCULO = {"k": "sem cabo", "pu": "incompleto", "gr": "ok", "rd": "erro"}
LIMITE_VINCULO = 10


def _id_unidade_txt(id_) -> str:
    from services.vinculacao_regras import linha_de, slot_de
    return f"O{linha_de(id_) + 1}" + (f".{slot_de(id_) + 1}" if slot_de(id_) else "")


def _unidade(txt, outros):
    """'O3' → 1ª estrutura da linha 3; 'O3.2' → a 2ª (ex.: `9400D, N1, N4`: O3 = N1, O3.2 = N4)."""
    from services.autonomo.vinculacao import codigo_estrutura, codigos_estrutura
    from services.vinculacao_regras import estruturas_disponiveis, id_unidade
    m = re.fullmatch(r"\s*[Oo]\s*(\d+)(?:\.(\d+))?\s*", str(txt or ""))
    if not m or int(m.group(1)) < 1 or (m.group(2) and int(m.group(2)) < 1):
        raise ErroMCP(f"Estrutura '{txt}' inválida: use O<n> (1ª estrutura da linha) ou O<n>.<k> (k-ésima estrutura da linha).")
    id_ = id_unidade(int(m.group(1)) - 1, int(m.group(2) or 1) - 1)
    if id_ not in estruturas_disponiveis(outros, lambda a, row=None: codigo_estrutura(a), codigos_estrutura):
        raise ErroMCP(f"{txt} não é uma estrutura que recebe cabo (linha inexistente, de retirada, congelada, ou a linha não tem tantas estruturas).")
    return id_


def _analise(s: Sessao, snap, fonte: Fonte) -> dict:
    from services.autonomo.montagem import prefixo_cabo
    from services.autonomo.pipeline import _cfg_vinculo
    from services.autonomo.vinculacao import codigo_estrutura, codigos_estrutura
    from services.vinculacao_regras import analisar
    cabos, outros = snap["cabos"]["data"], snap["outros"]["data"]
    return analisar(cabos, outros, _cfg_vinculo(_ctx(s, fonte)), prefixo_cabo, codigo_estrutura, codigos_estrutura)


def _resumo_vinculos(snap, a, so_cabos=None, so_ests=None) -> dict:
    cabos, outros = snap["cabos"]["data"], snap["outros"]["data"]
    lig = {}
    for ic, c in enumerate(cabos):
        for ie in (c or {}).get("vinculoEstruturas") or []:
            lig.setdefault(ie, []).append(_id("cabos", ic))
    lista_c = []
    for ic, r in sorted(a["cabos"].items()):
        if so_cabos is not None and ic not in so_cabos:
            continue
        lista_c.append({"id": _id("cabos", ic), "ativo": cabos[ic].get("ativo"), "operacao": cabos[ic].get("operacao"), "codigo": r["codigo"],
                        "estado": ESTADOS_VINCULO.get(r["estado"], r["estado"]), "pontas": f"{r['tem']}/{r['precisa']}",
                        "liga_em": [_id_unidade_txt(x) for x in (cabos[ic].get("vinculoEstruturas") or [])],
                        **({"erros": r["erros"]} if r["erros"] else {})})
    lista_e = []
    for ie, r in sorted(a["estruturas"].items()):
        if so_ests is not None and ie not in so_ests:
            continue
        from services.vinculacao_regras import linha_de
        item = {"id": _id_unidade_txt(ie), "linha": outros[linha_de(ie)].get("ativo"), "estrutura": r["codigo"],
                "regra_vinculo": (r["regra"] + 1) if r["regra"] is not None else None, "estado": ESTADOS_VINCULO.get(r["estado"], r["estado"]),
                "cabos": lig.get(ie, [])}
        if r["ocupa"]:
            item["cabos_ligados"] = f"{r['tem']}/{r['precisa'] if r['precisa'] is not None else '-'}"
        else:
            item["le_do_poste"] = r.get("le_do_poste")
        params = r["parametros"] or ({r["parametro"]: r["valor_cabo"]} if r["valor_cabo"] and r["parametro"] else None)
        if params:
            item["parametros_recebidos"] = params
        for k in ("erros", "avisos", "avisos_vinculo"):
            if r.get(k):
                item[k] = r[k]
        if r.get("define_faltou"):
            item["define_faltou"] = r["define_faltou"]
        lista_e.append(item)
    return {"cabos": lista_c, "estruturas": lista_e}


def analisar_vinculos(s: Sessao, obra: str, fonte: Fonte = FONTE, so_pendentes: bool = False) -> dict:
    """Situação do vínculo da obra: cada cabo (pontas ligadas/precisas e em quais estruturas) e cada estrutura (regra, cabos, parâmetros
    que recebe, erros). Estruturas: O<n> = 1ª da linha, O<n>.<k> = k-ésima (ex.: `9400D, N1, N4`)."""
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    a = _analise(s, snap, fonte)
    r = _resumo_vinculos(snap, a)
    pend_c = [c["id"] for c in r["cabos"] if c["estado"] != "ok"]
    pend_e = [e["id"] for e in r["estruturas"] if e["estado"] in ("sem cabo", "incompleto", "erro") and e.get("regra_vinculo") is not None]
    if so_pendentes:                    # TASK-336: só o que falta (estrutura sem regra de vínculo — @P, LD, ATR… — não é pendência)
        r = {"cabos": [c for c in r["cabos"] if c["id"] in set(pend_c)],
             "estruturas": [e for e in r["estruturas"] if e["id"] in set(pend_e)],
             "ok": {"cabos": sum(1 for c in r["cabos"] if c["estado"] == "ok"), "estruturas": sum(1 for e in r["estruturas"] if e["estado"] == "ok")}}
    return {"obra": o["id"], **r, "pendentes": {"cabos": pend_c, "estruturas": pend_e},
            "dica": "vincular(obra, cabo, estruturas) liga um cabo às estruturas das pontas (um vão: as 2 estruturas dos postes das pontas); "
                    "vincular_automaticamente usa a geometria do desenho quando a obra veio do plugin/Leitor."}


@_serializado
def vincular(s: Sessao, obra: str, cabo: str, estruturas: list, modo: str = "substituir", fonte: Fonte = FONTE) -> dict:
    """Liga (`substituir` ou `acrescentar`) ou desliga (`remover`) o cabo C<n> às estruturas O<n>/O<n>.<k>. Grava com desfazer."""
    from services.vinculacao_regras import linha_de
    modo = str(modo or "substituir").strip().lower()
    if modo not in ("substituir", "acrescentar", "remover"):
        raise ErroMCP("modo: substituir, acrescentar ou remover.")
    t, ic = _local(cabo)
    if t != "cabos":
        raise ErroMCP("O cabo é uma linha C<n> (tabela Cabos).")
    if not isinstance(estruturas, list) or (not estruturas and modo != "substituir") or len(estruturas) > LIMITE_VINCULO:
        raise ErroMCP(f"Informe as estruturas (lista de O<n>, até {LIMITE_VINCULO}); lista vazia só com modo substituir (desliga tudo).")
    o, snap = _obra_para_escrita(s, obra, fonte)
    cabos, outros = snap["cabos"]["data"], snap["outros"]["data"]
    if ic >= len(cabos) or not str((cabos[ic] or {}).get("ativo") or "").strip():
        raise ErroMCP(f"{cabo} não existe nesta obra (veja abrir_obra).")
    ids = []
    for e in estruturas:
        u = _unidade(e, outros)
        if u not in ids:
            ids.append(u)
    atuais = list(cabos[ic].get("vinculoEstruturas") or [])
    if modo == "substituir":
        novos = ids
    elif modo == "acrescentar":
        novos = atuais + [u for u in ids if u not in atuais]
    else:
        novos = [u for u in atuais if u not in ids]
    antes_txt = [_id_unidade_txt(x) for x in atuais]
    cabos[ic]["vinculoEstruturas"] = novos
    _gravar(s, o, snap, f"vincular {cabo}: {antes_txt} → {[_id_unidade_txt(x) for x in novos]}", fonte)
    a = _analise(s, snap, fonte)
    afetadas = set(novos) | set(atuais)
    r = _resumo_vinculos(snap, a, so_cabos={ic}, so_ests=afetadas)
    return {"obra": o["id"], "cabo": _id("cabos", ic), "antes": antes_txt, "depois": [_id_unidade_txt(x) for x in novos], **r,
            "desfazer": "desfazer(obra) volta ao vínculo anterior."}


@_serializado
def vincular_automaticamente(s: Sessao, obra: str, fonte: Fonte = FONTE) -> dict:
    """Roda o vínculo automático do projeto (geometria do desenho: cabos e postes com coordenadas) só nos cabos ainda sem vínculo. Grava com desfazer."""
    from services.autonomo.pipeline import _vincular
    o, snap = _obra_para_escrita(s, obra, fonte)
    cabos, outros = snap["cabos"]["data"], snap["outros"]["data"]
    r = _vincular(_ctx(s, fonte), cabos, outros)
    if not r["vinculados"]:
        return {"obra": o["id"], **r, "gravado": False,
                "obs": "Nada vinculado: a obra não tem coordenadas (criada à mão ou pelo agente) ou os cabos já estavam vinculados. Use vincular."}
    _gravar(s, o, snap, f"vínculo automático: {r['vinculados']} ligação(ões)", fonte)
    a = _analise(s, snap, fonte)
    res = _resumo_vinculos(snap, a)
    return {"obra": o["id"], **r, "gravado": True,
            "pendentes": {"cabos": [c["id"] for c in res["cabos"] if c["estado"] != "ok"],
                          "estruturas": [e["id"] for e in res["estruturas"] if e["estado"] in ("sem cabo", "incompleto", "erro")]},
            "desfazer": "desfazer(obra) volta ao vínculo anterior."}


# ───────────────────────── lote e geometria (TASK-326) ─────────────────────────
@_serializado
def editar_linhas(s: Sessao, obra: str, edicoes: list, fonte: Fonte = FONTE) -> dict:
    """Várias edições de uma vez ([{id_linha, ativo?, operacao?}]): lê e grava a obra UMA vez (rápido; um passo de desfazer)."""
    if not isinstance(edicoes, list) or not edicoes:
        raise ErroMCP("Informe as edições: lista de {id_linha, ativo, operacao}.")
    if len(edicoes) > LIMITE_EDICOES:
        raise ErroMCP(f"No máximo {LIMITE_EDICOES} edições por chamada.")
    o, snap = _obra_para_escrita(s, obra, fonte)
    feitas = []
    for ed in edicoes:
        if not isinstance(ed, dict):
            raise ErroMCP("Cada edição é {id_linha, ativo, operacao}.")
        ativo, operacao = ed.get("ativo"), ed.get("operacao")
        if ativo is None and operacao is None:
            raise ErroMCP(f"{ed.get('id_linha')}: informe o novo ativo e/ou a nova operação.")
        t, i = _local(ed.get("id_linha"))
        if i >= len(snap[t]["data"]):
            raise ErroMCP(f"A linha {ed.get('id_linha')} não existe (a tabela tem {len(snap[t]['data'])} linhas).")
        antes = _linha_txt(snap[t]["data"][i])
        nova = _linha_nova(t, operacao if operacao is not None else antes["operacao"], ativo if ativo is not None else antes["ativo"])
        linha = dict(snap[t]["data"][i] or {})
        linha["operacao"], linha["ativo"] = nova["operacao"], nova["ativo"]
        if nova["operacao"] == "F":
            linha["congelada"] = linha["_congeladaPorF"] = True
        elif linha.pop("_congeladaPorF", None):
            linha.pop("congelada", None)
        snap[t]["data"][i] = linha
        feitas.append({"linha": _id(t, i), "antes": antes, "depois": _linha_txt(linha)})
    _gravar(s, o, snap, f"editar {len(feitas)} linha(s)", fonte)
    return {"obra": o["id"], "editadas": feitas, "desfazer": "desfazer(obra) volta tudo desta chamada."}


@_serializado
def vincular_varios(s: Sessao, obra: str, vinculos: list, fonte: Fonte = FONTE) -> dict:
    """Vários vínculos de uma vez ([{cabo, estruturas, modo?}]): lê e grava a obra UMA vez; devolve só o estado dos cabos/estruturas tocados."""
    if not isinstance(vinculos, list) or not vinculos:
        raise ErroMCP("Informe os vínculos: lista de {cabo, estruturas, modo}.")
    if len(vinculos) > LIMITE_EDICOES:
        raise ErroMCP(f"No máximo {LIMITE_EDICOES} vínculos por chamada.")
    o, snap = _obra_para_escrita(s, obra, fonte)
    cabos, outros = snap["cabos"]["data"], snap["outros"]["data"]
    feitos, tocados_c, tocadas_e = [], set(), set()
    for v in vinculos:
        if not isinstance(v, dict):
            raise ErroMCP("Cada vínculo é {cabo, estruturas, modo}.")
        modo = str(v.get("modo") or "substituir").strip().lower()
        if modo not in ("substituir", "acrescentar", "remover"):
            raise ErroMCP("modo: substituir, acrescentar ou remover.")
        t, ic = _local(v.get("cabo"))
        if t != "cabos" or ic >= len(cabos) or not str((cabos[ic] or {}).get("ativo") or "").strip():
            raise ErroMCP(f"{v.get('cabo')} não é um cabo desta obra.")
        estr = v.get("estruturas") or []
        if not isinstance(estr, list) or len(estr) > LIMITE_VINCULO or (not estr and modo != "substituir"):
            raise ErroMCP(f"{v.get('cabo')}: estruturas = lista de O<n> (até {LIMITE_VINCULO}).")
        ids = []
        for e in estr:
            u = _unidade(e, outros)
            if u not in ids:
                ids.append(u)
        atuais = list(cabos[ic].get("vinculoEstruturas") or [])
        if modo == "substituir":
            novos = ids
        elif modo == "acrescentar":
            novos = atuais + [u for u in ids if u not in atuais]
        else:
            novos = [u for u in atuais if u not in ids]
        cabos[ic]["vinculoEstruturas"] = novos
        tocados_c.add(ic)
        tocadas_e |= set(novos) | set(atuais)
        feitos.append({"cabo": _id("cabos", ic), "antes": [_id_unidade_txt(x) for x in atuais], "depois": [_id_unidade_txt(x) for x in novos]})
    _gravar(s, o, snap, f"vincular {len(feitos)} cabo(s)", fonte)
    try:
        r = _resumo_vinculos(snap, _analise(s, snap, fonte), so_cabos=tocados_c, so_ests=tocadas_e)
    except Exception:  # noqa: BLE001 — sem a configuração de vínculo, devolve só o que foi feito
        r = {}
    return {"obra": o["id"], "feitos": feitos, **r, "desfazer": "desfazer(obra) volta tudo desta chamada."}


def _postes_da_obra(outros) -> list:
    """Postes com coordenada (`_poste` das linhas de Demais Ativos), agrupando as linhas do mesmo ponto; o nome é o @P<n> da linha, se houver."""
    from services.vinculacao_regras import _par
    grupos = []
    for i, r in enumerate(outros):
        p = _par((r or {}).get("_poste"))
        if not p:
            continue
        g = next((g for g in grupos if abs(g["xy"][0] - p[0]) < 0.05 and abs(g["xy"][1] - p[1]) < 0.05), None)
        if g is None:
            g = {"xy": p, "linhas": [], "nome": ""}
            grupos.append(g)
        g["linhas"].append(i)
        txt = str((r or {}).get("ativo") or "").strip()
        if txt.startswith("@") and not g["nome"]:
            g["nome"] = txt
    return grupos


def ver_geometria(s: Sessao, obra: str, cabos: list = None, so_pendentes: bool = True, raio: float = 15.0, fonte: Fonte = FONTE) -> dict:
    """Geometria do desenho guardada na obra: para cada cabo, as 2 pontas e os postes mais perto de cada uma (distância em unidades do desenho,
    as linhas de Demais Ativos daquele poste e o que já está vinculado). Serve para decidir as pontas de um vínculo como no Mapa."""
    from services.vinculacao_regras import _par
    o = _obra(s, obra, fonte)
    snap = _snap(o)
    lista_c, outros = snap["cabos"]["data"], snap["outros"]["data"]
    postes = _postes_da_obra(outros)
    if not postes:
        raise ErroMCP("Esta obra não tem coordenadas (criada à mão ou pelo agente): não há geometria para consultar.")
    try:
        estado = {c["id"]: c for c in _resumo_vinculos(snap, _analise(s, snap, fonte))["cabos"]}
    except Exception:  # noqa: BLE001 — sem a configuração de vínculo: o vínculo gravado, sem o estado
        estado = {_id("cabos", i): {"id": _id("cabos", i), "estado": None, "liga_em": [_id_unidade_txt(x) for x in (c or {}).get("vinculoEstruturas") or []]}
                  for i, c in enumerate(lista_c)}
    alvo = {str(x).strip().upper() for x in (cabos or []) if str(x).strip()}

    def nome(g):
        return g["nome"] or _linha_txt(outros[g["linhas"][0]])["ativo"]

    def perto(pt):
        ds = sorted(((((pt[0] - g["xy"][0]) ** 2 + (pt[1] - g["xy"][1]) ** 2) ** 0.5, gi) for gi, g in enumerate(postes)), key=lambda x: x[0])
        sel = [(d, postes[gi]) for d, gi in ds[:3] if d <= raio]
        if not sel:
            d, gi = ds[0]
            return [{"poste": nome(postes[gi]), "dist": round(d, 1), "linhas": [_id("outros", i) for i in postes[gi]["linhas"]], "longe": True}]
        return [{"poste": nome(g), "dist": round(d, 1), "linhas": [_id("outros", i) for i in g["linhas"]]} for d, g in sel]

    saida = []
    for ic, c in enumerate(lista_c):
        cid = _id("cabos", ic)
        if alvo and cid not in alvo:
            continue
        st = estado.get(cid)
        if not alvo and so_pendentes and (not st or st.get("estado") == "ok" or str(c.get("operacao") or "").upper() == "F"):
            continue
        g = c.get("_geo")
        pts = [p for p in (_par(x) for x in (g if isinstance(g, (list, tuple)) else [])) if p]
        item = {"id": cid, "operacao": c.get("operacao"), "ativo": c.get("ativo"), "liga_em": (st or {}).get("liga_em", []), "estado": (st or {}).get("estado")}
        if len(pts) < 2:
            item["geometria"] = "sem coordenadas"
        else:
            comp = sum(((pts[k + 1][0] - pts[k][0]) ** 2 + (pts[k + 1][1] - pts[k][1]) ** 2) ** 0.5 for k in range(len(pts) - 1))
            item.update({"comprimento_desenho": round(comp, 1), "ponta1": perto(pts[0]), "ponta2": perto(pts[-1])})
        saida.append(item)
    return {"obra": o["id"], "postes_com_coordenada": len(postes), "cabos": saida,
            "dica": "Cada ponta lista os postes mais perto (dist em unidades do desenho). Use vincular_varios com as estruturas da linha do poste."}


# ───────────────────────── leitura de DWG/DXF pelo plugin do nanoCAD (TASK-323) ─────────────────────────
def _resumo_pedido(p) -> dict:
    saida = {"pedido": p["id"], "estado": p["estado"], "arquivo": p["parametros"].get("arquivo"), "criado_em": p["criado_em"]}
    r = p.get("resultado") or {}
    if p["estado"] == "concluido":
        saida.update({"obra": r.get("obra"), "nome": r.get("nome"), "cabos": r.get("cabos"), "outros": r.get("outros"), "resumo": r.get("resumo"),
                      "proximo_passo": "analisar_vinculos(obra) e validar_obra(obra); corrigir o que faltar."})
    elif p["estado"] == "erro":
        saida["mensagem"] = r.get("mensagem")
    else:
        saida["proximo_passo"] = "O plugin ainda está lendo: chame ver_pedido_plugin(pedido) daqui a pouco."
    return saida


def _esperar(pedido_id, uid, espera) -> dict:
    import time
    from services import pedidos_plugin
    fim = time.time() + max(0, min(int(espera or 0), 55))
    while True:
        p = pedidos_plugin.obter(pedido_id, uid)
        if p["estado"] in ("concluido", "erro") or time.time() >= fim:
            return p
        time.sleep(1)


def ler_desenho_no_plugin(s: Sessao, arquivo: str, nome: str = None, cercas: bool = True, cadsuite: bool = False,
                          combinada: bool = False, por_tracado: bool = False, espera: int = 50) -> dict:
    """Pede ao plugin do nanoCAD (aberto e conectado, mesmo usuário) que abra o DWG/DXF e leia com o leitor dele; a leitura vira uma obra nova."""
    from services import pedidos_plugin
    _exigir_escrita()
    caminho = os.path.abspath(str(arquivo or "").strip().strip('"'))
    if not caminho.lower().endswith((".dwg", ".dxf")):
        raise ErroMCP("Informe o caminho de um arquivo .dwg ou .dxf deste computador.")
    if not os.path.isfile(caminho):
        raise ErroMCP(f"Arquivo não encontrado neste computador: {caminho}")
    if not pedidos_plugin.plugin_ativo(s.uid):
        raise ErroMCP("O plugin do nanoCAD não está conectado: abra o nanoCAD, carregue o plugin e conecte ao OrçaCore (ORC_CONECTAR) com o mesmo usuário.")
    parametros = {"arquivo": caminho, "nome": (str(nome).strip()[:120] if nome else None), "cercas": bool(cercas), "cadsuite": bool(cadsuite),
                  "combinada": bool(combinada and cadsuite), "por_tracado": bool(por_tracado and combinada and cadsuite)}
    try:
        p = pedidos_plugin.criar(s.uid, s.projeto, parametros)
    except pedidos_plugin.ErroPedido as e:
        raise ErroMCP(str(e))
    s._ctx.clear()
    return _resumo_pedido(_esperar(p["id"], s.uid, espera))


def ver_pedido_plugin(s: Sessao, pedido: int, espera: int = 40) -> dict:
    from services import pedidos_plugin
    try:
        return _resumo_pedido(_esperar(int(pedido), s.uid, espera))
    except (pedidos_plugin.ErroPedido, ValueError) as e:
        raise ErroMCP(str(e))
