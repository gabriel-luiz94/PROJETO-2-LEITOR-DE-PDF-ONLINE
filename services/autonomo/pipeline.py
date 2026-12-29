"""
services/autonomo/pipeline.py — Pipeline autônomo SEM TELA e SEM IA (TASK-031, fase B).

ler → processar (leitor) → montar tabelas → ramais → validar → ajustar → [confirmação de exclusões] → Totalizadora → orçamento → obra + pasta.

Decisões do usuário (TASK-031): ajustes que NÃO excluem são aplicados sozinhos; os que EXCLUEM linhas ou itens (`excluir_linhas`,
`remover_ativo`) deixam o arquivo "aguardando_confirmacao" — nada é excluído nem orçado até alguém responder (`confirmar`, "Sim" ou
"Sim para todos" = todas as pendências do arquivo; `rejeitar`). Erro de validação sem correção: salva "com_pendencias" com relatório.
O backend guarda as tabelas ORIGINAIS e o diff e reaplica do zero a cada decisão/reversão (ids posicionais não se desencontram).
Nenhuma chamada à IA aqui: nada importa routers/ai_chat, validacao_ia ou correcao_ia (há teste).
"""
import hashlib
import json
import os
import time
from dataclasses import dataclass, field
from datetime import datetime

from services.ajustes_planilhas import ajustar, validar_receitas
from services.anotacao_outros import contexto_da_base
from services.autonomo import config_autonomo, confianca, execucoes, saida
from services.autonomo.aplicar import aplicar_operacoes
from services.autonomo.leitor_js import obter_leitor
from services.autonomo.montagem import montar_tabelas_com_origens
from services.autonomo.ramais import aviso_retensionamento, linhas_ramais, linhas_ramais_de_peca, usa_ativos_de_peca
from services.autonomo.totalizadora import REGRA_PADRAO, montar_totalizadora, normalizar_para_json, payload_calculo
from services.autonomo.vinculacao import avaliar_vinculacao, itens_vinculo_para_totalizadora, tentar_vincular_automaticamente
from services.orcamento_calc import processar_calculo
from services.regras_dominio import avaliar
from services.validacao_planilhas import resumir, validar_planilhas

ACOES_DESTRUTIVAS = {"excluir_linhas", "remover_ativo"}
LIMITE_ACOES_AUTONOMO = 300   # a cadeia de todos os ajustes habilitados (nas rotas/tela o limite é 50); projetos reais passam de 50
LIMITE_BYTES = 200 * 1024 * 1024
EXTENSOES = (".dxf", ".pdf", ".dwg")


class ErroPipeline(Exception):
    """Falha esperada e explicável (vira status 'erro' com a mensagem, sem derrubar a fila)."""


@dataclass
class Contexto:
    """Tudo que o pipeline precisa do banco — injetável nos testes."""
    projeto_codigo: str
    projeto_nome: str
    user_id: str
    regras_proc: list = field(default_factory=list)
    regras_cls: list = field(default_factory=list)
    regras_conversao: list = field(default_factory=list)
    base_orcamento: list = field(default_factory=list)
    regras_dominio: list = field(default_factory=list)
    grupos: dict = field(default_factory=dict)
    receitas: list = field(default_factory=list)      # ajustes efetivos habilitados do projeto (ativa e não ocultos)
    regras_vinculacao: list = field(default_factory=list)  # TASK-036 (regras antigas; migradas quando não há `vinculacao_cfg`)
    vinculacao_cfg: dict = None                            # TASK-084: Tabela de Cabos + Tabela de Estruturas + scripts do projeto
    leitor: object = None


def carregar_contexto(projeto_codigo: str, user_id: str) -> Contexto:
    """Monta o contexto a partir do banco (mesmas fontes que a tela usa)."""
    import database
    from services.prazo import verificar_prazo
    from routers.regras import get_regras_conversao
    from routers.regras_leitor import _get_regras
    from routers.regras_vinculacao import _get_regras as _get_regras_vinculacao
    from routers.vinculacao_config import obter_config as _obter_vinculacao_cfg
    from routers.validacao_ajustes import ajustes_efetivos
    from routers.validacao_regras import regras_efetivas
    from services.sync_service import get_merged_orcamento

    conn = database.get_row_connection()
    try:
        r = conn.execute("SELECT nome FROM projetos WHERE codigo = ?", (projeto_codigo,)).fetchone()
    finally:
        conn.close()
    if not r:
        raise ErroPipeline(f"Projeto '{projeto_codigo}' não cadastrado.")
    verificar_prazo()
    regras_dominio, grupos, _ = regras_efetivas(projeto_codigo)
    verificar_prazo()
    receitas = [x for x in ajustes_efetivos(projeto_codigo) if x.get("ativa") and not x.get("oculta")]
    verificar_prazo()
    conversao = (get_regras_conversao(projeto_codigo) or {}).get("regras") or [dict(REGRA_PADRAO)]
    verificar_prazo()
    regras_proc = _get_regras("processamento", projeto_codigo)
    verificar_prazo()
    regras_cls = _get_regras("classificacao", projeto_codigo)
    verificar_prazo()
    base = get_merged_orcamento(user_id)
    verificar_prazo()
    regras_vinculacao = _get_regras_vinculacao(projeto_codigo)
    verificar_prazo()
    return Contexto(projeto_codigo=projeto_codigo, projeto_nome=r["nome"], user_id=user_id,
                    regras_proc=regras_proc, regras_cls=regras_cls, regras_conversao=conversao, base_orcamento=base,
                    regras_dominio=regras_dominio, grupos=grupos, receitas=receitas,
                    regras_vinculacao=regras_vinculacao, vinculacao_cfg=_obter_vinculacao_cfg(projeto_codigo))


# ── vínculo cabo<->estrutura (TASK-036/084) ───────────────────────────────────────────────────────────
SCRIPT_VINCULO_PADRAO = {"versao": 1, "conflitos": "ignorar", "passos": [{"nome": "Vínculo automático padrão", "modo": "proximidade"}]}


def _cfg_vinculo(ctx) -> dict:
    """Configuração efetiva: a do projeto (tabelas + scripts) ou, na falta dela, a migração das regras antigas."""
    from services.vinculacao_regras import config_de_legado, normalizar_config
    return normalizar_config(ctx.vinculacao_cfg) if ctx.vinculacao_cfg is not None else config_de_legado(ctx.regras_vinculacao)


def _vincular(ctx, cabos, outros) -> dict:
    """Roda o 1º script do projeto (ou o padrão: proximidade com as duas tabelas) sobre as tabelas FINAIS; só vincula cabo sem vínculo."""
    from services.autonomo.montagem import prefixo_cabo
    from services.autonomo.vinculacao import codigo_estrutura, codigos_estrutura
    from services.vinculacao_regras import executar_script, validar_script
    cfg = _cfg_vinculo(ctx)
    script = next((s["script"] for s in cfg["scripts"] if isinstance(s.get("script"), dict) and not validar_script(s["script"])), SCRIPT_VINCULO_PADRAO)
    r = executar_script(script, cabos, outros, cfg, prefixo_cabo, codigo_estrutura, aplicar=True, codigos_fn=codigos_estrutura)
    sem_coord = sum(1 for x in r["sem_candidato"] if x["motivo"] == "cabo sem coordenada")
    return {"vinculados": len(r["vinculos"]), "ja_tinham": sum(p["ja_tinham"] for p in r["passos"]), "sem_candidato": len(r["sem_candidato"]) - sem_coord,
            "sem_coordenada": sem_coord}


def _achados_vinculo(ctx, cabos, outros) -> list:
    from services.autonomo.montagem import prefixo_cabo
    from services.autonomo.vinculacao import codigo_estrutura, codigos_estrutura
    from services.vinculacao_regras import achados
    return achados(cabos, outros, _cfg_vinculo(ctx), prefixo_cabo, codigo_estrutura, codigos_estrutura)


# ── utilidades ──────────────────────────────────────────────────────────────
def hash_arquivo(caminho: str) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco in iter(lambda: f.read(1024 * 1024), b""):
            h.update(bloco)
    return h.hexdigest()


def _ler_dxf_de_bytes(conteudo: bytes) -> list:
    import tempfile
    import ezdxf
    from services.dxf_service import extract_dxf_content
    with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
        tmp.write(conteudo)
        tmp_path = tmp.name
    try:
        return extract_dxf_content(ezdxf.readfile(tmp_path))
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def ler_arquivo(caminho: str) -> list:
    """Extrai os itens {pagina, texto, cor, layer} do DXF/PDF/DWG (as mesmas funções de POST /upload).

    DWG (TASK-043): convertido para DXF via CloudConvert antes de extrair — único caso aqui que
    depende de internet/chave (routers/upload.py:resolver_chave_cloudconvert, sem header possível
    neste pipeline em segundo plano: só chave salva ou padrão do ambiente)."""
    ext = os.path.splitext(caminho)[1].lower()
    if ext not in EXTENSOES:
        raise ErroPipeline(f"Tipo de arquivo não suportado: '{ext}' (use .dxf, .pdf ou .dwg).")
    if os.path.getsize(caminho) > LIMITE_BYTES:
        raise ErroPipeline("Arquivo grande demais (limite de 200 MB).")
    try:
        if ext == ".dwg":
            from services.cloudconvert_service import ErroConversaoDwg, converter_dwg_para_dxf
            from routers.upload import resolver_chave_cloudconvert
            chave, _origem = resolver_chave_cloudconvert(None)
            with open(caminho, "rb") as f:
                conteudo_dwg = f.read()
            try:
                dxf_bytes = converter_dwg_para_dxf(conteudo_dwg, os.path.basename(caminho), chave)
            except ErroConversaoDwg as e:
                raise ErroPipeline(str(e)) from e
            return _ler_dxf_de_bytes(dxf_bytes)
        if ext == ".dxf":
            import ezdxf
            from services.dxf_service import extract_dxf_content
            return extract_dxf_content(ezdxf.readfile(caminho))
        import pymupdf
        from services.pdf_service import extract_pdf_content
        with pymupdf.open(caminho) as doc:
            return extract_pdf_content(doc)
    except ErroPipeline:
        raise
    except Exception as e:  # noqa: BLE001 — arquivo corrompido não pode derrubar a fila
        raise ErroPipeline(f"Não foi possível ler o arquivo: {e}") from e


def _destrutiva(op: dict, acoes: list) -> bool:
    return op["op"] == "excluir" or any(acoes[k]["acao"] in ACOES_DESTRUTIVAS for k in op.get("acoes", []) if 0 <= k < len(acoes))


def _frase_op(op: dict) -> str:
    v = lambda x: f"{x.get('operacao') or '·'} {x.get('ativo') or '(vazio)'}"  # noqa: E731
    if op["op"] == "excluir":
        return f"Excluir {op['linha_id']}: {v(op['antes'])}"
    if op["op"] == "editar":
        return f"Editar {op['linha_id']}: {v(op['antes'])} → {v(op['depois'])}"
    if op["op"] == "inserir":
        return f"Inserir ({op['tabela']}): {v(op['depois'])}"
    return f"Reordenar {op['tabela']}"


class _Etapas:
    def __init__(self):
        self.lista = []

    def __call__(self, nome):
        etapas = self

        class _Ctx:
            def __enter__(self):
                self.t = time.time()
                self.item = {"etapa": nome, "status": "ok", "ms": 0}
                etapas.lista.append(self.item)
                return self.item

            def __exit__(self, tipo, valor, tb):
                self.item["ms"] = round((time.time() - self.t) * 1000)
                if tipo is not None:
                    self.item["status"] = "erro"
                    self.item["detalhe"] = str(valor)
                return False
        return _Ctx()


def _validar(ctx: Contexto, cabos: list, outros: list) -> list:
    return validar_planilhas(cabos, outros) + avaliar(ctx.regras_dominio, cabos, outros, ctx.grupos)


def _salvar_obra(obra_id: str, nome: str, projeto: str, user_id: str, dados: dict) -> None:
    """Mesma gravação de POST /api/obras (SQLite + Supabase quando disponível). Sempre PARTICULAR do usuário dono (TASK-057)."""
    from routers.obras import gravar_obra
    gravar_obra({"user_id": user_id}, {"id": obra_id, "nome": nome, "data": datetime.now().strftime("%d/%m/%Y, %H:%M:%S"),
                                       "dados_json": json.dumps(dados, ensure_ascii=False), "projeto": projeto, "publica": False})


# ── fluxo ───────────────────────────────────────────────────────────────────
def processar_arquivo(caminho: str, projeto_codigo: str, user_id: str, pasta_saida: str, ctx: Contexto = None, forcar: bool = False) -> dict:
    """Processa UM arquivo. Devolve a execução (dict). Nunca levanta por falha do arquivo: o erro vira status 'erro'."""
    if not os.path.isfile(caminho):
        raise FileNotFoundError(caminho)
    h = hash_arquivo(caminho)
    if not forcar:
        anterior = execucoes.buscar_por_hash(h, projeto_codigo)
        if anterior:
            return {**anterior, "duplicado": True}
    exec_id = execucoes.criar(os.path.basename(caminho), h, projeto_codigo, user_id)
    execucoes.atualizar(exec_id, arquivo_caminho=os.path.abspath(caminho))
    pasta = saida.pasta_da_execucao(pasta_saida, projeto_codigo, caminho, exec_id)
    etapas = _Etapas()
    try:
        ctx = ctx or carregar_contexto(projeto_codigo, user_id)
        leitor = ctx.leitor or obter_leitor()
        ctx.leitor = leitor
        with etapas("ler") as e:
            itens = ler_arquivo(caminho)
            e["detalhe"] = {"itens": len(itens)}
            if not itens:
                raise ErroPipeline("O arquivo não tem texto para processar.")
        if not ctx.regras_proc and not ctx.regras_cls:
            raise ErroPipeline(f"O projeto '{projeto_codigo}' não tem regras do leitor cadastradas.")
        with etapas("montar") as e:
            tabelas, origens = montar_tabelas_com_origens(itens, ctx.regras_proc, ctx.regras_cls, leitor)
            e["detalhe"] = {k: len(v) for k, v in tabelas.items()}
        with etapas("ramais") as e:      # decisão do usuário: os ramais ENTRAM no orçamento autônomo (como o botão "Adicionar" do modal RAMAIS)
            textos = [r["texto"] for r in tabelas.get("ramais", [])]
            de_peca = usa_ativos_de_peca(contexto_da_base(ctx.base_orcamento, ctx.projeto_nome), ctx.projeto_nome)      # TASK-346
            aviso_retens = aviso_retensionamento(tabelas.get("cabos"), ctx.base_orcamento) if de_peca else None      # TASK-349
            novas = (linhas_ramais_de_peca if de_peca else linhas_ramais)(textos)
            tabelas["outros"] = tabelas["outros"] + novas
            e["detalhe"] = {"itens_ramais": len(tabelas.get("ramais", [])), "linhas_geradas": len(novas)}
        with etapas("validar_antes") as e:
            antes = _validar(ctx, tabelas["cabos"], tabelas["outros"])
            e["detalhe"] = resumir(antes)
        with etapas("ajustar") as e:
            acoes, ignorados = [], []
            for r in ctx.receitas:
                erros = validar_receitas([r], ctx.grupos)
                if erros:
                    ignorados.append({"ajuste": r.get("id"), "erros": erros})
                else:
                    acoes += r.get("acoes") or []
            if len(acoes) > LIMITE_ACOES_AUTONOMO:
                raise ErroPipeline(f"Ajustes habilitados somam {len(acoes)} ações (máx. {LIMITE_ACOES_AUTONOMO} em cadeia no modo autônomo).")
            try:
                diff = ajustar(acoes, tabelas["cabos"], tabelas["outros"], ctx.grupos, LIMITE_ACOES_AUTONOMO) if acoes else \
                    {"operacoes": [], "descartadas": [], "avisos": [], "resumo": {}}
            except ValueError as ve:
                raise ErroPipeline(f"Os ajustes não puderam ser calculados: {ve.args[0] if ve.args else ve}") from ve
            if aviso_retens:
                diff = {**diff, "avisos": list(diff["avisos"]) + [aviso_retens]}
            ops = diff["operacoes"]
            pendentes = [i for i, op in enumerate(ops) if _destrutiva(op, acoes)]
            e["detalhe"] = {"operacoes": len(ops), "pendentes_de_confirmacao": len(pendentes), "descartadas": len(diff["descartadas"]),
                            "ajustes_ignorados": ignorados}
        auto = confianca.decidir_autoconfirmacao(user_id, projeto_codigo, os.path.basename(caminho), len(tabelas["cabos"]) + len(tabelas["outros"]),
                                                 len(pendentes), config_autonomo.carregar()) if pendentes else None
        info_confianca = None if auto is None else {"auto": auto["auto"], "motivo": auto["motivo"], "estado": auto["estado"]}
        execucoes.atualizar(exec_id, pasta_saida=pasta, originais=tabelas, itens_origem=origens,
                            diff={"operacoes": ops, "acoes": acoes, "descartadas": diff["descartadas"], "avisos": diff["avisos"],
                                  "frases": [_frase_op(op) for op in ops]},
                            decisoes={"pendentes": pendentes, "confirmadas": list(pendentes) if auto and auto["auto"] else [], "rejeitadas": []},
                            relatorio={"etapas": etapas.lista, "validacao_antes": resumir(antes), "ajustes_ignorados": ignorados, "confianca": info_confianca})
        if pendentes and auto["auto"]:
            _finalizar(exec_id, ctx, pasta)           # exclusões confirmadas sozinhas: confiança alta e nada anormal (registrado no relatório)
            ex_fim = execucoes.buscar(exec_id)
            if ex_fim["status"] in ("ok", "com_pendencias"):
                execucoes.atualizar(exec_id, mensagem=f"{ex_fim['mensagem']} {len(pendentes)} exclusão(ões) confirmada(s) automaticamente (confiança {round(auto['estado']['taxa'] * 100)}%).")
        elif pendentes:
            _gravar_pendencias(exec_id, pasta)
            execucoes.atualizar(exec_id, status="aguardando_confirmacao",
                                mensagem=f"{len(pendentes)} exclusão(ões) aguardando confirmação.")
        else:
            _finalizar(exec_id, ctx, pasta)
    except Exception as e:  # noqa: BLE001
        msg = str(e) if isinstance(e, ErroPipeline) else f"Erro inesperado: {type(e).__name__}"
        execucoes.atualizar(exec_id, status="erro", mensagem=msg,
                            relatorio={"etapas": etapas.lista, "erro": msg})
        if not isinstance(e, ErroPipeline):
            import logging
            logging.getLogger(__name__).exception("Falha inesperada no modo autônomo (execução %s)", exec_id)
    return execucoes.buscar(exec_id)


def _gravar_pendencias(exec_id: str, pasta: str) -> None:
    ex = execucoes.buscar(exec_id)
    ops = ex["diff"]["operacoes"]
    lista = [{"indice": i, "descricao": ex["diff"]["frases"][i], "operacao": ops[i]} for i in ex["decisoes"]["pendentes"]]
    saida.gravar(pasta, tabelas=ex["originais"], pendencias=lista, relatorio={"status": "aguardando_confirmacao", **(ex["relatorio"] or {})})


def _finalizar(exec_id: str, ctx: Contexto, pasta: str, reverter: bool = False) -> None:
    """Aplica o que foi decidido sobre as tabelas ORIGINAIS, gera Totalizadora/orçamento, salva obra e pasta e fecha a execução."""
    ex = execucoes.buscar(exec_id)
    ops, dec = ex["diff"]["operacoes"], ex["decisoes"]
    etapas = _Etapas()
    etapas.lista = list((ex["relatorio"] or {}).get("etapas", []))
    if reverter:
        escolhidas = set()
    else:
        escolhidas = {i for i in range(len(ops)) if i not in set(dec["pendentes"])} | set(dec["confirmadas"])
    with etapas("aplicar") as e:
        r = aplicar_operacoes(ex["originais"]["cabos"], ex["originais"]["outros"], ops, escolhidas, ctx.regras_cls, ctx.leitor or obter_leitor())
        cabos, outros = r["cabos"], r["outros"]
        e["detalhe"] = {"aplicadas": r["aplicadas"], "ignoradas": r["ignoradas"], "rejeitadas": len(dec["rejeitadas"]) if not reverter else 0}
    with etapas("vincular") as e:
        # TASK-036: auto-link por coordenada sobre as tabelas FINAIS (depois do diff aplicado) — nunca antes, para não
        # correr o risco de `vinculoEstruturas` (índices em `outros`) ficar desalinhado por uma exclusão do ajuste.
        e["detalhe"] = _vincular(ctx, cabos, outros)
    with etapas("validar_depois") as e:
        achados_vinculo = _achados_vinculo(ctx, cabos, outros)
        depois = _validar(ctx, cabos, outros) + achados_vinculo
        e["detalhe"] = resumir(depois)
    with etapas("totalizadora") as e:
        itens_vinculo = itens_vinculo_para_totalizadora(cabos, outros)
        tot_bruta = montar_totalizadora(cabos, outros, ctx.regras_conversao, ctx.base_orcamento, ctx.projeto_nome, itens_vinculo=itens_vinculo, cfg_vinculo=_cfg_vinculo(ctx))
        payload = payload_calculo(tot_bruta)
        totalizadora = normalizar_para_json(tot_bruta)
        e["detalhe"] = {"linhas": len(totalizadora)}
    with etapas("orcamento") as e:
        orcamento = processar_calculo(payload["cabos"], payload["outros"], ctx.projeto_nome, ctx.base_orcamento)
        e["detalhe"] = {"linhas": len(orcamento["resultado"]), "nao_encontrados": len(orcamento["nao_encontrados"])}
    obra_id = f"auto_{exec_id}"
    with etapas("salvar") as e:
        nome = f"[Autônomo] {os.path.splitext(ex['arquivo'])[0]}" + (" (original)" if reverter else "")
        snapshot = {"cabos": {"bodyId": "body-cabos", "data": cabos}, "outros": {"bodyId": "body-outros", "data": outros},
                    "totalizadora": {"bodyId": "body-totalizadora", "data": totalizadora},
                    "regras": {"bodyId": "body-regras", "data": ctx.regras_conversao},
                    "autonomo": {"execucao_id": exec_id, "arquivo": ex["arquivo"], "revertida": reverter}}
        _salvar_obra(obra_id, nome, ex["projeto_codigo"], ex["user_id"], snapshot)
        ex_diff = ex["diff"]
        relatorio = {
            "execucao_id": exec_id, "arquivo": ex["arquivo"], "projeto": ex["projeto_codigo"], "etapas": etapas.lista,
            "validacao_antes": (ex["relatorio"] or {}).get("validacao_antes"), "validacao_depois": resumir(depois),
            "confianca": (ex["relatorio"] or {}).get("confianca"),
            "achados_restantes": depois, "ajustes_ignorados": (ex["relatorio"] or {}).get("ajustes_ignorados", []),
            "ajustes": {"aplicados": [ex_diff["frases"][i] for i in sorted(escolhidas)], "rejeitados": [ex_diff["frases"][i] for i in dec["rejeitadas"]]
                        if not reverter else [], "descartados": ex_diff["descartadas"], "avisos": ex_diff["avisos"],
                        "ignorados_por_linha_alterada": r["ignoradas_detalhe"]},
            "orcamento": {"linhas": len(orcamento["resultado"]), "nao_encontrados": sorted(orcamento["nao_encontrados"])},
            "obra_id": obra_id,
        }
    pendencia = bool(resumir(depois).get("erro")) or bool(ex_diff["descartadas"]) or bool(r["ignoradas"]) \
        or bool(dec["rejeitadas"] and not reverter) or bool(orcamento["nao_encontrados"])
    status = "revertida" if reverter else ("com_pendencias" if pendencia else "ok")
    relatorio["status"] = status
    saida.gravar(pasta, tabelas={"cabos": cabos, "outros": outros, "ramais": ex["originais"].get("ramais", [])}, totalizadora=totalizadora,
                 orcamento=orcamento, relatorio=relatorio, pendencias=[])
    execucoes.atualizar(exec_id, status=status, obra_id=obra_id, relatorio=relatorio,
                        mensagem={"ok": "Concluída.", "com_pendencias": "Concluída com pendências (veja o relatório).",
                                  "revertida": "Revertida: obra com as tabelas originais."}[status])


def _contexto_da(ex: dict, ctx: Contexto = None) -> Contexto:
    return ctx or carregar_contexto(ex["projeto_codigo"], ex["user_id"])


def _exige(exec_id: str, status: tuple) -> dict:
    ex = execucoes.buscar(exec_id)
    if not ex:
        raise ErroPipeline("Execução não encontrada.")
    if ex["status"] not in status:
        raise ErroPipeline(f"Esta execução está '{ex['status']}'; ação disponível só para: {', '.join(status)}.")
    return ex


def _decidir(exec_id: str, indices, confirmar: bool, ctx: Contexto = None) -> dict:
    ex = _exige(exec_id, ("aguardando_confirmacao",))
    dec = ex["decisoes"]
    pendentes = [i for i in dec["pendentes"] if i not in dec["confirmadas"] and i not in dec["rejeitadas"]]
    alvo = pendentes if indices is None else list(dict.fromkeys(int(i) for i in indices))
    invalidos = [i for i in alvo if i not in pendentes]
    if invalidos:
        raise ErroPipeline(f"Índice(s) sem pendência de confirmação: {invalidos}.")
    dec["confirmadas" if confirmar else "rejeitadas"] += alvo
    execucoes.atualizar(exec_id, decisoes=dec)
    restantes = [i for i in dec["pendentes"] if i not in dec["confirmadas"] and i not in dec["rejeitadas"]]
    if restantes:
        execucoes.atualizar(exec_id, mensagem=f"{len(restantes)} exclusão(ões) ainda aguardando confirmação.")
        _gravar_pendencias(exec_id, ex["pasta_saida"])
    else:
        try:
            _finalizar(exec_id, _contexto_da(ex, ctx), ex["pasta_saida"])
        except Exception as e:  # noqa: BLE001
            execucoes.atualizar(exec_id, status="erro", mensagem=f"Falha ao concluir após a decisão: {e}")
    return execucoes.buscar(exec_id)


def confirmar(exec_id: str, indices=None, ctx: Contexto = None) -> dict:
    """'Sim' (indices) ou 'Sim para todos' (indices=None: todas as exclusões pendentes DESTE arquivo). Termina o pipeline quando nada mais pende."""
    return _decidir(exec_id, indices, True, ctx)


def rejeitar(exec_id: str, indices=None, ctx: Contexto = None) -> dict:
    """'Não': as exclusões indicadas (ou todas) NÃO são aplicadas; o arquivo termina marcado 'com_pendencias'."""
    return _decidir(exec_id, indices, False, ctx)


def reverter(exec_id: str, ctx: Contexto = None) -> dict:
    """Refaz obra, orçamento e pasta com as tabelas ORIGINAIS (nenhum ajuste). Só para execuções concluídas."""
    ex = _exige(exec_id, ("ok", "com_pendencias"))
    _finalizar(exec_id, _contexto_da(ex, ctx), ex["pasta_saida"], reverter=True)
    return execucoes.buscar(exec_id)
