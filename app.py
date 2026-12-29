"""
app.py — Ponto de entrada da aplicação FastAPI (v2.0 - Profissionalizado).

Suporta dois modos de operação:
  - "desktop": app local (.exe ou dev), CORS aberto, permite /extract-local
  - "server":  deploy na nuvem, CORS restrito, HTTPS, sem acesso local
"""

import sys as _sys
if __name__ == "__main__" and len(_sys.argv) > 1 and _sys.argv[1] == "--trabalhador-cadsuite-proxy":
    from services.cadsuite_proxy import main as _proxy_main
    _sys.exit(_proxy_main(_sys.argv[2:]))

if "--trabalhador-leitor-js" in _sys.argv:   # processo filho do modo autônomo (no .exe, sys.executable é o próprio programa)
    from services.autonomo.trabalhador_js import main as _trabalhador_main
    _trabalhador_main(_sys.argv[1:])
    _sys.exit(0)

import os
import sys
import threading
import webbrowser
from fastapi import FastAPI
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware

# Configurações e Banco
from config import STATIC_DIR, NO_CACHE_HEADERS, APP_VERSION, APP_MODE, logger
from database import init_db

# Middleware de Autenticação
from middleware.auth_middleware import AuthMiddleware

# Middleware de No-Cache para HTML estático
from middleware.nocache_middleware import NoCacheHtmlMiddleware

# WebSocket
from websocket_manager import manager

# Routers
from routers import manual, obras, regras, regras_leitor, regras_vinculacao, vinculacao_config, atalhos, modais_montaveis, barra_modais, rede, recs, projetos, orcamento, ai_chat, upload, health, auth, admin, update, validacao, validacao_prompts, validacao_regras, validacao_ajustes, autonomo, aprendizado, plugin_cad


app = FastAPI(
    title="OrçaCore",
    version=APP_VERSION,
    description="Sistema profissional de leitura e análise de projetos PDF/DXF",
)

# ── CORS ────────────────────────────────────────────────────────────────────
if APP_MODE == "server":
    # Modo servidor: CORS restrito a origens conhecidas
    allowed_origins = os.environ.get("CORS_ORIGINS", "").split(",")
    allowed_origins = [o.strip() for o in allowed_origins if o.strip()]
    if not allowed_origins:
        allowed_origins = ["*"]  # Fallback temporário
else:
    # Modo desktop: CORS aberto para uso local (localhost, file://)
    allowed_origins = ["*"]

app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── Middleware de Autenticação JWT ───────────────────────────────────────────
app.add_middleware(AuthMiddleware)

# ── Middleware de No-Cache para HTML estático ──────────────────────────────
# Garante que /static/*.html nunca seja servido com cache pelo navegador.
app.add_middleware(NoCacheHtmlMiddleware)

# ── Inicialização do Banco ──────────────────────────────────────────────────
init_db()

# ── Rotas JS sem cache (devem vir ANTES do app.mount para ter prioridade) ──────
# O StaticFiles mount captura /static/* por prefixo; rotas explícitas registradas
# antes do mount têm precedência no Starlette e permitem servir com NO_CACHE_HEADERS.
from fastapi.responses import Response as _JSResponse

def _serve_js(filename: str):
    """Abre e serve um arquivo JS com cabeçalhos de no-cache."""
    js_path = os.path.join(STATIC_DIR, filename)
    if not os.path.exists(js_path):
        return HTMLResponse(f"{filename} não encontrado", status_code=404)
    with open(js_path, "r", encoding="utf-8") as f:
        return _JSResponse(content=f.read(), media_type="application/javascript", headers=NO_CACHE_HEADERS)

@app.get("/static/resumo.js")
async def serve_resumo_js():
    return _serve_js("resumo.js")

@app.get("/static/resumo_layout.js")
async def serve_resumo_layout_js():
    return _serve_js("resumo_layout.js")

@app.get("/static/janela_auxiliar.js")
async def serve_janela_auxiliar_js():
    return _serve_js("janela_auxiliar.js")


@app.get("/static/ativo_sugestao.js")
async def serve_ativo_sugestao_js():
    return _serve_js("ativo_sugestao.js")       # TASK-136

@app.get("/static/obra_params.js")
async def serve_obra_params_js():
    return _serve_js("obra_params.js")          # TASK-165


@app.get("/static/transporte.js")
async def serve_transporte_js():
    return _serve_js("transporte.js")           # TASK-245


@app.get("/static/orcaview_app.js")
async def serve_orcaview_app_js():
    return _serve_js("orcaview_app.js")         # TASK-259


@app.get("/static/dwg_local.js")
async def serve_dwg_local_js():
    return _serve_js("dwg_local.js")            # TASK-258


@app.get("/static/dwg_worker.js")
async def serve_dwg_worker_js():
    return _serve_js("dwg_worker.js")           # TASK-258


@app.get("/static/cava_rocha.js")
async def serve_cava_rocha_js():
    return _serve_js("cava_rocha.js")           # TASK-248

@app.get("/static/ativo_status.js")
async def serve_ativo_status_js():
    return _serve_js("ativo_status.js")         # TASK-167

@app.get("/static/avulsos_ficticia.js")
async def serve_avulsos_ficticia_js():
    return _serve_js("avulsos_ficticia.js")     # TASK-171


@app.get("/static/projeto.js")
async def serve_projeto_js():
    return _serve_js("projeto.js")              # TASK-154


@app.get("/static/abrir_na_app.js")
async def serve_abrir_na_app_js():
    return _serve_js("abrir_na_app.js")         # TASK-128


@app.get("/static/campos_segredo.js")
async def serve_campos_segredo_js():
    return _serve_js("campos_segredo.js")       # TASK-128


@app.get("/static/marca.js")
async def serve_marca_js():
    return _serve_js("marca.js")                # TASK-132


@app.get("/static/plugin_nanocad.js")
async def serve_plugin_nanocad_js():
    return _serve_js("plugin_nanocad.js")       # TASK-131


@app.get("/static/barra_modais.js")
async def serve_barra_modais_js():
    return _serve_js("barra_modais.js")         # TASK-117

@app.get("/static/modal_montavel_ui.js")
async def serve_modal_montavel_ui_js():
    return _serve_js("modal_montavel_ui.js")    # TASK-117

@app.get("/static/gerador_modal.js")
async def serve_gerador_modal_js():
    return _serve_js("gerador_modal.js")        # TASK-117

@app.get("/static/base_grade.js")
async def serve_base_grade_js():
    return _serve_js("base_grade.js")

@app.get("/static/script.js")
async def serve_script_js():
    return _serve_js("script.js")

@app.get("/static/login.js")
async def serve_login_js():
    return _serve_js("login.js")

@app.get("/static/admin.js")
async def serve_admin_js():
    return _serve_js("admin.js")

@app.get("/static/autonomo.js")
async def serve_autonomo_js():
    return _serve_js("autonomo.js")

@app.get("/static/voz.js")
async def serve_voz_js():
    return _serve_js("voz.js")

@app.get("/static/painel_regras.js")
async def serve_painel_regras_js():
    return _serve_js("painel_regras.js")

@app.get("/static/regras_arquivo.js")
async def serve_regras_arquivo_js():
    return _serve_js("regras_arquivo.js")

@app.get("/static/painel_ajustes.js")
async def serve_painel_ajustes_js():
    return _serve_js("painel_ajustes.js")

@app.get("/static/painel_prompts.js")
async def serve_painel_prompts_js():
    return _serve_js("painel_prompts.js")

@app.get("/static/regras_editor.js")
async def serve_regras_editor_js():
    return _serve_js("regras_editor.js")

@app.get("/static/ler_projeto.js")
async def serve_ler_projeto_js():
    return _serve_js("ler_projeto.js")

@app.get("/static/ativo_parametros.js")
async def serve_ativo_parametros_js():
    return _serve_js("ativo_parametros.js")


@app.get("/static/ativo_avaliar.js")
async def serve_ativo_avaliar_js():
    return _serve_js("ativo_avaliar.js")       # TASK-123


@app.get("/static/ativo_dica.js")
async def serve_ativo_dica_js():
    return _serve_js("ativo_dica.js")          # TASK-122


@app.get("/static/regras_leitor_engine.js")
async def serve_regras_leitor_engine_js():
    # TASK-082: o motor e as regras andam juntos (regras novas com motor antigo em cache quebram a leitura), então o motor nunca fica em cache
    return _serve_js("regras_leitor_engine.js")


@app.get("/static/grupos_linhas.js")
async def serve_grupos_linhas_js():
    return _serve_js("grupos_linhas.js")        # TASK-195

@app.get("/static/resumo_rede.js")
async def serve_resumo_rede_js():
    return _serve_js("resumo_rede.js")          # TASK-192


@app.get("/static/assistente.js")
async def serve_assistente_js():
    return _serve_js("assistente.js")          # TASK-191


@app.get("/static/vinculacao_regras.js")
async def serve_vinculacao_regras_js():
    return _serve_js("vinculacao_regras.js")


@app.get("/static/mapa_layout.js")
async def serve_mapa_layout_js():
    return _serve_js("mapa_layout.js")          # TASK-225


@app.get("/static/mapa_montagem.js")
async def serve_mapa_montagem_js():
    return _serve_js("mapa_montagem.js")        # TASK-233


@app.get("/static/cabo_autocompletar.js")
async def serve_cabo_autocompletar_js():
    return _serve_js("cabo_autocompletar.js")   # TASK-243

@app.get("/static/mapa_escala.js")
async def serve_mapa_escala_js():
    return _serve_js("mapa_escala.js")          # TASK-224

@app.get("/static/vinculacao_ui.js")
async def serve_vinculacao_ui_js():
    return _serve_js("vinculacao_ui.js")


@app.get("/static/dicionario_cabos.js")
async def serve_dicionario_cabos_js():
    return _serve_js("dicionario_cabos.js")


@app.get("/static/anotacao_cabos.js")
async def serve_anotacao_cabos_js():
    return _serve_js("anotacao_cabos.js")


@app.get("/static/ativo_na_base.js")
async def serve_ativo_na_base_js():
    return _serve_js("ativo_na_base.js")

@app.get("/static/base_sinal.js")
async def serve_base_sinal_js():
    return _serve_js("base_sinal.js")


@app.get("/static/base_status.js")
async def serve_base_status_js():
    return _serve_js("base_status.js")


@app.get("/static/ativo_compacto.js")
async def serve_ativo_compacto_js():
    return _serve_js("ativo_compacto.js")


@app.get("/static/ativo_itens.js")
async def serve_ativo_itens_js():
    return _serve_js("ativo_itens.js")          # TASK-186


@app.get("/static/modais_obra_dados.js")
async def serve_modais_obra_dados_js():
    return _serve_js("modais_obra_dados.js")          # TASK-346


@app.get("/static/modais_obra_pre.js")
async def serve_modais_obra_pre_js():
    return _serve_js("modais_obra_pre.js")          # TASK-348


@app.get("/static/modais_obra.js")
async def serve_modais_obra_js():
    return _serve_js("modais_obra.js")          # TASK-346


@app.get("/static/ativo_balao.js")
async def serve_ativo_balao_js():
    return _serve_js("ativo_balao.js")          # TASK-186


@app.get("/static/ide_lista.js")
async def serve_ide_lista_js():
    return _serve_js("ide_lista.js")


@app.get("/static/base_explica.js")
async def serve_base_explica_js():
    return _serve_js("base_explica.js")


@app.get("/static/perfil_exportacao.js")
async def serve_perfil_exportacao_js():
    return _serve_js("perfil_exportacao.js")


@app.get("/static/convencao_postes.js")
async def serve_convencao_postes_js():
    return _serve_js("convencao_postes.js")


@app.get("/static/anotacao_outros.js")
async def serve_anotacao_outros_js():
    return _serve_js("anotacao_outros.js")

@app.get("/static/grade_tabela.js")
async def serve_grade_tabela_js():
    return _serve_js("grade_tabela.js")

@app.get("/static/atalhos_modal.js")
async def serve_atalhos_modal_js():
    return _serve_js("atalhos_modal.js")

@app.get("/static/gerador_modal.js")
async def serve_gerador_modal_js():
    return _serve_js("gerador_modal.js")

@app.get("/static/modal_montavel_engine.js")
async def serve_modal_montavel_engine_js():
    return _serve_js("modal_montavel_engine.js")

@app.get("/static/modal_montavel_editor.js")
async def serve_modal_montavel_editor_js():
    return _serve_js("modal_montavel_editor.js")

@app.get("/static/modal_montavel_arquivo.js")
async def serve_modal_montavel_arquivo_js():
    return _serve_js("modal_montavel_arquivo.js")

@app.get("/static/modal_montavel_ui.js")
async def serve_modal_montavel_ui_js():
    return _serve_js("modal_montavel_ui.js")

@app.get("/static/orcamento_sap.js")
async def serve_orcamento_sap_js():
    return _serve_js("orcamento_sap.js")

@app.get("/static/comparar_obras.js")
async def serve_comparar_obras_js():
    return _serve_js("comparar_obras.js")

@app.get("/static/orcamento_comparar.js")
async def serve_orcamento_comparar_js():
    return _serve_js("orcamento_comparar.js")

@app.get("/static/base_ficha_dados.js")
async def serve_base_ficha_dados_js():
    return _serve_js("base_ficha_dados.js")


@app.get("/static/base_ficha_ui.js")
async def serve_base_ficha_ui_js():
    return _serve_js("base_ficha_ui.js")


@app.get("/static/base_cadastro_dados.js")
async def serve_base_cadastro_dados_js():
    return _serve_js("base_cadastro_dados.js")


@app.get("/static/base_cadastro_ui.js")
async def serve_base_cadastro_ui_js():
    return _serve_js("base_cadastro_ui.js")


@app.get("/static/desktop_arquivos.js")
async def serve_desktop_arquivos_js():
    return _serve_js("desktop_arquivos.js")


@app.get("/static/auth_fetch.js")
async def serve_auth_fetch_js():
    return _serve_js("auth_fetch.js")

# ── OrçaView (TASK-259): o visualizador/leitor de CAD, um arquivo único (HTML) que também é baixado para uso no celular ──
ORCAVIEW_ARQUIVO = os.path.join(STATIC_DIR, "orcaview", "orcaview.html")


@app.get("/orcaview")
async def serve_orcaview():
    """O OrçaView dentro do OrçaCore (mesma origem: usa o login e as regras do projeto). Revalida a cada abertura (ETag), sem baixar de novo se não mudou."""
    if not os.path.exists(ORCAVIEW_ARQUIVO):
        return HTMLResponse("orcaview.html não encontrado", status_code=404)
    return FileResponse(ORCAVIEW_ARQUIVO, media_type="text/html; charset=utf-8", headers={"Cache-Control": "no-cache"})


@app.get("/orcaview/baixar")
async def baixar_orcaview():
    """«Baixar OrçaView»: o mesmo arquivo, para abrir offline no computador ou no celular (fora do OrçaCore ele funciona sozinho)."""
    if not os.path.exists(ORCAVIEW_ARQUIVO):
        return HTMLResponse("orcaview.html não encontrado", status_code=404)
    return FileResponse(ORCAVIEW_ARQUIVO, media_type="text/html; charset=utf-8", filename="OrçaView.html", content_disposition_type="attachment")


# ── Rotas Estáticas (Frontend) ──────────────────────────────────────────────
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

@app.get("/")
async def serve_index():
    index_path = os.path.join(STATIC_DIR, "index.html")
    if not os.path.exists(index_path): 
        return HTMLResponse("index.html não encontrado na pasta static")
    with open(index_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

@app.get("/login")
async def serve_login():
    login_path = os.path.join(STATIC_DIR, "login.html")
    if not os.path.exists(login_path): 
        return HTMLResponse("login.html não encontrado")
    with open(login_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)


@app.get("/resumo")
async def serve_resumo():
    resumo_path = os.path.join(STATIC_DIR, "resumo.html")
    if not os.path.exists(resumo_path): 
        return HTMLResponse("resumo.html não encontrado na pasta static")
    with open(resumo_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

@app.get("/resultado_orcamento")
async def serve_resultado_orcamento():
    resultado_path = os.path.join(STATIC_DIR, "resultado_orcamento.html")
    if not os.path.exists(resultado_path): 
        return HTMLResponse("resultado_orcamento.html não encontrado na pasta static")
    with open(resultado_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

@app.get("/orcamento")
async def serve_orcamento():
    orc_path = os.path.join(STATIC_DIR, "orcamento.html")
    if not os.path.exists(orc_path): 
        return HTMLResponse("orcamento.html não encontrado na pasta static")
    with open(orc_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

@app.get("/manual")
async def serve_manual():
    caminho = os.path.join(STATIC_DIR, "manual.html")
    if not os.path.exists(caminho):
        return HTMLResponse("manual.html não encontrado na pasta static")
    with open(caminho, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

@app.get("/autonomo")
async def serve_autonomo():
    caminho = os.path.join(STATIC_DIR, "autonomo.html")
    if not os.path.exists(caminho):
        return HTMLResponse("autonomo.html não encontrado na pasta static")
    with open(caminho, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

@app.get("/admin")
async def serve_admin():
    admin_path = os.path.join(STATIC_DIR, "admin.html")
    if not os.path.exists(admin_path): 
        return HTMLResponse("admin.html não encontrado na pasta static")
    with open(admin_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers=NO_CACHE_HEADERS)

# ── Endpoint de Versão ──────────────────────────────────────────────────────
@app.get("/api/version")
async def get_version():
    return {"version": APP_VERSION, "mode": APP_MODE}

# ── Endpoint de Encerramento (apenas modo desktop) ───────────────────────────
@app.get("/api/shutdown")
async def shutdown():
    """Encerra o processo do servidor. Bloqueado em modo server (segurança)."""
    if APP_MODE == "server":
        from fastapi import HTTPException
        raise HTTPException(status_code=403, detail="Encerramento remoto não permitido no modo servidor.")
    import signal
    logger.info("Encerramento solicitado pelo usuário via /api/shutdown.")
    # Agenda o encerramento em thread separada para a resposta HTTP chegar antes
    def _encerrar():
        import time
        time.sleep(0.5)
        os.kill(os.getpid(), signal.SIGTERM)
    threading.Thread(target=_encerrar, daemon=True).start()
    return {"status": "encerrando"}

# ── WebSocket ───────────────────────────────────────────────────────────────
@app.websocket("/ws")
async def websocket_endpoint(websocket):
    await manager.connect(websocket)
    try:
        while True:
            await websocket.receive_text()
    except Exception:
        manager.disconnect(websocket)

# ── Montagem dos Routers ────────────────────────────────────────────────────
app.include_router(manual.router)
app.include_router(autonomo.router)
app.include_router(aprendizado.router)
app.include_router(auth.router)
app.include_router(obras.router)
app.include_router(regras.router)
app.include_router(regras_leitor.router)
app.include_router(regras_vinculacao.router)
app.include_router(vinculacao_config.router)
from routers import pacote as _pacote_router                    # TASK-177
app.include_router(_pacote_router.router)
from routers import casos as _casos_router                       # TASK-178
app.include_router(_casos_router.router)
app.include_router(plugin_cad.router)          # TASK-104: plugin do nanoCAD (regras, versão, conferência com a base)
app.include_router(atalhos.router)
app.include_router(modais_montaveis.router)
app.include_router(barra_modais.router)           # TASK-117: configuração da barra de modais por projeto
app.include_router(rede.router)                    # TASK-121: estado da rede / cópia local (desktop)
app.include_router(recs.router)
app.include_router(projetos.router)
app.include_router(orcamento.router)
app.include_router(ai_chat.router)
from routers import assistente as _assistente_router            # TASK-191: assistente com ferramentas e skills
app.include_router(_assistente_router.router)
from routers import desktop_arquivos as _desktop_arquivos_router            # TASK-193: bytes do arquivo escolhido na caixa nativa
app.include_router(_desktop_arquivos_router.router)
from routers import conectar_ia as _conectar_ia_router                # TASK-317: «Conectar IA» (MCP + túnel), só no desktop
app.include_router(_conectar_ia_router.router)
from routers import tela as _tela_router                             # TASK-324: obra aberta no Resumo ↔ agente (MCP)
app.include_router(_tela_router.router)
from routers import ponte_mcp as _ponte_mcp_router                     # TASK-328: ponte do conector MCP (no online)
app.include_router(_ponte_mcp_router.router)
app.include_router(validacao_prompts.router)
app.include_router(validacao_regras.router)
app.include_router(validacao_ajustes.router)
app.include_router(validacao.router)
app.include_router(upload.router)
app.include_router(health.router)
app.include_router(admin.router)
app.include_router(update.router)


# ── Rede adaptativa + cópia local do banco (TASK-121) — SÓ no modo desktop; na versão online (APP_MODE=server) nada disto roda ──
@app.on_event("startup")
def _iniciar_rede_adaptativa():
    try:
        from services import rede_adaptativa, copia_local
        est = rede_adaptativa.iniciar()               # testa proxy × direto ANTES de qualquer conexão e liga a vigia
        if est is None:
            return
        rede_adaptativa.registrar_ouvinte("online", lambda: copia_local.iniciar_em_segundo_plano("a nuvem voltou"))
        if est["online"]:
            copia_local.iniciar_em_segundo_plano("início")      # em segundo plano: o programa abre e usa a nuvem enquanto copia
    except Exception as e:  # noqa: BLE001 — a rede adaptativa nunca impede o programa de abrir
        logger.warning(f"Rede adaptativa não iniciou: {e}")


# ── TASK-328: «Conectar IA → ligar ao abrir» — só no desktop, em segundo plano, se o usuário marcou ──
@app.on_event("startup")
def _conectar_ia_ao_abrir():
    if APP_MODE != "desktop" or os.environ.get("PYTEST_CURRENT_TEST"):
        return
    try:
        import mcp  # noqa: F401
        from services.mcp_orcacore.conexao import ligar_ao_abrir
        ligar_ao_abrir()
    except Exception as e:  # noqa: BLE001 — nunca impede o programa de abrir
        logger.warning(f"Conectar IA ao abrir não rodou: {e}")


# ── Atualização pelo GitHub (TASK-127/206): sincroniza a versão instalada e limpa os arquivos temporários ──
@app.on_event("startup")
def _limpar_residuos_da_atualizacao():
    try:
        from services import auto_updater
        auto_updater.sincronizar_versao_instalada()
        if os.environ.get("HEADLESS", "0") == "1":
            auto_updater.limpar_residuos()
    except Exception as e:  # noqa: BLE001
        logger.warning(f"Limpeza da atualização anterior falhou: {e}")


# ── TASK-250: prepara a base de cada projeto em segundo plano, para o 1º Montar Orçamento já sair rápido ──
@app.on_event("startup")
def _aquecer_calculo():
    import os as _os
    import threading as _th
    if _os.environ.get("PYTEST_CURRENT_TEST"):
        return

    def aquecer():
        try:
            from database import get_connection
            from services.sync_service import get_merged_orcamento
            from services.orcamento_calc import processar_calculo
            from services.validacao_planilhas import validar_planilhas
            from routers.vinculacao_config import postes_do_projeto
            conn = get_connection()
            try:
                nomes = [r[0] for r in conn.execute("SELECT nome FROM projetos").fetchall() if r[0]]
            finally:
                conn.close()
            rows = get_merged_orcamento(None)
            for nome in nomes:
                processar_calculo([], [], nome, rows)                                          # o que a validação usa
                processar_calculo([], [], nome, rows, convencao_postes=postes_do_projeto(nome))   # o que o Resultado usa
                validar_planilhas([], [], rows, nome)
            logger.info(f"Cálculo preparado para {len(nomes)} projeto(s).")
        except Exception as e:  # noqa: BLE001 — só um adiantamento: sem ele o 1º cálculo prepara na hora
            logger.info(f"Preparação do cálculo em segundo plano não rodou: {e}")
    _th.Thread(target=aquecer, name="aquecer-calculo", daemon=True).start()


# ── Plugin do nanoCAD (TASK-131): o .exe instala/atualiza a DLL do plugin em %APPDATA%\OrcamentoNanoCAD\plugin (em segundo plano) ──
@app.on_event("startup")
def _instalar_plugin_nanocad():
    try:
        from services import plugin_instalador
        plugin_instalador.instalar_em_segundo_plano()
    except Exception as e:  # noqa: BLE001
        logger.warning(f"Instalação do plugin do nanoCAD não iniciou: {e}")


# ── Conectividade com a nuvem (TASK-040): ping periódico + reconexão proativa + indicador online/offline ──
@app.on_event("startup")
def _iniciar_monitor_conectividade():
    try:
        from services.connectivity_monitor import start_connectivity_monitor
        start_connectivity_monitor()
    except Exception as e:  # noqa: BLE001 — o monitor nunca impede o programa de abrir
        logger.warning(f"Monitor de conectividade não iniciou: {e}")


# ── Modo autônomo (TASK-031): religa a vigia da pasta no início se ela estava LIGADA na configuração ──
@app.on_event("startup")
def _iniciar_modo_autonomo():
    try:
        from services.autonomo import config_autonomo, pasta
        cfg = config_autonomo.carregar()
        if cfg.get("ligado") and cfg.get("user_id"):
            config_autonomo.garantir_pastas(cfg)
            pasta.obter_vigia().iniciar()
            logger.info("Modo autônomo ligado (vigiando %s).", config_autonomo.pastas(cfg)["entrada"])
    except Exception as e:  # noqa: BLE001 — o modo autônomo nunca impede o programa de abrir
        logger.warning(f"Modo autônomo não iniciou: {e}")


@app.on_event("shutdown")
def _parar_modo_autonomo():
    try:
        from services.autonomo import pasta
        pasta.obter_vigia().parar(3)
    except Exception:  # noqa: BLE001
        pass


# ── Inicialização Desktop / Servidor ─────────────────────────────────────────

_servidor_uvicorn = None     # TASK-133: guardado para encerrar quando a janela fecha


def run_uvicorn(host: str, port: int):
    """Executa o servidor Uvicorn em uma thread separada."""
    global _servidor_uvicorn
    import uvicorn
    try:
        config = uvicorn.Config(app, host=host, port=port, log_config=None, log_level="warning", access_log=False)
        server = uvicorn.Server(config)
        _servidor_uvicorn = server
        server.run()
    except (Exception, SystemExit):
        logger.exception("O servidor local do OrçaCore falhou na porta %s.", port)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    is_headless = os.environ.get("HEADLESS", "0") == "1" or APP_MODE == "server"

    logger.info(f"Iniciando OrçaCore v{APP_VERSION} [modo: {APP_MODE}]...")

    if is_headless:
        # Modo Servidor / Cloud (Deploy sem janela gráfica)
        import uvicorn
        uvicorn.run(app, host="0.0.0.0", port=port)
    else:
        # Modo Desktop Nativo (Janela de aplicativo independente)
        server_thread = threading.Thread(target=run_uvicorn, args=("127.0.0.1", port), daemon=True)
        server_thread.start()

        # TASK-193: abre na TELA INICIAL (antes abria no login com um parâmetro que apagava a sessão a cada abertura e anulava o «Lembrar de mim»):
        # com sessão lembrada entra direto; sem sessão (ou token vencido, ou «lembrar» desmarcado) as próprias telas mandam para o login (static/auth_fetch.js, script.js).
        app_url = f"http://127.0.0.1:{port}"
        inicio_url = f"{app_url}/"
        # TASK-143: o plugin do nanoCAD acha o programa (programa.json) e pode abri-lo já com uma obra (--abrir-obra <arquivo>)
        from services import programa_local
        programa_local.registrar(port, APP_VERSION)
        _arquivo_obra = programa_local.ler_argumento(sys.argv[1:])
        _id_obra = ""
        _projeto_cad = programa_local.ler_argumento_projeto(sys.argv[1:])      # TASK-163: o projeto <desenho>.obra gravado pelo plugin
        if _projeto_cad:
            _caminho_cad, _codigo_cad, _erro_cad = programa_local.validar_projeto(_projeto_cad)
            if _erro_cad:
                logger.warning(f"Projeto do nanoCAD não aberto: {_erro_cad}")
            else:
                _id_obra = programa_local.guardar_projeto("", _caminho_cad, _codigo_cad)
        elif _arquivo_obra:
            _id_obra = programa_local.carregar_arquivo(_arquivo_obra)
        if _id_obra:
            inicio_url = app_url + programa_local.url_pendente(_id_obra)          # a tela da obra pede o login (com ?next=) se não houver sessão

        from services.inicio_janela import TELA_ERRO, TELA_INICIAL, esperar_servidor, status_tela_local

        def _tela_inicial_disponivel():
            if not esperar_servidor("127.0.0.1", port, em_execucao=server_thread.is_alive,
                                   iniciou=lambda: _servidor_uvicorn is not None and _servidor_uvicorn.started):
                logger.error("O servidor local do OrçaCore não respondeu na porta %s.", port)
                return False
            status = status_tela_local("127.0.0.1", port)
            if status != 200:
                logger.error("A tela inicial do OrçaCore falhou na porta %s (HTTP %s).", port, status)
                return False
            from services import auto_updater
            auto_updater.limpar_residuos()
            return True

        try:
            import webview
            try:
                webview.settings['ALLOW_DOWNLOADS'] = True          # TASK-142: sem isto o WebView2 cancela qualquer download (a ponte de arquivos abaixo cobre os blobs)
            except Exception:  # noqa: BLE001 — pywebview antigo, sem essa opção
                pass
            from services.janelas_auxiliares import ApiProjetoComJanelas
            api_arquivos = ApiProjetoComJanelas(app_url, webview.create_window)
            # TASK-128: a janela abre já com a tela "Iniciando…" e só carrega o login quando o servidor aceita conexões (sem a mensagem "recusou a conectar")
            window = webview.create_window(
                title=f"OrçaCore v{APP_VERSION}",
                html=TELA_INICIAL,
                width=1320,
                height=860,
                min_size=(960, 640),
                background_color="#0d1117",
                text_select=True,
                zoomable=True,
                confirm_close=True,          # TASK-133: pergunta antes de fechar (texto em janela_desktop.LOCALIZACAO)
                js_api=api_arquivos,         # TASK-142: salvar/abrir arquivos pelas caixas nativas (static/desktop_arquivos.js)
            )
            api_arquivos.vincular(window)
            from services import janela_desktop
            janela_desktop.vincular(window)              # TASK-143: o plugin do nanoCAD traz a janela para a frente com a obra

            def _abrir_quando_pronto(win):
                threading.Thread(target=janela_desktop.ligar_senhas_salvas, args=(win,), daemon=True).start()      # TASK-133/151: login oferece as senhas salvas (espera o WebView2 ficar pronto, sem travar a abertura)
                if _tela_inicial_disponivel():
                    win.load_url(inicio_url)
                else:
                    win.load_html(TELA_ERRO)

            # perfil persistente: senhas salvas e preenchimento automático continuam de uma vez para outra
            webview.start(_abrir_quando_pronto, window, private_mode=False, storage_path=janela_desktop.pasta_perfil(),
                          localization=janela_desktop.LOCALIZACAO)
            # a janela fechou (o usuário confirmou): encerra o servidor local junto
            janela_desktop.encerrar_servidor(_servidor_uvicorn, server_thread)
        except Exception as e:
            logger.warning(f"Janela nativa indisponível ({e}). Abrindo no navegador...")
            if _tela_inicial_disponivel():
                webbrowser.open(inicio_url)
                server_thread.join()
