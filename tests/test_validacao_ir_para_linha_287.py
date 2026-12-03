"""TASK-287 — no painel da validação (Montar Orçamento), «Ir para a linha» fecha o painel e leva à linha de Cabos/Demais Ativos para corrigir.
Roda no Chromium (Playwright), como o teste da TASK-213."""
import json
import os
import shutil
import socket
import threading
import time

import pytest
import uvicorn

import config
import database
from middleware.auth_middleware import create_jwt_token
from services import programa_local

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _chromium():
    c = shutil.which("chromium") or shutil.which("chromium-browser")
    if c:
        return c
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            c = p.chromium.executable_path
        return c if c and os.path.exists(c) else None
    except Exception:
        return None


def test_codigo_do_painel():
    js = open(os.path.join(RAIZ, "static", "resumo.js"), encoding="utf-8").read()
    assert "function linhasDoAchado(achado)" in js and "function irParaLinhaDaTabela(tipo, i)" in js
    assert "fechar(confirmar ? 'corrigir' : 'fechar')" in js                 # no Montar Orçamento o cálculo fica parado


def test_ir_para_a_linha_no_navegador(tmp_path, monkeypatch):
    playwright = pytest.importorskip("playwright.sync_api")
    chromium = _chromium()
    if not chromium:
        pytest.skip("Chromium indisponível.")
    import app as appmod

    monkeypatch.setattr(config, "APP_MODE", "desktop")
    database.init_db()
    outros = [{"entidade": "ESTRUTURA", "operacao": "I", "ativo": "U4", "_poste": [0, 0]},
              {"entidade": "ESTRUTURA", "operacao": "I", "ativo": "ZZZ99", "_poste": [50, 0]},
              {"entidade": "ESTRUTURA", "operacao": "I", "ativo": "U4", "_poste": [100, 0]}]
    obra = {"formato": "leitor-obra", "versao": 1, "nome": "Atual", "projeto": "027", "dados": {"cabos": [], "outros": outros}}
    caminho = tmp_path / "Atual.obra"
    caminho.write_text(json.dumps(obra), encoding="utf-8")
    pendente = programa_local.guardar_projeto("", str(caminho), "027")

    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        porta = sock.getsockname()[1]
        servidor = uvicorn.Server(uvicorn.Config(appmod.app, lifespan="off", log_level="error"))
        thread = threading.Thread(target=servidor.run, kwargs={"sockets": [sock]}, daemon=True)
        thread.start()
        try:
            for _ in range(200):
                if servidor.started:
                    break
                time.sleep(0.025)
            assert servidor.started
            with playwright.sync_playwright() as pw:
                navegador = pw.chromium.launch(executable_path=chromium, args=["--no-sandbox"])
                pagina = navegador.new_page(viewport={"width": 1400, "height": 900})
                pagina.set_default_timeout(8000)
                pagina.route("https://**/*", lambda rota: rota.abort())
                token = create_jwt_token("teste-local", "teste@example.test", "operador")
                pagina.context.add_init_script(f"""
                    localStorage.setItem('auth_token', {json.dumps(token)});
                    if (location.pathname === '/resumo') localStorage.setItem('projeto_selecionado_codigo', '027');
                    window.pywebview = {{api: {{ projeto_criar() {{}}, projeto_gravar: async () => ({{ok: true}}), salvar_arquivo: async () => ({{ok: true}}) }}}};
                """)
                erros = []
                pagina.on("pageerror", lambda erro: erros.append(str(erro)))
                pagina.goto(f"http://127.0.0.1:{porta}/resumo?plugin_pendente={pendente}", wait_until="domcontentloaded")
                pagina.wait_for_function("VinculacaoHost.outros().length === 3")

                def validacao(rota):
                    corpo = json.loads(rota.request.post_data or "{}")
                    tot = [i for i, o in enumerate((corpo.get("payload_calculo") or {}).get("outros") or []) if "ZZZ99" in str(o.get("ativo"))]
                    achados = [{"linha_id": "OUTROS-2", "severidade": "aviso", "regra_id": "C1-PARAM", "mensagem": "U4: falta parâmetro"}]
                    if tot:
                        achados.append({"linha_id": f"TOTALIZADORA-OUTROS-{tot[0]}", "severidade": "erro", "regra_id": "C1-BASE",
                                        "mensagem": "ZZZ99 não existe na base"})
                    rota.fulfill(json={"achados": achados})
                pagina.route("**/api/validacao/planilhas", validacao)
                calculou = []
                pagina.context.route("**/api/orcamento/calcular", lambda rota: (calculou.append(1), rota.fulfill(json={"resultado": []})))

                pagina.locator("#btn-montar-orcamento").click()
                painel = pagina.locator("#modal-validacao")
                painel.get_by_role("button", name="Ir para a linha (Demais Ativos)").first.wait_for()
                botoes = painel.get_by_role("button", name="Ir para a linha (Demais Ativos)")
                assert botoes.count() == 2                                     # o da própria linha e o da Totalizadora (achou a linha do ZZZ99)
                botoes.nth(0).click()                                          # o erro (ZZZ99) vem primeiro
                pagina.wait_for_function("document.querySelector('#modal-validacao').classList.contains('hidden')")
                pagina.wait_for_function("document.activeElement && document.activeElement.closest('#body-outros tr')")
                assert pagina.evaluate("document.activeElement.closest('#body-outros tr').dataset.index") == "1"
                assert pagina.evaluate("document.activeElement.value") == "ZZZ99"
                assert calculou == []                                          # «corrigir»: o orçamento não foi calculado

                pagina.locator("#btn-montar-orcamento").click()
                painel.get_by_role("button", name="Ir para a linha (Demais Ativos)").nth(1).click()
                pagina.wait_for_function("document.activeElement && document.activeElement.closest('#body-outros tr')"
                                         " && document.activeElement.closest('#body-outros tr').dataset.index === '2'")
                assert not erros, erros
                navegador.close()
        finally:
            servidor.should_exit = True
            thread.join(timeout=5)
