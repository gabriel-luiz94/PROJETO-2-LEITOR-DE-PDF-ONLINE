"""TASK-349 — Preencher pela obra: só o que falta / tudo, vínculos, retensionamento, Apoios, linha viva e a ligação no padrão."""
import json
import os
import shutil
import socket
import subprocess
import threading
import time

import pytest

import config
from services.autonomo import ramais as rm

NODE = shutil.which("node")
precisa_node = pytest.mark.skipif(not NODE, reason="node indisponível")


def _node(js, entrada=None):
    cab = "const D = require(%s), P = require(%s); const e = JSON.parse(require('fs').readFileSync(0, 'utf8')); " % (
        json.dumps(os.path.join(config.STATIC_DIR, "modais_obra_dados.js")), json.dumps(os.path.join(config.STATIC_DIR, "modais_obra_pre.js")))
    r = subprocess.run([NODE, "-e", cab + js], input=json.dumps(entrada), capture_output=True, text=True, encoding="utf-8", timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def _i(nome, qtd=1, cabos=None, **params):
    return {"nome": nome, "qtd": qtd, "cabos": cabos or [], "params": {k.upper(): v for k, v in params.items()}}


def _v(texto, op="I", comp=40):
    return {"texto": texto, "op": op, "comp": comp}


def _con(linhas, vaos, existentes=None, **mais):
    obra = dict(linhas=linhas, vaos=vaos, **mais)
    if existentes is not None:
        obra["existentes"] = [{"ativo": a, "qtd": q} for a, q in existentes]
    js = """const r = P.preencher(e), s = v => Object.fromEntries(D.somarGrade('conexoes', v).map(x => [x.ativo, x.qtd]));
        console.log(JSON.stringify({ tudo: s(r.valores), falta: s(r.falta), de: Object.values(r.de), avisos: r.avisos, retens: r.faltaRetens }));"""
    return _node(js, obra)


def _apo(linhas, vaos, existentes=None, **mais):
    obra = dict(linhas=linhas, vaos=vaos, **mais)
    if existentes is not None:
        obra["existentes"] = [{"ativo": a, "qtd": q} for a, q in existentes]
    js = """const r = P.preencherApoios(e), s = v => Object.fromEntries(D.somarGrade('apoios', v).map(x => [x.ativo, x.qtd]));
        console.log(JSON.stringify({ tudo: s(r.valores), falta: s(r.falta), avisos: r.avisos }));"""
    return _node(js, obra)


# ── só o que falta ──
@precisa_node
def test_desconta_o_que_ja_existe_escrito_de_qualquer_jeito():
    r = _con([[_i("N4", cabo="CAA10", cabo2="CAA2")]], [], [("N4", 1), ("ALCA(cabo=CAA2)", 1), ("ALCA(CAL2)", 1), ("ALCA(CAA10)", 9), ("CONC(CAA2,CAA10)", 2)])
    assert r["tudo"] == {"ALCA(CAA10)": 3, "ALCA(CAA2)": 3, "LACO(CAA10)": 3, "CONC(CAA10,CAA2)": 3}
    assert r["falta"] == {"ALCA(CAA2)": 1, "LACO(CAA10)": 3, "CONC(CAA10,CAA2)": 1}                    # faltando 1 de 3 cunhas, entra 1 mono, não uma tri


# ── vínculos ──
@precisa_node
def test_vinculo_diz_o_cabo_e_a_conexao():
    r = _con([[_i("N4", cabos=[["3xCAA2 40", "3xCAA10 35"]])], [_i("N3", 2, cabos=[["3xCAA2 40"], ["3xCAA10 35"]])]], [_v("3xCAA2 40")] * 4 + [_v("3xCAA10 35")] * 2)
    assert r["tudo"] == {"CONC(CAA10,CAA2)": 6, "ALCA(CAA2)": 6, "ALCA(CAA10)": 6, "LACO(CAA2)": 4, "LACO(CAA10)": 1}
    assert "1 N4 por vínculo + 2 N3 por vínculo" in r["de"] and r["avisos"] == []


@precisa_node
def test_n3_sozinho_com_vinculo_nao_leva_cunha_e_avisa():
    r = _con([[_i("N3", cabos=[["3xCAA2 40"]])]], [_v("3xCAA2 40")])
    assert r["tudo"] == {"ALCA(CAA2)": 3, "LACO(CAA2)": 1} and "1 N3 sem outro cabo no poste" in r["avisos"][0]
    r = _con([[_i("N3")]], [_v("3xCAA2 40")])                                                         # sem vínculo: a rotina da planilha, meia conexão
    assert r["tudo"]["CONC(CAA2,CAA2)"] == 3


@precisa_node
def test_derivacao_liga_no_cabo_que_passa_no_poste():
    r = _con([[_i("N1", cabos=[["3xCAA40 40", "3xCAA40 40"]]), _i("N3", cabos=[["3xCAA2 40"]])]], [])
    assert r["tudo"]["CONC(CAA40,CAA2)"] == 3
    r = _con([[_i("SI1", cabos=[["M3x1x70+70 30"]]), _i("SI3", cabos=[["M3x1x35+35 30"]]), _i("N3", cabos=[["3xCAA2 40"]])]], [])
    assert r["tudo"]["CONBT(M3X70-35)"] == 1 and not any(k.startswith("CONC(") for k in r["tudo"])      # BT não se liga na MT


@precisa_node
def test_parte_com_vinculo_e_parte_sem():
    r = _con([[_i("N4", cabos=[["3xCAA40 40"]])], [_i("N4")]], [_v("3xCAA2 40")] * 2)
    assert r["tudo"]["ALCA(CAA40)"] == 6 and r["tudo"]["ALCA(CAA2)"] == 6


# ── retensionamento ──
@precisa_node
def test_retensionamento_gera_alca_e_rabicho():
    vaos = [_v("3xCAA2 40", "M"), _v("3xCAA2 40", "*M"), _v("M3x1x70+70 30", "M"), _v("CAZ9,5 40", "M")]
    r = _con([], vaos)
    assert r["tudo"] == {"ALCA(CAA2)": 6, "ALCA(M3X70)": 1, "ALCA(CAZ9.5)": 1, "RT70": 1} and r["retens"] == 9
    assert _con([], vaos, [("ALCA(CAA2)", 6), ("RT70", 1)])["retens"] == 2
    r = _con([], vaos, retensNaBase=True)                                                              # base anterior à v16 ainda gera no retensionamento
    assert r["tudo"] == {} and r["retens"] == 0 and "v16" in r["avisos"][0]


def test_modo_autonomo_avisa_o_retensionamento():
    assert rm.aviso_retensionamento([{"operacao": "I", "ativo": "3xCAA2 40"}]) is None
    assert "2 vão(s)" in rm.aviso_retensionamento([{"operacao": "M", "ativo": "3xCAA2 40"}, {"operacao": "*M", "ativo": "M3x1x70+70 30"}, {"operacao": "R", "ativo": "3xCAA2 40"}])
    v15 = [{"ativo": "RETENS_MAT(cabo=%,fases=%):=fases*ALCA(cabo)"}]
    assert rm.aviso_retensionamento([{"operacao": "M", "ativo": "3xCAA2 40"}], v15) is None


@precisa_node
def test_para_raios():
    r = _con([[_i("TR375"), _i("PR15", 1)], [_i("N1"), _i("PR15", 3)], [_i("SI3"), _i("S33")], [_i("SI4"), _i("S44")]], [])
    assert r["tudo"]["PR15"] == 3 and r["falta"]["PR15"] == 2                                          # os 3 do outro poste não são do trafo
    assert r["tudo"]["PR220T"] == 4


# ── Apoios ──
@precisa_node
def test_apoios_da_previa():
    linhas = [[_i("N1")], [_i("N3", 2)], [_i("N4")], [_i("CFU", 3), _i("TR375"), _i("PR15", 3)]]
    ex = [("TR375", 1), ("PR15", 3), ("CAVAM", 1)]
    vaos = [_v("3xCAA2 40")] * 4 + [_v("3xCAA2 40", "M")] * 2
    r = _apo(linhas, vaos, ex, postes=[{"nome": "DT11/300", "qtd": 4}, {"nome": "DT15/600", "qtd": 1}])
    assert r["falta"] == {"TERRA3": 1, "CAVAN": 3, "CAVAN2": 1, "P50": 9, "M3120": 3, "CAA2": 7.36, "ATR3": 1} and r["tudo"]["CAVAN"] == 4
    assert _apo(linhas, vaos, ex + [("M3X1X120+70NI", 3)], corrosao=True)["falta"].get("M3120NI") is None


@precisa_node
def test_apoios_monofasico_e_transicao():
    r = _apo([[_i("U1")]], [_v("CAA2 350"), _v("CAA2 300")], None, postes=[])
    assert "TERRA1" not in r["tudo"] and r["tudo"]["ATR1"] == 1                                          # comprimento vem em comp, não do texto
    r = _apo([[_i("U1")]], [_v("CAA2 350", comp=350), _v("CAA2 300", comp=300)])
    assert r["tudo"]["TERRA1"] == 2
    r = _apo([[_i("SI4"), _i("S44")], [_i("SI3"), _i("S33")]], [_v("CA2 30", "M")] * 6)
    assert r["tudo"]["TERRA3"] == 2 and r["tudo"]["CA2"] == 21.52


# ── tela ──
def _base(ativos):
    return [{"ativo": a, "projeto": "PARAIBANOVO", "componente": "", "codigo": "1", "origem": "", "mdo": "MATERIAL", "fator_i": "1", "fator_r": "1"} for a in ativos]


def test_no_navegador(monkeypatch):
    playwright = pytest.importorskip("playwright.sync_api")
    chromium = shutil.which("chromium") or shutil.which("chromium-browser")
    if not chromium:
        pytest.skip("Chromium indisponível.")
    import uvicorn

    import app as appmod
    import database
    from middleware.auth_middleware import create_jwt_token
    monkeypatch.setattr(config, "APP_MODE", "desktop")
    database.init_db()
    pecas = ["CONC", "CONP_P4", "RAMAL", "ALCA", "LACO", "N3", "N4", "DT11/300", "CAA2", "CAA10", "TERRA3", "TERRA1", "CAVAN", "CAVAM", "ATR3", "MLIG", "TLIG", "MAC", "AC", "AM", "[M3x1x25+25]"]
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
            with playwright.sync_playwright() as pw:
                nav = pw.chromium.launch(executable_path=chromium, args=["--no-sandbox"])
                token = create_jwt_token("teste-local", "teste@example.test", "operador")
                ctx = nav.new_context(viewport={"width": 1440, "height": 900})
                ctx.add_init_script("localStorage.setItem('auth_token', %s); localStorage.setItem('projeto_selecionado', 'PARAIBANOVO');" % json.dumps(token))
                pag = ctx.new_page()
                pag.set_default_timeout(8000)
                erros = []
                pag.on("pageerror", lambda e: erros.append(str(e)))
                pag.route("https://**/*", lambda r: r.abort())
                pag.route("**/api/orcamento/dados", lambda r: r.fulfill(json={"dados": _base(pecas)}))
                pag.goto(f"http://127.0.0.1:{porta}/resumo", wait_until="domcontentloaded")
                pag.locator("#btn-apoios").wait_for(state="visible")
                pag.evaluate("""() => {
                    const o = VinculacaoHost.outros(), c = VinculacaoHost.cabos(), l = (op, a, v) => Object.assign({ entidade: '0', operacao: op, ativo: a, texto: '' }, v ? { vinculoEstruturas: v } : {});
                    o.push(l('I', '1-DT11/300 2-N3'), l('I', '1-DT11/300 1-N4'), l('I', '4-ALCA(CAA2)'), l('I', '1-CAVAM'));
                    c.push(l('I', '3xCAA2 40', [0, 1]), l('I', '3xCAA10 40', [0.01, 1]), l('M', '3xCAA2 40'));
                }""")
                avisos = []
                pag.on("dialog", lambda d: (avisos.append(d.message), d.dismiss()))
                assert pag.evaluate("() => ModaisObra.conferirRetensionamento()") is False and "retensionamento" in avisos[0]          # Cancelar abre o modal Conexões
                dlg = pag.get_by_role("dialog", name="Conexões")
                dlg.get_by_role("button", name="Só o que falta").click()
                assert dlg.get_by_label("CAA1/0 – CAA2, Tri ×3").input_value() == "2"
                dlg.get_by_role("tab", name="Alças").click()
                assert dlg.get_by_label("2 AWG, Qtd.").first.input_value() == "5"                                                        # 6 das estruturas + 3 do retensionamento - 4 que já existem
                assert dlg.get_by_text("pede 9, já tem 4").is_visible()
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                assert pag.evaluate("() => ModaisObra.conferirRetensionamento()") is True

                pag.locator("#btn-apoios").click()
                dlg = pag.get_by_role("dialog", name="Apoios")
                dlg.get_by_role("button", name="Só o que falta").click()
                assert dlg.get_by_label("Solo normal, Até 2 m").input_value() == "1" and dlg.get_by_label("3 hastes, Qtd.").input_value() == "1"
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                ultima = pag.evaluate("() => VinculacaoHost.outros().at(-1).ativo")
                assert ultima.startswith("1-TERRA3 1-CAVAN") and "7.36-CAA2" in ultima and "1-ATR3" in ultima

                pag.locator("#btn-linha-viva").click()
                dlg = pag.get_by_role("dialog", name="Linha viva")
                dlg.get_by_label("I · 1-DT11/300 1-N4").check()
                dlg.get_by_role("button", name="Marcar como linha viva").click()
                assert pag.evaluate("() => VinculacaoHost.outros().slice(0, 3).map(r => r.operacao)") == ["I", "*I", "I"]
                pag.keyboard.press("Escape")

                pag.locator("[data-modal-id=ramais]").click()
                dlg = pag.get_by_role("dialog", name="Ramais")
                dlg.get_by_role("tab", name="Ligação").click()
                dlg.get_by_role("button", name="+ Linha").click()
                assert dlg.get_by_text("1-MLIG 25-MAC 25-AC").is_visible()
                dlg.get_by_label("Ligação", exact=True).select_option("TRI")
                dlg.get_by_label("Carga em kVA").fill("38")
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                assert pag.evaluate("() => VinculacaoHost.outros().at(-1).ativo") == "1-TLIG(M3X25) 20-[M3x1x25+25] 20-AM"
                assert erros == []
                nav.close()
        finally:
            servidor.should_exit = True
            thread.join(timeout=5)
