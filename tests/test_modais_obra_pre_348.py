"""TASK-348 — aba Alças, "Pré-preencher pela obra" do modal Conexões e a trava dos modais no projeto PARAIBANOVO."""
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


def _i(nome, qtd=1, **params):
    return {"nome": nome, "qtd": qtd, "params": {k.upper(): v for k, v in params.items()}}


def _pre(linhas, vaos, usa="valores"):
    """Obra → ({ativo: qtd} que iria para Outros, {ativo da linha: origem}, avisos)."""
    js = """const r = P.preencher(e); const out = {}; D.somarGrade('conexoes', r[%s]).forEach(x => { out[x.ativo] = x.qtd; });
        console.log(JSON.stringify([out, Object.values(r.de), r.avisos]));"""
    return _node(js % json.dumps(usa), {"linhas": linhas, "vaos": [{"texto": t, "op": op} for t, op in vaos]})


EXEMPLO = [[_i("N1")], [_i("N3", 2)], [_i("N4")], [_i("SI3", 2)], [_i("SI4")], [_i("CFU", 3), _i("TR375")]]
VAOS = [("3xCAA2 40m", "I")] * 4 + [("3xCAA1/0 35", "I")] * 2 + [("M3x1x70+70 30", "I")] * 3


@precisa_node
def test_exemplo_aprovado():
    """A obra de exemplo da prévia que o usuário aprovou."""
    out, de, avisos = _pre(EXEMPLO, VAOS)
    assert out == {"CONC(CAA2,CAA2)": 6, "ALCA(CAA2)": 8, "ALCA(CAA10)": 4, "ALCA(M3X70)": 4, "LACO(CAA2)": 5, "LACO(CAA10)": 3, "TERM(CAA10)": 1, "TERM(P120)": 3,
                   "EF3H": 3, "PR15": 3, "PR220": 3, "RT70": 3, "CONBT(M3X70)": 2}
    assert "2 N3 (½ cada) + 1 N4" in de and "2 N3 + 1 N4, 4 dos 6 vãos" in de and "3 vãos M3X70" in de
    assert avisos == []


@precisa_node
def test_cabo_escrito_na_estrutura_manda():
    out, _, _ = _pre([[_i("N4", cabo="CAA40", cabo2="CAA2")]], VAOS[:6])
    assert out["ALCA(CAA40)"] == 3 and out["ALCA(CAA2)"] == 3 and out["CONC(CAA40,CAA2)"] == 3 and "ALCA(CAA10)" not in out


@precisa_node
def test_nao_repete_o_que_a_estrutura_ja_gera():
    out, _, _ = _pre([[_i("N3", cabo="CAA2", alca="S", laco="S", con="S")]], VAOS[:4])
    assert out == {}
    out, _, _ = _pre([[_i("N3", cabo="CAA2", alca="S")]], VAOS[:4])
    assert out == {"LACO(CAA2)": 1, "CONC(CAA2,CAA2)": 3}


@precisa_node
def test_transicao_e_cordoalha():
    out, _, _ = _pre([[_i("N3CE3")], [_i("CE4", 2)], [_i("CE3")]], [("3xCAA2 40", "I"), ("3xP50 40", "I"), ("3xP50 40", "I"), ("3xP50 40", "I")])
    assert out["ALCA(CAA2)"] == 3 and out["ALCA(P50)"] == 18 and out["CONC(CAA2,P50)"] == 3 and out["TEMP50"] == 1
    assert out["CONC(P50,P50)"] == 9 and out["CONH_H2"] == 1 and out["CONH_H3"] == 2        # 2 CE4 + ½ CE3 = 2,5 → 3 trifásicas


@precisa_node
def test_trafo_desconta_o_que_o_desenho_trouxe_e_poe_glv_sem_chave():
    out, _, _ = _pre([[_i("TR345")], [_i("EF2H", 3)], [_i("PR220")]], VAOS[:1], "falta")
    assert out == {"PR220": 2, "PR15": 3, "CONE(CAA2)": 3}                                              # elo já desenhado; terminais do 45 kVA saem da base
    out, _, avisos = _pre([[_i("TR315"), _i("CFU", 3)]], [])
    assert "elo" in avisos[0] and out == {"PR220": 3, "PR15": 3}


@precisa_node
def test_rabicho_do_desenho_vence_e_cabo_mantido_conta():
    assert _pre([], [("M2x1x35+35 20", "M"), ("M3x1x25+25 20", "R")])[0] == {"RB": 1, "ALCA(M3X35)": 1}
    assert _pre([[_i("RT70", 2)]], VAOS[6:], "falta")[0] == {"RT70": 1}


@precisa_node
def test_sem_cabo_avisa_em_vez_de_inventar():
    out, _, avisos = _pre([[_i("N4", 2)]], [])
    assert out == {} and "2 N4" in avisos[0]
    out, _, avisos = _pre([[_i("N4", 3)]], [("3xCAA2 40", "I")])
    assert out["ALCA(CAA2)"] == 6 and "pedem 18" in avisos[0]                                # 2 por fase de cada vão, como a planilha


@precisa_node
@pytest.mark.parametrize("texto,esperado", [
    ("3xCAA2 45m", [["NU", "CAA2", 3]]), ("3-CAA4/0 30", [["NU", "CAA40", 3]]), ("CAL336,4 12", [["NU", "CAL336", 1]]), ("[CAA336,4] 12", [["NU", "CAA336", 1]]), ("CA 2 45", [["CA", "CA2", 1]]),
    ("P120DP 20", [["PR", "P120", 1]]), ("M3x1x35+35NI 20", [["MULT", "M3X35NI", 1]]), ("M3X70 20", [["MULT", "M3X70", 1]]), ("CAZ9,5 30", []), ("CUPPVC25 3", []), ("CAA20 30", [["NU", "CAA20", 1]]),
])
def test_cabos_do_texto(texto, esperado):
    assert _node("console.log(JSON.stringify(P.cabosDoTexto(e).map(c => [c.f, c.k, c.fases])));", texto) == esperado


# ── só no projeto deles ──
@precisa_node
@pytest.mark.parametrize("projeto,vale", [("PARAIBANOVO", True), ("paraibanovo ", True), ("PERNAMBUCO", False), ("PARAIBANOVO2", False), ("", False)])
def test_so_no_projeto_da_paraiba(projeto, vale):
    pecas = {"nomes": {"CONC", "CONP_P4", "RAMAL"}, "apelidos": {}}
    assert rm.usa_ativos_de_peca(pecas, projeto) is vale
    assert _node("console.log(JSON.stringify(D.disponivel({ nomes: new Set(['CONC', 'CONP_P4', 'RAMAL']) }, e)));", projeto) is vale


def _base(ativos, projeto):
    return [{"ativo": a, "projeto": projeto, "componente": "", "codigo": "1", "origem": "", "mdo": "MATERIAL", "fator_i": "1", "fator_r": "1"} for a in ativos]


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
    pecas = ["CONC", "CONE", "CONP_P4", "CONBT", "RAMAL", "ALCA", "LACO", "TERM", "EF3H", "PR220", "RT70", "N1", "N3", "N4", "SI3", "SI4", "CFU", "TR375", "DT11/300", "CAA2", "CAA10", "PR15"]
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

                def abrir(projeto):
                    ctx = nav.new_context(viewport={"width": 1440, "height": 900})
                    ctx.add_init_script("localStorage.setItem('auth_token', %s); localStorage.setItem('projeto_selecionado', %s);" % (json.dumps(token), json.dumps(projeto)))
                    pag = ctx.new_page()
                    pag.set_default_timeout(8000)
                    pag.erros = []
                    pag.on("pageerror", lambda e: pag.erros.append(str(e)))
                    pag.route("https://**/*", lambda r: r.abort())
                    pag.route("**/api/orcamento/dados", lambda r: r.fulfill(json={"dados": _base(pecas, projeto)}))
                    pag.goto(f"http://127.0.0.1:{porta}/resumo", wait_until="domcontentloaded")
                    return pag

                pag = abrir("PARAIBANOVO")
                pag.locator("#btn-apoios").wait_for(state="visible")
                pag.evaluate("""() => {
                    const o = VinculacaoHost.outros(), c = VinculacaoHost.cabos(), l = (op, a) => ({ entidade: '0', operacao: op, ativo: a, texto: '' });
                    o.push(l('I', '1-DT11/300 1-N1'), l('I', '1-DT11/300 2-N3'), l('I', '1-DT11/300 1-N4'), l('I', '2-SI3'), l('I', '1-SI4'), l('I', '3-CFU 1-TR375'), l('R', '5-N4'));
                    for (let i = 0; i < 4; i++) c.push(l('I', '3xCAA2 40'));
                    c.push(l('I', '3xCAA10 40'), l('I', '3xCAA10 40'), l('I', 'M3x1x70+70 30'), l('I', 'M3x1x70+70 30'), l('I', 'M3x1x70+70 30'), l('R', '3xCAA4 40'));
                }""")
                pag.locator("[data-modal-id=conexoes]").click()
                dlg = pag.get_by_role("dialog", name="Conexões")
                dlg.get_by_role("tab", name="Alças").click()
                alca = dlg.get_by_label("2 AWG, Qtd.").first
                dlg.get_by_label("1/0, Qtd.").first.fill("9")
                dlg.get_by_role("button", name="Só o que falta").click()
                assert alca.input_value() == "8" and "pre" in alca.get_attribute("class")
                assert dlg.get_by_label("1/0, Qtd.").first.input_value() == "9"                      # o digitado fica
                assert dlg.get_by_text("2 N3 + 1 N4, 4 dos 6 vãos", exact=True).is_visible()
                alca.fill("10")
                assert "cheio" in alca.get_attribute("class") and not dlg.get_by_text("2 N3 + 1 N4, 4 dos 6 vãos", exact=True).is_visible()
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                novas = pag.evaluate("() => VinculacaoHost.outros().slice(7).map(r => r.texto + ' ' + r.operacao + ' ' + r.ativo)")
                assert novas[0] == "CONEXÕES: CUNHA I 6-CONC(CAA2,CAA2)"
                assert novas[1] == "CONEXÕES: ALÇAS I 10-ALCA(CAA2) 9-ALCA(CAA10) 4-ALCA(M3X70) 5-LACO(CAA2) 3-LACO(CAA10)"
                pag.locator("[data-modal-id=conexoes]").click()                                      # de novo: avisa que já lançou, e não conta o que ele mesmo lançou
                dlg.get_by_role("button", name="Só o que falta").click()                             # TASK-349: desconta o que já foi lançado
                assert dlg.get_by_label("2 AWG, Qtd.").first.input_value() == "" and dlg.get_by_text("pede 8, já tem 10").is_visible()
                assert dlg.get_by_role("button", name="Adicionar à tabela Outros").is_disabled()
                dlg.get_by_role("button", name="Tudo", exact=True).click()
                assert dlg.get_by_label("2 AWG, Qtd.").first.input_value() == "8"
                assert pag.erros == []

                # outro projeto com os MESMOS ativos na base: sem os botões e com os modais de antes
                pag = abrir("OUTRO")
                pag.locator("[data-modal-id=conexoes]").click()
                pag.locator("#modal-conexoes").wait_for(state="visible")
                assert not pag.locator("#btn-apoios").is_visible() and not pag.locator("#btn-linha-viva").is_visible() and pag.locator("#modal-obra").count() == 0
                assert pag.erros == []
                nav.close()
        finally:
            servidor.should_exit = True
            thread.join(timeout=5)
