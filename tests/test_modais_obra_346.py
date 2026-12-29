"""TASK-346 — modais Conexões, Ramais, Apoios e Linha viva: contas (Node), paridade do modo autônomo com a tela e o uso no navegador."""
import json
import os
import random
import re
import shutil
import socket
import subprocess
import threading
import time

import pytest

import config
from services.autonomo import ramais as rm

NODE = shutil.which("node")
DADOS = os.path.join(config.STATIC_DIR, "modais_obra_dados.js")
precisa_node = pytest.mark.skipif(not NODE, reason="node indisponível")


def _node(js, entrada=None):
    r = subprocess.run([NODE, "-e", "const D = require(%s); const e = JSON.parse(require('fs').readFileSync(0, 'utf8')); %s" % (json.dumps(DADOS), js)],
                       input=json.dumps(entrada), capture_output=True, text=True, timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def _ler(nome):
    with open(os.path.join(config.STATIC_DIR, nome), encoding="utf-8") as f:
        return f.read()


# ── grades ──
@precisa_node
def test_grades_bem_formadas():
    g = _node("console.log(JSON.stringify(D.GRADES));")
    assert set(g) == {"conexoes", "apoios", "linha-viva"}
    for modal in g.values():
        nomes = [s["nome"] for s in modal["secoes"]]
        assert len(nomes) == len(set(nomes))                      # a chave do valor digitado é "Seção/linha/coluna"
        for s in modal["secoes"]:
            assert all(len(linha[2]) == len(s["cols"]) and any(linha[2]) for linha in s["linhas"]), s["nome"]


@precisa_node
@pytest.mark.parametrize("modal,valores,esperado", [
    ("conexoes", {"Cunha/1/1": "2", "Cunha/1/2": "1", "Cunha/1/0": "1"}, ["I 7-CONC(CAA4,CAA2)", "I 1-CONE(CAA4)"]),          # tri ×3 + mono ×1 no mesmo ativo
    ("conexoes", {"Perfuração e compressão/3/0": "1", "Perfuração e compressão/3/1": "1", "Perfuração e compressão/3/2": "1"}, ["I 6-CONP_P4"]),
    ("conexoes", {"Elo/2/0": "3", "Elo/2/1": "3"}, ["I 3-EF2H", "R 3-EF2H"]),
    ("conexoes", {"Para-raios/1/2": "2"}, ["I 2-RPR220", "R 2-RPR220"]),                                                        # reinstalar = instala e retira
    ("apoios", {"Poste e trafo/2/0": "12,5"}, ["I 12.5-BANDOL"]),
    ("linha-viva", {"Cobertura e jumper/0/0": "3", "Cobertura e jumper/1/0": "abc"}, ["I 3-LV_68049"]),
])
def test_somar_grade(modal, valores, esperado):
    r = _node("console.log(JSON.stringify(D.somarGrade(e.m, e.v)));", {"m": modal, "v": valores})
    assert [f"{x['operacao']} {x['qtd']}-{x['ativo']}" for x in r] == esperado


@precisa_node
def test_uma_linha_i_e_uma_r_por_aba():
    v = {"Cunha/1/1": "2", "Cunha/1/2": "1", "Elo/2/0": "3", "Elo/2/1": "3", "Rabichos/1/0": "2", "Perfuração e compressão/3/1": "1"}
    r = _node("console.log(JSON.stringify(D.gruposDaGrade('conexoes', e).map(g => [g.origem, D.linhasDe(g.itens)])));", v)
    assert r == [["CONEXÕES: CUNHA", [{"operacao": "I", "ativo": "6-CONC(CAA4,CAA2) 1-CONE(CAA4)"}]],
                 ["CONEXÕES: ELO", [{"operacao": "I", "ativo": "3-EF2H"}, {"operacao": "R", "ativo": "3-EF2H"}]],
                 ["CONEXÕES: PERF., COMPRESSÃO, RABICHOS E MULTIPLEX", [{"operacao": "I", "ativo": "3-CONP_P4 2-RB"}]]]
    r = _node("console.log(JSON.stringify(D.gruposDaGrade('apoios', e).map(g => [g.origem, D.linhasDe(g.itens)])));", {"Calçada e base/0/0": "2", "Cava/0/0": "1"})
    assert r == [["APOIOS", [{"operacao": "I", "ativo": "1-CAVAN 2-RECAL"}]]]


# ── ramais ──
TEXTOS = ["TROCAR 3 RS M AC", "trocar 2 rs m am [45m]", "TROCAR RS T AM [ 12,5 m]", "TROCAR 4 RS M AA CP-REDE [38m]", "TROCAR 1 RS T AA CP REDE", "TROCAR 5 RS MAC CPREDE", "TROCAR 0 RS M AC", "TROCAR 2 RS XYZ",
          "REINST. 2 RS M AM [40m]", "REINST 1 RS T SA", "REINSTALAR 1 RS M AA", "RS M AC", "2X IP", "IP X2", "IP", "TIPO N1", "REC. CALÇADA", "2X REC. CALCADA", "CONC. BASE", "", "TROCAR 1 RS M AC TROCAR 2 RS T AM",
          "TROCAR\u00a02\u00a0RS\u00a0M\u00a0AC", "TROCAR 2 RS M SA"]


def _tela(textos, corrosao=False):
    js = "console.log(JSON.stringify(D.itensDe(D.calcularRamais(e.t.map(t => D.ramalEfetivo({ texto: t }, e.c))))));"
    return [(x["operacao"], f"{x['qtd']}-{x['ativo']}") for x in _node(js, {"t": textos, "c": corrosao})]


@precisa_node
def test_modo_autonomo_igual_a_tela():
    rnd = random.Random(346)
    casos = [[t] for t in TEXTOS] + [[rnd.choice(TEXTOS) for _ in range(rnd.randint(2, 9))] for _ in range(12)]
    for textos in casos:
        js = "console.log(JSON.stringify(D.linhasDe(D.itensDe(D.calcularRamais(e.map(t => D.ramalEfetivo({ texto: t })))))));"
        linhas = rm.linhas_ramais_de_peca(textos)
        assert [{"operacao": l["operacao"], "ativo": l["ativo"]} for l in linhas] == _node(js, textos), textos
        assert len(linhas) <= 2


@precisa_node
def test_comprimento_da_linha_e_o_total():
    r = _tela(["TROCAR 3 RS M AC [65m]"])
    assert ("I", "65-MAC") in r and ("R", "65-MAC") in r and ("I", "3-RAMAL(TROCAR,MONO,AC,M35,N)") in r and ("I", "65-AC") in r
    r = _tela(["TROCAR 3 RS M AC"])                                # sem comprimento: 20 m instalando e 15 m retirando por ramal
    assert ("I", "60-MAC") in r and ("R", "45-MAC") in r


@precisa_node
def test_corrosao_troca_o_cabo_e_o_ajuste_manual_manda():
    assert ("I", "22-M316NI") in _tela(["TROCAR 1 RS T AM [22m]"], True) and ("R", "22-TAM") in _tela(["TROCAR 1 RS T AM [22m]"], True)
    assert ("I", "30-MAC") in _tela(["TROCAR 1 RS M AM [30m]"], True)
    r = _node("console.log(JSON.stringify(D.itensDe(D.calcularRamais([D.ramalEfetivo(e, true)])).map(x => x.qtd + '-' + x.ativo)));",
              {"texto": "TROCAR 1 RS M AM [30m]", "_aj": {"ni": False, "rede": "CA4", "q": "2", "m": "50"}})
    assert r[:2] == ["2-RAMAL(TROCAR,MONO,AM,CA4,N)", "50-MAM"]


@precisa_node
def test_combinacao_que_nao_existe_avisa_e_nao_entra():
    r = _node("console.log(JSON.stringify(D.calcularRamais([D.ramalEfetivo({ texto: 'REINST 1 RS M AA' }), D.ramalEfetivo({ texto: 'IP', _aj: { rede: 'CA10' } })])));")
    assert r["I"] == {} and r["R"] == {} and len(r["avisos"]) == 2


@precisa_node
def test_textos_colados():
    r = _node("console.log(JSON.stringify(D.textosColados(e)));", "RAMAIS\tTROCAR 2 RS M AC [45m]\t3\r\nTROCAR 1 RS T AM\n\n  \nIP\t2X IP\t-")
    assert r == ["TROCAR 2 RS M AC [45m]", "TROCAR 1 RS T AM", "2X IP"]


@precisa_node
@pytest.mark.parametrize("lig,ativo", [
    ({"f": "MONO", "cabo": "MAC", "m": "25"}, "1-MLIG 25-MAC 25-AC"),                                  # TASK-349: o padrão da planilha
    ({"f": "MONO", "cabo": "MAM", "m": "25"}, "1-MLIG(MAM) 25-MAM 25-AM"), ({"f": "MONO", "cabo": "MAM", "m": "25", "ni": True}, "1-MLIG 25-MAC 25-AC"),
    ({"f": "TRI", "cabo": "", "kva": "24", "m": "20"}, "1-TLIG 20-TAM 20-AM"), ({"f": "TRI", "cabo": "", "kva": "24,1", "m": "20"}, "1-TLIG(M3X16) 20-[M3x1x16+16] 20-AM"),
    ({"f": "TRI", "cabo": "", "kva": "42.39", "m": "20"}, "1-TLIG(M3X25) 20-[M3x1x25+25] 20-AM"), ({"f": "TRI", "cabo": "", "kva": "60", "m": "20", "ni": True}, "1-TLIG(M3X35NI) 20-[M3x1x35+35NI] 20-AM"),
    ({"f": "TRI", "cabo": "", "kva": "22", "m": "20", "ni": True}, "1-TLIG(M3X16NI) 20-M316NI 20-AM"), ({"f": "TRI", "cabo": "M3X120", "kva": "10", "m": "8"}, "1-TLIG(M3X120) 8-M3120 8-AM2"),
])
def test_ligacao(lig, ativo):
    assert _node("console.log(JSON.stringify(D.textoLigacao(e)));", dict(lig, q="1")) == ativo
    r = _node("console.log(JSON.stringify(D.linhasDe(D.itensDe(D.calcularLigacoes([e, e])))));", dict(lig, q="1"))
    assert len(r) == 1 and r[0]["ativo"].startswith("2-" + ativo.split()[0][2:])


# ── onde vale ──
def test_so_vale_na_base_com_os_ativos_de_peca():
    assert rm.usa_ativos_de_peca({"nomes": {"CONC", "CONP_P4", "RAMAL"}, "apelidos": {}}, "PARAIBANOVO")
    assert not rm.usa_ativos_de_peca({"nomes": {"CON", "RAMAL"}, "apelidos": {}}, "PARAIBANOVO")
    js, html = _ler("resumo.js"), _ler("resumo.html")
    assert "if (await abrirModalDaObra('ramais')) return;" in js and "await window.abrirModalDaObra('conexoes')" in js        # base sem os ativos: modais de antes
    assert "renderOutrosTable();" not in js                                                                                       # o Adicionar do Conexões antigo chamava uma função que não existe
    assert re.search(r'id="btn-apoios"[^>]* hidden ', html) and re.search(r'id="btn-linha-viva"[^>]* hidden ', html)


def _base(ativos):
    return [{"ativo": a, "projeto": "PARAIBANOVO", "componente": "", "codigo": "1", "origem": "", "mdo": "MATERIAL", "fator_i": "1", "fator_r": "1"} for a in ativos]


def test_no_navegador(tmp_path, monkeypatch):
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
    pecas = ["CONC", "CONE", "CONP_P4", "RAMAL", "MAC", "AC", "FITA_RAMAL", "ABRAC_FASE", "TAM", "AM", "RECAL", "LV_68049", "ABRAC_TRI", "LIGM"]
    base = _base(pecas)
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
                pag = nav.new_page(viewport={"width": 1440, "height": 900})
                pag.set_default_timeout(8000)
                erros = []
                pag.on("pageerror", lambda e: erros.append(str(e)))
                pag.route("https://**/*", lambda r: r.abort())
                atual = {"dados": base}
                pag.route("**/api/orcamento/dados", lambda r: r.fulfill(json=atual))
                token = create_jwt_token("teste-local", "teste@example.test", "operador")
                pag.context.add_init_script("localStorage.setItem('auth_token', %s); localStorage.setItem('projeto_selecionado', 'PARAIBANOVO');" % json.dumps(token))
                outros = "() => VinculacaoHost.outros().map(r => r.operacao + ' ' + r.ativo)"
                pag.goto(f"http://127.0.0.1:{porta}/resumo", wait_until="domcontentloaded")
                pag.locator("#btn-apoios").wait_for(state="visible")

                # Conexões: soma, desativa o que a base não tem e lança em Outros
                pag.locator("[data-modal-id=conexoes]").click()
                dlg = pag.get_by_role("dialog", name="Conexões")
                dlg.get_by_label("CAA4 – CAA2, Tri ×3").fill("2")
                dlg.get_by_role("tab", name="Elo").click()
                assert dlg.get_by_label("2H, Instalar").is_disabled()
                dlg.get_by_role("tab", name="Cunha", exact=True).click()
                assert dlg.get_by_label("CAA4 – CAA2, Tri ×3").input_value() == "2"        # trocar de aba não perde o que foi digitado
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                assert pag.evaluate(outros) == ["I 6-CONC(CAA4,CAA2)"]

                # Ramais: colar a lista, ajustar à mão, lançar; de novo substitui em vez de duplicar
                pag.locator("[data-modal-id=ramais]").click()
                dlg = pag.get_by_role("dialog", name="Ramais")
                dlg.get_by_role("button", name="Colar", exact=True).click()
                dlg.get_by_label("Lista de ramais, um por linha").fill("TROCAR 3 RS M AC [65m]\nTROCAR 1 RS T AM [22m]")
                dlg.get_by_role("button", name="Incluir linhas").click()
                assert dlg.get_by_label("Comprimento total em metros").first.input_value() == "65"
                dlg.get_by_label("Texto do ramal").first.fill("TROCAR 2 RS M AC [70m]")
                assert dlg.get_by_label("Quantidade").first.input_value() == "2"
                dlg.get_by_role("button", name="Remover linha").last.click()
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                gerado = ["I 6-CONC(CAA4,CAA2)", "I 2-RAMAL(TROCAR,MONO,AC,M35,N) 70-MAC 70-AC 2-FITA_RAMAL 2-ABRAC_FASE", "R 70-MAC 70-AC"]
                assert pag.evaluate(outros) == gerado
                assert pag.locator("#badge-ramais").inner_text() == "1"
                pag.on("dialog", lambda d: d.accept())
                pag.locator("[data-modal-id=ramais]").click()
                dlg.get_by_role("button", name="Adicionar à tabela Outros").click()
                assert pag.evaluate(outros) == gerado

                pag.locator("#btn-linha-viva").click()
                dlg = pag.get_by_role("dialog", name="Linha viva")
                dlg.get_by_label("Cobertura protetora, por fase, Qtd.").fill("3")
                pag.keyboard.press("Escape")
                assert not dlg.is_visible()

                # base sem os ativos de peça: sem os botões novos e com os modais de antes
                atual["dados"] = _base(["N1", "MAC"])
                pag.reload(wait_until="domcontentloaded")
                pag.locator("[data-modal-id=conexoes]").click()
                pag.locator("#modal-conexoes").wait_for(state="visible")
                assert not pag.locator("#btn-apoios").is_visible()
                pag.locator("#modal-conexoes input.con-tri").first.fill("1")
                pag.locator("#modal-conexoes .btn-primary", has_text="Adicionar").click()
                assert "I 3-C4" in pag.evaluate(outros)
                assert erros == []
                nav.close()
        finally:
            servidor.should_exit = True
            thread.join(timeout=5)
