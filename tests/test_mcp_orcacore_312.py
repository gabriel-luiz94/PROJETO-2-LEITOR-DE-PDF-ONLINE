"""TASK-312/313/314 — servidor MCP do OrçaCore: ferramentas de leitura e de escrita (com desfazer), limites e o registro no servidor MCP.
As ferramentas usam uma Fonte falsa (obras em memória, base mínima do projeto Pernambuco) e o histórico num SQLite temporário."""
import asyncio
import copy
import json
import os
import re
import sqlite3
import subprocess
import sys

import pytest

from services.autonomo.pipeline import Contexto
from services.autonomo.totalizadora import REGRA_PADRAO
from services.mcp_orcacore import aprendizado, historico, nucleo
from services.mcp_orcacore.nucleo import ErroMCP, Sessao
from test_icp_preencher_266 import mapa_falso, mini_icp  # noqa: F401  (mini-ICP e mapeamento falso da TASK-266)

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _row(ativo, codigo, desc, mdo="MAO-DE-OBRA", fi=1, fr=0):
    return {"id": 1, "user_id": None, "ativo": ativo, "desc_ativo": ativo, "componente": ativo.split("(")[0].split("=")[0], "projeto": "PERNAMBUCO",
            "mdo": mdo, "codigo": codigo, "desc_codigo": desc, "fator_i": fi, "fator_r": fr, "filtro": "", "origem": None, "lv": "A",
            "arred": "NORMAL", "formula_i": "", "formula_r": ""}


BASE = [_row("12600D", "SDEMU1004II", "INSTALAR POSTE 9 A 14 M"), _row("12600D", "3341000", "POSTE DT 12/600", "MATERIAL"),
        _row("12600D", "SDEMU1004RD", "RETIRAR POSTE", fi=0, fr=1), _row("ESTAI", "SDEMU3002II", "INSTALAR ESTAI NO SOLO"),
        _row("ESTAI", "4401002", "CORDOALHA 7,9", "MATERIAL", fi=5), _row("CAVA_ROCHA", "SDEMU3007II", "CAVA EM ROCHA")]
CAVA = json.load(open(os.path.join(RAIZ, "data", "pacotes", "081", "cava_rocha.json"), encoding="utf-8"))


def _linha(op, ativo):
    return {"entidade": "0", "operacao": op, "ativo": ativo, "texto": "DESENHO"}


class FonteFalsa(nucleo.Fonte):
    def __init__(self):
        self.obras = {}
        self.gravadas = 0

    def contexto(self, projeto_codigo, user_id):
        return Contexto(projeto_codigo=projeto_codigo, projeto_nome="PERNAMBUCO", user_id=user_id,
                        regras_conversao=[dict(REGRA_PADRAO)], base_orcamento=BASE)

    def base_validacao(self):
        return BASE

    def postes(self, projeto):
        return None

    def perfil(self, projeto):
        return None

    def nomes_relatorio(self, projeto):
        return None

    def cava(self, projeto):
        return CAVA

    def listar(self, user, projeto):
        return [{"id": o["id"], "nome": o["nome"], "data": o["data"], "minha": o["dono"] == user["user_id"]} for o in self.obras.values()]

    def buscar(self, user, obra_id, projeto):
        o = self.obras.get(obra_id)
        return None if o is None else dict(copy.deepcopy(o), minha=o["dono"] == user["user_id"])

    def dono(self, obra_id):
        o = self.obras.get(obra_id)
        return (o is not None), (o or {}).get("dono")

    def gravar(self, user, registro):
        o = self.obras[registro["id"]]
        o.update({k: registro[k] for k in ("nome", "data", "dados_json", "publica")})
        self.gravadas += 1


def _obra(fonte, id_, nome, outros, dono="u1", cabos=None):
    fonte.obras[id_] = {"id": id_, "nome": nome, "data": "01/12/2026", "projeto": "081", "publica": False, "tipo": "obra", "dono": dono,
                        "dados_json": json.dumps({"cabos": {"bodyId": "body-cabos", "data": cabos or []}, "outros": {"bodyId": "body-outros", "data": outros}})}


@pytest.fixture
def fonte(tmp_path, monkeypatch):
    banco = str(tmp_path / "hist.db")

    def conn():
        c = sqlite3.connect(banco)
        c.execute("""CREATE TABLE IF NOT EXISTS mcp_historico (id INTEGER PRIMARY KEY AUTOINCREMENT, obra_id TEXT NOT NULL, user_id TEXT,
                     criado_em TEXT NOT NULL, descricao TEXT NOT NULL, dados_json TEXT NOT NULL)""")
        return c
    monkeypatch.setattr(historico, "_conn", conn)
    banco_apr = str(tmp_path / "apr.db")
    original = aprendizado._conn

    def conn_apr():
        import database
        monkeypatch.setattr(database, "DB_PATH", banco_apr)
        return original()
    monkeypatch.setattr(aprendizado, "_conn", conn_apr)
    monkeypatch.delenv("ORCACORE_MCP_ESCRITA", raising=False)
    f = FonteFalsa()
    _obra(f, "obra_1", "9101578692 RUA DAS FLORES", [_linha("I", "12600D"), _linha("I", "12600D"), _linha("I", "ESTAI")])
    _obra(f, "obra_2", "OBRA DE OUTRO", [_linha("I", "12600D")], dono="u2")
    return f


def _s():
    return Sessao(user={"user_id": "u1", "email": "u1@exemplo.test", "role": "operador"}, projeto="081")


# ── leitura ──
def test_listar_e_abrir_com_ids_de_linha(fonte):
    assert nucleo.listar_obras(_s(), "flores", fonte=fonte)["obras"][0]["id"] == "obra_1"
    a = nucleo.abrir_obra(_s(), "9101578692", fonte=fonte)                       # pelo trecho do nome
    assert a["id"] == "obra_1" and [x["id"] for x in a["outros"]] == ["O1", "O2", "O3"] and a["outros"][2]["ativo"] == "ESTAI"
    with pytest.raises(ErroMCP):
        nucleo.abrir_obra(_s(), "nao-existe", fonte=fonte)


def test_calcular_e_detalhar(fonte):
    r = nucleo.calcular_orcamento(_s(), "obra_1", fonte=fonte)
    assert r["odi"] == {"linhas": 4, "materiais": 2, "servicos": 2} and r["odd"]["linhas"] == 0
    d = nucleo.detalhar_resultado(_s(), "obra_1", codigo="SDEMU1004II", fonte=fonte)
    assert d["odi"][0]["qtd"] == 2 and d["odd"] == []
    a = nucleo.detalhar_resultado(_s(), "obra_1", ativo="ESTAI", fonte=fonte)
    assert {x["codigo"] for x in a["instalacao"]} == {"SDEMU3002II", "4401002"} and a["retirada"] == []


def test_prever_cava_pela_conta_da_icp(fonte):
    p = nucleo.prever_cava(_s(), "obra_1", municipio="Caruaru", fonte=fonte)
    assert p["f"] == 3 and p["cavas"] == 1 and p["linha"] == "1-CAVA_ROCHA"           # 3 × 0,6028 = 1,81 → 1,8 → 1
    assert nucleo.prever_cava(_s(), "obra_1", municipio="Recife", fonte=fonte)["cavas"] == 0
    assert "município" in nucleo.prever_cava(_s(), "obra_1", fonte=fonte)["mensagem"]


def test_validar_obra_aponta_ativo_que_nao_existe(fonte):
    _obra(fonte, "obra_3", "COM ERRO", [_linha("I", "12600D"), _linha("I", "POSTE_INEXISTENTE")])
    v = nucleo.validar_obra(_s(), "obra_3", fonte=fonte)
    assert v["nao_encontrados"] and any("POSTE_INEXISTENTE" in (a["mensagem"] or "") for a in v["achados"])
    assert nucleo.validar_obra(_s(), "obra_1", fonte=fonte)["nao_encontrados"] == []


def test_comparar_e_exportar_com_a_icp(fonte, monkeypatch, tmp_path, mapa_falso):
    caminho = tmp_path / "ICP.xlsb"
    caminho.write_bytes(mini_icp())
    with pytest.raises(ErroMCP, match="xlsb"):
        nucleo.comparar_com_icp(_s(), "obra_1", str(tmp_path / "nao.xlsb"), fonte=fonte)
    c = nucleo.comparar_com_icp(_s(), "obra_1", str(caminho), municipio="Caruaru", fonte=fonte)
    assert c["total"] == len(c["diferencas"]) and set(c["por_tipo"]) == {"qtd_diferente", "so_na_icp", "so_no_orcacore", "linha_repetida"}
    assert caminho.read_bytes() == mini_icp()                                                # a ICP de referência não é alterada
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    saida = tmp_path / "saida"
    saida.mkdir()
    r = nucleo.exportar(_s(), "obra_1", str(saida), caminho_icp=str(caminho), nota="123", fonte=fonte)
    assert sorted(os.path.basename(x) for x in r["arquivos"]) == ["NOTA_123_ICP.xlsb", "NOTA_123_RELATORIO_ORCAMENTO.xlsx"]


def test_consultar_ativo_e_manual(fonte):
    c = nucleo.consultar_ativo(_s(), "ESTAI", fonte=fonte)
    assert {x["codigo"] for x in c["linhas"]} == {"SDEMU3002II", "4401002"}
    with pytest.raises(ErroMCP):
        nucleo.consultar_ativo(_s(), "NAO_EXISTE", fonte=fonte)
    secoes = nucleo.decisoes_registradas(_s(), "cava")["secoes"]
    assert secoes and all("cava" in x.lower() for x in secoes)
    d = nucleo.decisoes_registradas(_s())
    assert d["manual_do_projeto"] and any("INTEIRO_MIN1" in x for x in d["secoes"])          # parte comum + 081


def test_manual_separado_por_projeto(fonte):
    outro = Sessao(user={"user_id": "u1"}, projeto="229")
    d = nucleo.decisoes_registradas(outro)
    assert not d["manual_do_projeto"] and d["secoes"]                                          # só a parte comum
    assert not any("INTEIRO_MIN1" in x or "A70P" in x for x in d["secoes"])                    # nada de Pernambuco em outro projeto
    assert nucleo._manual_do_projeto("../segredo") == "" and nucleo._manual_do_projeto("081").endswith(os.path.join("projetos", "081.md"))


# ── aprendizado contínuo (TASK-315) ──
def test_aprendizado_so_vale_depois_de_aprovado_e_e_por_projeto(fonte):
    s081, s229 = _s(), Sessao(user={"user_id": "u1"}, projeto="229")
    r = nucleo.registrar_aprendizado(s081, "Conector", "Em S1/0 x A35P usar o conector 2400042.", "obra_1, linha O3")
    assert r["status"] == "proposta" and "proposta" in r["mensagem"]
    again = nucleo.registrar_aprendizado(s081, "Conector", "em s1/0 X a35p, usar o conector 2400042", "")
    assert again["id"] == r["id"] and "Já estava" in again["mensagem"]                         # não duplica (sem caixa/pontuação)
    d = nucleo.decisoes_registradas(s081)
    assert not any("2400042" in x for x in d["secoes"]) and d["propostas_pendentes"][0]["id"] == r["id"]
    nucleo.decidir_aprendizado(s081, r["id"], "aprovar")
    d = nucleo.decisoes_registradas(s081, "conector")
    assert any("2400042" in x and f"Aprendizado {r['id']}" in x for x in d["secoes"]) and not d["propostas_pendentes"]
    assert not any("2400042" in x for x in nucleo.decisoes_registradas(s229)["secoes"])         # outro projeto não herda
    with pytest.raises(ErroMCP, match="não encontrado"):
        nucleo.decidir_aprendizado(s229, r["id"], "arquivar")
    nucleo.decidir_aprendizado(s081, r["id"], "arquivar", "mudou a norma")
    assert not any("2400042" in x for x in nucleo.decisoes_registradas(s081)["secoes"])
    assert nucleo.listar_aprendizados(s081, "arquivado")["aprendizados"][0]["motivo"] == "mudou a norma"


def test_aprendizado_transicoes_e_limites(fonte):
    s = _s()
    r = nucleo.registrar_aprendizado(s, "Tema", "Regra A")
    nucleo.decidir_aprendizado(s, r["id"], "rejeitar")
    with pytest.raises(ErroMCP, match="não pode passar"):
        nucleo.decidir_aprendizado(s, r["id"], "aprovar")                                      # rejeitado não volta
    with pytest.raises(ErroMCP, match="Decisão"):
        nucleo.decidir_aprendizado(s, r["id"], "talvez")
    with pytest.raises(ErroMCP, match="tema e o texto"):
        nucleo.registrar_aprendizado(s, "", "x")
    with pytest.raises(ErroMCP, match="até"):
        nucleo.registrar_aprendizado(s, "T", "x" * 1001)
    assert nucleo.registrar_aprendizado(s, "Tema", "Regra A")["id"] != r["id"]               # o rejeitado pode ser proposto de novo


# ── escrita ──
def test_escrita_desligada_por_padrao(fonte):
    with pytest.raises(ErroMCP, match="desligadas"):
        nucleo.adicionar_linhas(_s(), "obra_1", "outros", [{"operacao": "I", "ativo": "ESTAI"}], fonte=fonte)
    assert fonte.gravadas == 0


def test_adicionar_editar_remover_e_desfazer(fonte, monkeypatch):
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    original = fonte.obras["obra_1"]["dados_json"]
    r = nucleo.adicionar_linhas(_s(), "obra_1", "outros", [{"operacao": "*i", "ativo": "ESTAI"}], fonte=fonte)
    assert r["adicionadas"] == [{"id": "O4", "operacao": "*I", "ativo": "ESTAI"}]
    e = nucleo.editar_linha(_s(), "obra_1", "O1", ativo="12600D ESTAI", fonte=fonte)
    assert e["antes"]["ativo"] == "12600D" and e["depois"]["ativo"] == "12600D ESTAI"
    rm = nucleo.remover_linhas(_s(), "obra_1", ["O2"], fonte=fonte)
    assert rm["removidas"][0]["id"] == "O2"
    assert [x["ativo"] for x in nucleo.abrir_obra(_s(), "obra_1", fonte=fonte)["outros"]] == ["12600D ESTAI", "ESTAI", "ESTAI"]
    snap = json.loads(fonte.obras["obra_1"]["dados_json"])
    assert snap["totalizadora"]["data"]                                                   # Totalizadora refeita como a tela faria
    for _ in range(3):
        nucleo.desfazer(_s(), "obra_1", fonte=fonte)
    assert fonte.obras["obra_1"]["dados_json"] == original
    with pytest.raises(ErroMCP, match="desfazer"):
        nucleo.desfazer(_s(), "obra_1", fonte=fonte)


def test_limites_da_escrita(fonte, monkeypatch):
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    with pytest.raises(ErroMCP, match="10"):
        nucleo.adicionar_linhas(_s(), "obra_1", "outros", [{"operacao": "I", "ativo": "ESTAI"}] * 11, fonte=fonte)
    with pytest.raises(ErroMCP, match="Operação"):
        nucleo.adicionar_linhas(_s(), "obra_1", "outros", [{"operacao": "X", "ativo": "ESTAI"}], fonte=fonte)
    with pytest.raises(ErroMCP, match="outro usuário"):
        nucleo.editar_linha(_s(), "obra_2", "O1", ativo="ESTAI", fonte=fonte)
    with pytest.raises(ErroMCP, match="não existe"):
        nucleo.remover_linhas(_s(), "obra_1", ["O9"], fonte=fonte)
    with pytest.raises(ErroMCP, match="inválido"):
        nucleo.editar_linha(_s(), "obra_1", "X1", ativo="ESTAI", fonte=fonte)
    assert fonte.gravadas == 0                                                                 # nada recusado chegou a gravar


def test_lancar_cava_substitui_a_anterior(fonte, monkeypatch):
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    fonte.obras["obra_1"]["dados_json"] = json.dumps({"cabos": {"data": []}, "outros": {"data": [
        _linha("I", "12600D"), _linha("I", "12600D"), _linha("I", "ESTAI"), _linha("I", "7-CAVA_ROCHA")]}})
    r = nucleo.lancar_cava(_s(), "obra_1", municipio="Caruaru", fonte=fonte)
    assert r["cavas"] == 1 and r["removidas"] == [{"operacao": "I", "ativo": "7-CAVA_ROCHA"}]
    ativos = [x["ativo"] for x in nucleo.abrir_obra(_s(), "obra_1", fonte=fonte)["outros"]]
    assert ativos.count("1-CAVA_ROCHA") == 1 and "7-CAVA_ROCHA" not in ativos


def test_exportar_so_grava_em_pasta_local(fonte, monkeypatch, tmp_path):
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    with pytest.raises(ErroMCP, match="pasta"):
        nucleo.exportar(_s(), "obra_1", str(tmp_path / "nao_existe"), fonte=fonte)
    r = nucleo.exportar(_s(), "obra_1", str(tmp_path), nota="9101578692", fonte=fonte)
    assert len(r["arquivos"]) == 1 and r["arquivos"][0].endswith("NOTA_9101578692_RELATORIO_ORCAMENTO.xlsx") and os.path.getsize(r["arquivos"][0]) > 0
    r2 = nucleo.exportar(_s(), "obra_1", str(tmp_path), nota="9101578692", fonte=fonte)
    assert r2["arquivos"][0] != r["arquivos"][0]                                              # nunca sobrescreve


# ── servidor MCP ──
mcp = pytest.importorskip("mcp")


def _nomes(app):
    return {t.name for t in asyncio.run(app.list_tools())}


SEMPRE = {"listar_obras", "abrir_obra", "ver_obra_aberta", "ver_geometria", "validar_obra", "calcular_orcamento", "detalhar_resultado", "consultar_ativo", "prever_cava",
           "comparar_com_icp", "decisoes_registradas", "registrar_aprendizado", "listar_aprendizados", "decidir_aprendizado",
           "buscar_na_base", "ler_ativo_base", "verificar_ativo", "propor_mudanca_base",                        # TASK-318
           "ler_regras_vinculo", "propor_regra_vinculo", "analisar_vinculos"}                                                        # TASK-319
ESCRITA = {"criar_obra", "adicionar_linhas", "vincular", "vincular_automaticamente", "editar_linhas", "vincular_varios", "ler_desenho_no_plugin", "ver_pedido_plugin", "editar_linha", "remover_linhas", "lancar_cava", "desfazer", "exportar",
           "publicar_mudanca_base", "desfazer_mudanca_base", "publicar_regra_vinculo", "desfazer_regra_vinculo"}


def test_servidor_so_mostra_escrita_quando_ligada(fonte, monkeypatch):
    from services.mcp_orcacore.servidor import criar_servidor
    assert _nomes(criar_servidor(fonte)) == SEMPRE
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    assert _nomes(criar_servidor(fonte)) == SEMPRE | ESCRITA


def test_ferramenta_chamada_pelo_servidor(fonte, monkeypatch):
    from services.mcp_orcacore import servidor
    monkeypatch.setattr(servidor, "usuario_do_ambiente", lambda: {"user_id": "u1", "email": "u1@exemplo.test", "role": "operador"})
    monkeypatch.setenv("ORCACORE_MCP_PROJETO", "081")
    app = servidor.criar_servidor(fonte)
    r = asyncio.run(app.call_tool("prever_cava", {"obra": "obra_1", "municipio": "Caruaru"}))
    d = json.loads(r.content[0].text)
    assert not r.is_error and d["cavas"] == 1 and d["f"] == 3 and d["linha"] == "1-CAVA_ROCHA"
    from mcp.server.mcpserver.exceptions import ToolError
    with pytest.raises(ToolError, match="não encontrada"):                                   # a mensagem do OrçaCore chega ao agente (não um erro genérico)
        asyncio.run(app.call_tool("abrir_obra", {"obra": "nao-existe"}))


def test_stdio_responde_sem_sujar_a_saida():
    """O processo `orcacore_mcp.py` fala MCP pelo stdin/stdout: inicializa e lista as ferramentas (nada de log no stdout)."""
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    async def rodar():
        env = {**os.environ, "ORCACORE_MCP_ESCRITA": "", "ORCACORE_MCP_EMAIL": "ninguem@exemplo.test", "ORCACORE_MCP_PROJETO": "081"}
        params = StdioServerParameters(command=sys.executable, args=[os.path.join(RAIZ, "orcacore_mcp.py")], env=env)
        async with stdio_client(params) as (r, w):
            async with ClientSession(r, w) as sessao:
                await sessao.initialize()
                nomes = {t.name for t in (await sessao.list_tools()).tools}
                erro = await sessao.call_tool("listar_obras", {})
                return nomes, erro
    nomes, erro = asyncio.run(asyncio.wait_for(rodar(), 60))
    assert nomes == SEMPRE
    assert erro.is_error and "Nenhum usuário do OrçaCore" in erro.content[0].text          # usuário desconhecido: recusa clara, nada lido


def test_ninguem_do_orcacore_importa_o_pacote_mcp():
    for pasta in ("services", "routers", "middleware"):
        for raiz, _d, arquivos in os.walk(os.path.join(RAIZ, pasta)):
            if "mcp_orcacore" in raiz:
                continue
            for a in arquivos:
                if a.endswith(".py"):
                    t = open(os.path.join(raiz, a), encoding="utf-8").read()
                    # TASK-317: a rota «Conectar IA» só importa o pacote dentro das funções (nunca no topo do módulo)
                    padrao = r"^(from|import)\s+(mcp\b|services\.mcp_orcacore)" if a == "conectar_ia.py" else r"^\s*(from|import)\s+(mcp\b|services\.mcp_orcacore)"
                    if a == "ponte_mcp.py":       # TASK-328: a ponte do online usa só services.mcp_orcacore.ponte (biblioteca padrão)
                        t = t.replace("from services.mcp_orcacore.ponte import", "")
                    assert not re.search(padrao, t, re.M), a
    for a in ("main.py", "app.py", "desktop.py"):
        p = os.path.join(RAIZ, a)
        if os.path.exists(p):
            # TASK-328: o app.py só pode chamar «ligar ao abrir» dentro de função, no desktop
            t = open(p, encoding="utf-8").read()
            assert not re.search(r"^(from|import)\s+(mcp\b|services\.mcp_orcacore)", t, re.M), a
            assert t.count("mcp_orcacore") <= (1 if a == "app.py" else 0), a
    import ast
    ponte = ast.parse(open(os.path.join(RAIZ, "services", "mcp_orcacore", "ponte.py"), encoding="utf-8").read())
    mods = {n.module if isinstance(n, ast.ImportFrom) else al.name for n in ast.walk(ponte) if isinstance(n, (ast.Import, ast.ImportFrom))
            for al in (n.names if isinstance(n, ast.Import) else [None])}
    assert not any(m and (m == "mcp" or m.startswith("mcp.")) for m in mods), mods
    assert "mcp" not in open(os.path.join(RAIZ, "requirements.txt"), encoding="utf-8").read().split()


def test_validar_obra_aceita_linha_F(fonte):
    """TASK-325: F (fictício) é válido na tela; a validação do agente não acusa «Operação 'F' inválida»."""
    _obra(fonte, "obra_f", "COM F", [_linha("F", "@P1"), _linha("F", "12300D, CE1"), _linha("I", "12600D")])
    v = nucleo.validar_obra(_s(), "obra_f", fonte=fonte)
    assert not any("inválida" in (a["mensagem"] or "") for a in v["achados"])
