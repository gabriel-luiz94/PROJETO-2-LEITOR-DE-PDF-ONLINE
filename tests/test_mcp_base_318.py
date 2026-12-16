"""TASK-318 — agente MCP e a base de orçamento: buscar, ler, verificar ativo, propor (prévia + simulação nas obras) e publicar/desfazer (escrita + admin)."""
import pytest

from services import publicar_ativo as pub_real
from services.mcp_orcacore import nucleo
from services.mcp_orcacore.nucleo import ErroMCP, Sessao
from services.rascunho_ativo import avaliar
from test_mcp_orcacore_312 import BASE, _row, fonte  # noqa: F401  (Fonte falsa, obras e base mínima do 081)


class PubFalsa:
    ErroPublicacao = pub_real.ErroPublicacao

    def __init__(self):
        self.publicadas, self.desfeitas, self.conflito = [], [], False

    def _atuais(self, nome):
        return [r for r in BASE if r["ativo"].split("(")[0].split("=")[0] == nome]

    def versao(self, projeto, nome, sb=None):
        at = self._atuais(nome)
        return {"assinatura": pub_real.assinatura(at), "linhas": [pub_real._so_campos(r) for r in at], "tem_anterior": False,
                "anterior_em": None, "anterior_por": None}

    def previa(self, projeto, nome, linhas, sb=None, renomear_de=None):
        ava = avaliar(BASE, linhas, projeto)
        at = self._atuais(nome)
        novas = ava["linhas"] if not ava["erros"] else []
        return {**ava, "diff": pub_real.diff(at, novas) if novas else {"novas": [], "alteradas": [], "removidas": [], "iguais": 0},
                "chamadores": [], "assinatura": pub_real.assinatura(at), "existe": bool(at), "tem_anterior": False}

    def publicar(self, admin, projeto, nome, linhas, esperada=None, forcar=False, sb="auto", renomear_de=None):
        if self.conflito or esperada != pub_real.assinatura(self._atuais(nome)):
            raise pub_real.ErroPublicacao("Este ativo mudou desde que você o abriu.", 409)
        self.publicadas.append((admin, projeto, nome, linhas, esperada))
        return {"status": "ok", "linhas": len(linhas), "removidas": len(self._atuais(nome)), "nuvem": False, "assinatura": "nova", "avisos": []}

    def desfazer(self, admin, projeto, nome, sb="auto"):
        self.desfeitas.append(nome)
        return {"status": "ok", "linhas": 2, "removidas": 2, "nuvem": False, "assinatura": "x"}


@pytest.fixture
def pub(fonte, monkeypatch):
    p = PubFalsa()
    monkeypatch.setattr(fonte, "publicacao", lambda: p, raising=False)
    monkeypatch.setattr(nucleo, "_auditar", lambda *a, **k: None)
    return p


def _s(role="operador"):
    return Sessao(user={"user_id": "u1", "email": "u1@exemplo.test", "role": role}, projeto="081")


ESTAI_NOVO = [dict(pub_real._so_campos(r), fator_i=(6 if r["codigo"] == "4401002" else r["fator_i"])) for r in BASE if r["ativo"] == "ESTAI"]


def test_buscar_na_base(fonte, pub):
    r = nucleo.buscar_na_base(_s(), "cordoalha", fonte=fonte)
    assert [a["ativo"] for a in r["ativos"]] == ["ESTAI"] and "desc_codigo" in r["ativos"][0]["encontrado_em"]
    assert any("4401002" in c for c in r["ativos"][0]["codigos"])
    assert nucleo.buscar_na_base(_s(), "12600", fonte=fonte)["ativos"][0]["ativo"] == "12600D"
    with pytest.raises(ErroMCP, match="2 letras"):
        nucleo.buscar_na_base(_s(), "x", fonte=fonte)


def test_ler_ativo_base(fonte, pub):
    r = nucleo.ler_ativo_base(_s(), "ESTAI", fonte=fonte)
    assert len(r["linhas"]) == 2 and r["assinatura"]
    with pytest.raises(ErroMCP, match="não está na base"):
        nucleo.ler_ativo_base(_s(), "XPTO", fonte=fonte)


def test_verificar_ativo(fonte, pub):
    r = nucleo.verificar_ativo(_s(), "ESTAI", fonte=fonte)
    assert r["ok"] and {x["codigo"]: x["qtd"] for x in r["instalacao"]}["4401002"] == 5
    ruim = nucleo.verificar_ativo(_s(), "XPTO(cabo=S04)", fonte=fonte)
    assert not ruim["ok"] and ruim["avisos"] and "alerta" in ruim


def test_propor_valida_mostra_diff_e_simula_nas_obras_sem_gravar(fonte, pub):
    r = nucleo.propor_mudanca_base(_s(), "ESTAI", ESTAI_NOVO, fonte=fonte)
    assert not r["erros"] and r["assinatura"]
    assert [a["campos"] for a in r["diff"]["alteradas"]] == [["fator_i"]]
    sim = {o["obra"]: o for o in r["simulacao"]["obras"]}
    assert set(sim) == {"obra_1"}                                                          # só a obra que usa o ESTAI
    assert sim["obra_1"]["mudancas"] == [{"lista": "odi", "codigo": "4401002", "desc": "CORDOALHA 7,9", "antes": 5.0, "depois": 6.0}]
    assert pub.publicadas == [] and fonte.gravadas == 0
    # a base em uso não mudou: o cálculo seguinte continua com 5
    assert {x["codigo"]: x["qtd"] for x in nucleo.verificar_ativo(_s(), "ESTAI", fonte=fonte)["instalacao"]}["4401002"] == 5


def test_propor_recusa_linha_invalida(fonte, pub):
    ruim = [dict(ESTAI_NOVO[0], lv="Z")]
    r = nucleo.propor_mudanca_base(_s(), "ESTAI", ruim, fonte=fonte)
    assert r["erros"] and "simulacao" not in r


def test_publicar_exige_escrita_admin_e_assinatura(fonte, pub, monkeypatch):
    assin = nucleo.propor_mudanca_base(_s(), "ESTAI", ESTAI_NOVO, fonte=fonte)["assinatura"]
    with pytest.raises(ErroMCP, match="escrita"):
        nucleo.publicar_mudanca_base(_s("admin"), "ESTAI", ESTAI_NOVO, assin, fonte=fonte)
    monkeypatch.setenv("ORCACORE_MCP_ESCRITA", "1")
    with pytest.raises(ErroMCP, match="administrador"):
        nucleo.publicar_mudanca_base(_s(), "ESTAI", ESTAI_NOVO, assin, fonte=fonte)
    with pytest.raises(ErroMCP, match="assinatura"):
        nucleo.publicar_mudanca_base(_s("admin"), "ESTAI", ESTAI_NOVO, "", fonte=fonte)
    with pytest.raises(ErroMCP, match="mudou desde.*refaça a prévia"):
        nucleo.publicar_mudanca_base(_s("admin"), "ESTAI", ESTAI_NOVO, "assinatura-velha", fonte=fonte)
    s = _s("admin")
    nucleo._ctx(s, fonte)
    r = nucleo.publicar_mudanca_base(s, "ESTAI", ESTAI_NOVO, assin, fonte=fonte)
    assert r["status"] == "ok" and len(pub.publicadas) == 1 and pub.publicadas[0][1] == "PERNAMBUCO" and pub.publicadas[0][4] == assin
    assert s._ctx == {}                                                                   # a base mudou: recarrega
    assert nucleo.desfazer_mudanca_base(s, "ESTAI", fonte=fonte)["status"] == "ok" and pub.desfeitas == ["ESTAI"]


def test_criar_ativo_novo(fonte, pub):
    novo = [pub_real._so_campos(_row("ATR_TESTE", "SDEMU3801II", "ATERRAMENTO"))]
    r = nucleo.propor_mudanca_base(_s(), "ATR_TESTE", novo, fonte=fonte)
    assert not r["erros"] and r["existe"] is False and len(r["diff"]["novas"]) == 1
    assert r["simulacao"]["obras"] == [] and r["simulacao"]["obs"]


def test_propor_com_limite_zero_nao_simula(fonte, pub):
    """TASK-334: limite_obras=0 = prévia rápida (sem procurar nem recalcular obras)."""
    r = nucleo.propor_mudanca_base(_s(), "ESTAI", ESTAI_NOVO, limite_obras=0, fonte=fonte)
    assert r["assinatura"] and r["simulacao"]["obras"] == [] and "desligada" in r["simulacao"]["obs"]
