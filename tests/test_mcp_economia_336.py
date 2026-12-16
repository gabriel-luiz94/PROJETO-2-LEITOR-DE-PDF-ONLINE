"""TASK-336 — economia de tokens no agente: obra em texto curto, vínculo só pendente, ajuste parcial de ativo e diff compacto."""
import pytest

from services import publicar_ativo as pub_real
from services.mcp_orcacore import nucleo
from services.mcp_orcacore.nucleo import ErroMCP
from test_mcp_base_318 import PubFalsa, _s, pub  # noqa: F401
from test_mcp_orcacore_312 import BASE, fonte  # noqa: F401
from test_mcp_vinculos_322 import obra_vao  # noqa: F401


def test_abrir_obra_compacta(obra_vao):
    r = nucleo.abrir_obra(_s(), "vao", fonte=obra_vao, compacto=True)
    assert r["cabos"][0] == "C1 I 3xA35P(7,94)-13,8kV 40 m" and r["outros"][1] == "O2 I 12600D, N1, N3"
    assert isinstance(nucleo.abrir_obra(_s(), "vao", fonte=obra_vao)["cabos"][0], dict)          # padrão do núcleo continua o completo


def test_analisar_vinculos_so_pendentes(obra_vao):
    tudo = nucleo.analisar_vinculos(_s(), "vao", fonte=obra_vao)
    pend = nucleo.analisar_vinculos(_s(), "vao", fonte=obra_vao, so_pendentes=True)
    assert {c["id"] for c in pend["cabos"]} == set(tudo["pendentes"]["cabos"])
    assert {e["id"] for e in pend["estruturas"]} == set(pend["pendentes"]["estruturas"]) and "ok" in pend


def test_ajuste_parcial_troca_uma_linha(fonte, pub):
    atuais = [pub_real._so_campos(r) for r in BASE if r["ativo"] == "ESTAI"]
    alvo = next(r for r in atuais if r["codigo"] == "4401002")
    nova = dict(alvo, fator_i=6)
    ls = nucleo.linhas_com_ajuste(_s(), "ESTAI", acrescentar=[nova], remover=[{"ativo": alvo["ativo"], "codigo": "4401002"}], fonte=fonte)
    assert len(ls) == len(atuais) and [r["fator_i"] for r in ls if r["codigo"] == "4401002"] == [6]
    r = nucleo.propor_mudanca_base(_s(), "ESTAI", ls, fonte=fonte, compacto=True)
    assert not r["erros"] and r["diff"]["iguais"] == len(atuais) - 1
    with pytest.raises(ErroMCP, match="nenhuma linha"):
        nucleo.linhas_com_ajuste(_s(), "ESTAI", remover=[{"ativo": "ESTAI", "codigo": "999"}], fonte=fonte)
