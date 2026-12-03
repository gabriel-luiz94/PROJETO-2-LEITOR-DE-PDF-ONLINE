"""TASK-290 — ARRED INTEIRO_MIN1: arredonda cada uso a 0 casas, mas um uso com quantidade gera pelo menos 1 (espaçador por vão de CAZ7,94)."""
import pytest

from services import orcamento_calc as calc
from services.orcamento_arred import VALORES_ARRED, aplicar_arred, normalizar_arred


def test_normaliza():
    assert "INTEIRO_MIN1" in VALORES_ARRED
    assert {normalizar_arred(x) for x in ("inteiro_min1", "Inteiro min1", "INTEIRO MIN 1", "inteiro_min_1")} == {"INTEIRO_MIN1"}


@pytest.mark.parametrize("x,esperado", [(0.0, 0.0), (0.3, 1.0), (0.5, 1.0), (1.4, 1.0), (1.5, 2.0), (3.75, 4.0), (30 * 0.1, 3.0)])
def test_aplica(x, esperado):
    assert aplicar_arred(x, "INTEIRO_MIN1") == esperado


def test_inteiro_continua_igual():
    assert aplicar_arred(0.3, "INTEIRO") == 0.0 and aplicar_arred(1.5, "INTEIRO") == 2.0


def _base():
    return [{"ativo": "CAZ7,94", "desc_ativo": "d", "componente": "CAZ7,94", "projeto": "", "mdo": "MATERIAL", "codigo": "3426163",
             "desc_codigo": "ESPAC", "fator_i": 0.125, "fator_r": 0, "filtro": "2.CONDUTOR", "origem": "", "lv": "A", "arred": "INTEIRO_MIN1"}]


def test_espacador_por_vao():
    vaos = [3, 12, 20, 35, 41]                       # 0,375→1 · 1,5→2 · 2,5→3 · 4,375→4 · 5,125→5
    cabos = [{"ativo": f"CAZ7,94 1 {v}", "operacao": "I"} for v in vaos]
    r = calc.processar_calculo(cabos, [], "", _base())
    assert [x["total"] for x in r["resultado"] if x["codigo"] == "3426163"] == [15.0]
