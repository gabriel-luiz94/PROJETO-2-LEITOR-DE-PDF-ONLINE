"""TASK-343: o preenchimento da ICP escolhe o "DEFINIR POSTE" (D4) das abas de estrutura em poste circular pelo poste das estruturas."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from services.icp_macros import carregar_modelo
from services.icp_mapa import escolher_poste_da_aba, esforco_do_poste, opcao_do_poste
from services.icp_preencher import opcoes_de_poste

OPS = ["1000/12", "1500/12", "2000/12"]


def test_esforco_do_poste():
    assert esforco_do_poste("111000R") == (11, 1000, "R")
    assert esforco_do_poste("11600FV") == (11, 600, "FV")
    assert esforco_do_poste("75150F") == (7.5, 150, "F")
    assert esforco_do_poste("CM") is None


def test_opcao_pelo_esforco():
    assert opcao_do_poste("111000R", OPS) == ("1000/12", "")
    assert opcao_do_poste("141000R", OPS) == ("1000/12", "")          # 14 m: a aba só tem 12 m, vale o esforço
    assert opcao_do_poste("121500R", OPS) == ("1500/12", "")
    assert opcao_do_poste("122000R", OPS) == ("2000/12", "")
    o, nota = opcao_do_poste("11600R", OPS)                           # sem 600: a menor acima, com aviso
    assert o == "1000/12" and "600" in nota


def test_erro_de_digitacao_da_icp_e_fibra_modular():
    o, nota = opcao_do_poste("122000R", ["1000/12", "1500/12", "20000/12"])
    assert o == "20000/12" and "20000/12" in nota
    tt = ["1000/12", "1500/12", "400/11FV", "600/12FV"]
    assert opcao_do_poste("11600FV", tt)[0] == "600/12FV"
    assert opcao_do_poste("9400FV", tt)[0] == "400/11FV"
    assert opcao_do_poste("111000R", tt)[0] == "1000/12"


def test_maioria_e_aviso_so_quando_a_fixacao_muda():
    classes = {"1000/12": "a", "1500/12": "a", "2000/12": "b"}
    o, av = escolher_poste_da_aba({"111000R": 5, "121500R": 1}, OPS, classe=classes.get)
    assert o == "1000/12" and av == []                                 # 1000 e 1500 dão a mesma fixação
    o, av = escolher_poste_da_aba({"111000R": 2, "122000R": 1}, OPS, classe=classes.get)
    assert o == "1000/12" and len(av) == 1 and "2000/12" in av[0]


def test_opcoes_lidas_das_formulas_da_v163():
    m = carregar_modelo("1.63")
    n4 = opcoes_de_poste(m, "N4 R")
    assert set(n4) == {"1000/12", "1500/12", "2000/12"}
    assert n4["1000/12"] == n4["1500/12"] != n4["2000/12"]
    assert "20000/12" in opcoes_de_poste(m, "N3+CFU R")
    assert {"400/11FV", "600/12FV"} <= set(opcoes_de_poste(m, "TT R"))
    assert opcoes_de_poste(m, "N4") == {}                              # aba de poste DT: sem o campo
