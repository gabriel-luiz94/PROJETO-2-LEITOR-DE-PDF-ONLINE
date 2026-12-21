"""TASK-289 (obra real 9101578692): o bloco/item da ICP pelo TÍTULO e não só pela aba (FLBIT na aba «IT-1», IBIT na «TCI-T»); na DESAT, entre itens gêmeos,
o nome do ativo vence (B1BT → B1BT, não B3BT) e o serviço de retirada escolhe a estrutura (B3_2 = 3205 → N3, não N4)."""
import json
import os

from services import icp_mapa

ENTS = json.load(open(os.path.join(os.path.dirname(__file__), "dados", "entidades_obra_9101578692.json"), encoding="utf-8"))


def _ent(ativo, op):
    return next(e for e in ENTS if e["ativo"] == ativo and e["operacao"].endswith(op))


def test_nomes_do_bloco_pelo_titulo():
    assert "FLBIT" in icp_mapa._nomes_do_cand({"aba": "IT-1", "titulo": "FLBIT"})
    assert "FLBITR" in icp_mapa._nomes_do_cand({"aba": "IT-1 R", "titulo": "FLBIT [ R ] - PT CIRCULAR"})
    assert "CEJ2" in icp_mapa._nomes_do_cand({"aba": "CEJ2", "titulo": "CEJ2 POSTE DT"})
    assert "CE4R" in icp_mapa._nomes_do_cand({"aba": "CE-4 R", "titulo": "CE-4 [ R ] POSTE CIRCULAR"})


def test_odi_flbit_e_ibit_no_bloco_do_nome():
    for ativo, aba in (("FLBIT", "IT-1"), ("IBIT", "TCI-T")):
        b = icp_mapa.mapear_odi([_ent(ativo, "I")])["blocos"]
        assert [x["aba"] for x in b] == [aba], ativo


def test_bt_nua_vai_inteira_como_avulso_na_odi():
    """B4BT (BT nua) ia para «FLABIM 90°» (multiplexado monofásico); depois, pela semelhança, para «LN1»: a ICP não tem bloco de BT nua (pedido do usuário)."""
    m = icp_mapa.mapear_odi([_ent("B4BT", "I")])
    assert m["blocos"] == [] and "BT nua" in m["sem_bloco"][0]["motivo"]
    from services.exportar_relatorio_xlsx import por_que_icp
    assert por_que_icp({"tipo": "avulso", "motivo": "adicionado — estrutura de BT nua"}).startswith("Estrutura de BT nua")


def test_semelhanca_nao_liga_bloco_com_material_travado_que_o_ativo_nao_tem():
    e = dict(_ent("B4BT", "I"), ativo="XPTO")                              # mesmos códigos, sem a regra da BT nua
    assert all(x["aba"] not in ("IM-2 90", "IM-3") for x in icp_mapa.mapear_odi([e])["blocos"])


def test_odd_nome_e_servico():
    from services import icp_versao
    for ativo, item in (("B1BT", "B1BT"), ("B2BT", "B2BT"), ("B4BT", "B4BT"), ("B1MT", "B1MT"), ("B3_2", "N3")):
        with icp_versao.usar("1.62"):                                   # TASK-339: entidades gravadas com as sucatas da época da V1.62
            ls = icp_mapa.mapear_odd([_ent(ativo, "R")])["linhas"]
        assert [l["item"] for l in ls] == [item], ativo
