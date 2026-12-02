"""TASK-280: avulsos da ICP encaixados nos blocos que a ICP já tem (estrutura usada no orçamento ou aba-catálogo), conferidos no emulador."""
import services.icp_encaixe as ie
from services.icp_formula import VAZIO
from services.icp_preencher import _trocar


class _Ed:
    def __init__(self, abas):
        self.abas = {a: a for a in abas}


class IcpFalsa:
    """Uma ICP mínima: cada bloco gera, por item, G×A (GxA) ou G (G); item travado usa o G padrão. A lista é recalculada a cada GERAR LISTA."""

    def __init__(self, blocos):
        self.blocos = blocos
        self.cel = {}
        self.ed = _Ed({b["aba"] for b in blocos})
        self.regeracoes = 0

    def valor(self, aba, ref):
        return self.cel.get((aba, ref), VAZIO)

    def escrever(self, aba, ref, valor):
        self.cel[(aba, ref)] = valor
        return True

    def _lista(self):
        tot = {}
        for b in self.blocos:
            for i in b["itens"]:
                a = self.cel.get((b["aba"], f"A{i['a']}"), "")
                if a in ("", None, VAZIO):
                    continue
                g = self.cel.get((b["aba"], f"G{i['l']}"), i["g"]) if not i.get("trava") else i["g"]
                if g in ("", None, VAZIO):
                    continue
                q = g * a if i["d"] == "GxA" else g
                if q:
                    tot[i["cod"]] = tot.get(i["cod"], 0.0) + q
        return [["M", c, q, 1600, ""] for c, q in tot.items()]

    def gerar_lista(self):
        self.regeracoes += 1

    def enviar_odi(self):
        return self._lista()


def _bloco(aba, itens, l=4):
    return {"aba": aba, "l": l, "titulo": aba, "itens": [dict(it, a=l) for it in itens]}


def _usar(monkeypatch, blocos):
    monkeypatch.setattr(ie, "carregar", lambda: {"blocos": blocos, "desat": []})


def _orc(**q):
    return {c: {"tipo": "M", "qtd": v, "desc": ""} for c, v in q.items()}


def test_bloco_ja_usado_sobe_o_fator(monkeypatch):
    blocos = [_bloco("N3", [{"l": 6, "cod": "111", "g": 2.0, "d": "GxA"}, {"l": 7, "cod": "222", "g": None, "d": "GxA"}])]
    _usar(monkeypatch, blocos)
    icp = IcpFalsa(blocos)
    icp.cel[("N3", "A4")] = 2
    lista = icp.enviar_odi()                                            # gera 111 × 4; o orçamento ainda tem 222 × 3
    nova, enc, _av = ie.encaixar_odi(icp, _orc(**{"111": 4, "222": 3}), lista, {("N3", 4): 2}, {})
    assert ie.erros(_orc(**{"111": 4, "222": 3}), nova) == {}
    assert enc and enc[0]["aba"] == "N3" and icp.cel[("N3", "G7")] == 1.5


def test_aba_catalogo_e_ligada_so_para_o_codigo(monkeypatch):
    blocos = [_bloco("PARAF M16X", [{"l": 6, "cod": "333", "g": 1.0, "d": "GxA"}, {"l": 7, "cod": "444", "g": None, "d": "GxA"}])]
    _usar(monkeypatch, blocos)
    icp = IcpFalsa(blocos)
    nova, enc, _av = ie.encaixar_odi(icp, _orc(**{"444": 5}), [], {}, {})
    assert ie.erros(_orc(**{"444": 5}), nova) == {}
    assert icp.cel[("PARAF M16X", "A4")] == 1 and icp.cel[("PARAF M16X", "G6")] == ""      # o outro parafuso do catálogo foi zerado
    assert enc[0]["aba"] == "PARAF M16X"


def test_estrutura_que_a_obra_nao_tem_nunca_e_ligada(monkeypatch):
    blocos = [_bloco("CE-3 CF", [{"l": 6, "cod": "555", "g": 1.0, "d": "GxA"}])]
    _usar(monkeypatch, blocos)
    icp = IcpFalsa(blocos)
    nova, enc, _av = ie.encaixar_odi(icp, _orc(**{"555": 2}), [], {}, {})
    assert enc == [] and nova == [] and icp.cel == {}


def test_tentativa_que_cria_diferenca_nova_e_desfeita(monkeypatch):
    blocos = [_bloco("CONECTORES", [{"l": 6, "cod": "666", "g": 3.0, "d": "GxA", "trava": True},
                                     {"l": 7, "cod": "777", "g": None, "d": "GxA"}])]
    _usar(monkeypatch, blocos)
    icp = IcpFalsa(blocos)
    nova, enc, _av = ie.encaixar_odi(icp, _orc(**{"777": 2}), [], {}, {})
    assert enc == [] and nova == []                                    # ligar o bloco geraria 666 (travado): não fica
    assert icp.cel.get(("CONECTORES", "A4")) == "" and icp.cel.get(("CONECTORES", "G7")) == ""


def test_de_para_da_icp_troca_o_codigo_do_orcamento():
    linhas = [{"codigo": "2412001", "qtd": 4, "desc": "CONETOR PERF 16-95/4-35", "mdo": "MATERIAL"}, {"codigo": "999", "qtd": 1}]
    out = _trocar(linhas, {"2412001": "2412002"}, {"2412002": "CONECTOR PERF 25,0- 95,0"})
    assert out[0]["codigo"] == "2412002" and out[0]["desc"] == "CONECTOR PERF 25,0- 95,0" and out[1] == linhas[1]
    assert linhas[0]["codigo"] == "2412001"                            # a lista original não muda
