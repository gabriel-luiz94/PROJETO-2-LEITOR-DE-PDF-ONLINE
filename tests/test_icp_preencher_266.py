"""TASK-266 — Planilha ICP preenchida (.xlsb editado no próprio arquivo).

A ICP real não vai para o repositório: os testes montam uma mini-ICP .xlsb (as abas e células que o preenchimento usa, no formato BIFF12)."""
import base64
import io
import json
import struct
import zipfile

import pytest
from fastapi.testclient import TestClient

import database
from middleware.auth_middleware import create_jwt_token
from services import icp_mapa
from services.icp_preencher import ErroICP, _dividir, preencher_icp
from services.icp_xlsb import XlsbEditor, _ler_registros, _registro, coluna_linha


# ── mini .xlsb ──
def _ws(s):
    return struct.pack("<I", len(s)) + s.encode("utf-16le")


def montar_xlsb(abas, textos=("TEXTO ANTIGO",), linhas_extras=0):
    """abas = {nome: {ref: valor}}; valor número, texto, ("isst", i) ou ("f", número) = célula com fórmula.
    `linhas_extras`: linhas vazias formatadas depois das usadas (como as ~1 milhão da ICP)."""
    arquivos, rels_wb, tipos = {}, [], []
    wb = bytearray(_registro(131, b""))
    for i, (nome, cels) in enumerate(abas.items(), 1):
        wb += _registro(156, struct.pack("<II", 0, i) + _ws(f"rId{i}") + _ws(nome))
        rels_wb.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.bin"/>')
        tipos.append(f'<Override PartName="/xl/worksheets/sheet{i}.bin" ContentType="application/vnd.ms-excel.worksheet"/>'
                     f'<Override PartName="/xl/worksheets/binaryIndex{i}.bin" ContentType="application/vnd.ms-excel.binIndexWs"/>')
        por_linha = {}
        for ref, v in cels.items():
            c, l = coluna_linha(ref)
            por_linha.setdefault(l, {})[c] = v
        sh = bytearray(_registro(129, b"") + _registro(145, b""))
        ultima = max(por_linha) if por_linha else 0
        for l in list(sorted(por_linha)) + list(range(ultima + 1, ultima + 1 + linhas_extras)):
            cols = por_linha.get(l, {})
            sh += _registro(0, struct.pack("<IIH", l, 0, 300) + b"\x00\x00\x00" + struct.pack("<I", 1) + struct.pack("<II", min(cols or [0]), max(cols or [0])))
            for c in sorted(cols):
                v, base = cols[c], struct.pack("<I", c) + b"\x07\x00\x00\x00"        # estilo 7: tem que ser mantido ao reescrever
                if isinstance(v, tuple) and v[0] == "f":
                    sh += _registro(9, base + struct.pack("<d", v[1]) + b"\x00\x00" + struct.pack("<I", 0))
                elif isinstance(v, tuple) and v[0] == "isst":
                    sh += _registro(7, base + struct.pack("<I", v[1]))
                elif isinstance(v, str):
                    sh += _registro(6, base + _ws(v))
                elif v is None:
                    sh += _registro(1, base)
                else:
                    sh += _registro(5, base + struct.pack("<d", v))
        sh += _registro(146, b"") + _registro(130, b"")
        arquivos[f"xl/worksheets/sheet{i}.bin"] = bytes(sh)
        arquivos[f"xl/worksheets/binaryIndex{i}.bin"] = b"indice"
        arquivos[f"xl/worksheets/_rels/sheet{i}.bin.rels"] = (
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex" Target="binaryIndex{i}.bin"/></Relationships>').encode()
    wb += _registro(157, struct.pack("<IIIdI", 1, 1, 100, 0.001, 4) + b"\x6a\x00") + _registro(132, b"")
    sst = _registro(159, struct.pack("<II", len(textos), len(textos))) + b"".join(_registro(19, b"\x00" + _ws(t)) for t in textos) + _registro(160, b"")
    arquivos["xl/workbook.bin"] = bytes(wb)
    arquivos["xl/sharedStrings.bin"] = sst
    arquivos["xl/vbaProject.bin"] = b"VBA-NAO-MEXER" * 10
    arquivos["xl/_rels/workbook.bin.rels"] = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                             + "".join(rels_wb) + "</Relationships>").encode()
    ct = ('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + "".join(tipos) + "</Types>").encode()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        for n, d in arquivos.items():
            z.writestr(n, d)
    return buf.getvalue()


def calc_prop(conteudo):
    wb = zipfile.ZipFile(io.BytesIO(conteudo)).read("xl/workbook.bin")
    return next(p for t, _b, p in _ler_registros(wb) if t == 157)


# ── escritor ──
def test_reescrever_sem_editar_mantem_os_bytes_das_abas():
    x = montar_xlsb({"A": {"A1": 1.0, "B2": "oi", "C3": ("f", 2.0)}})
    ed = XlsbEditor(x)
    novo = zipfile.ZipFile(io.BytesIO(ed.salvar()))
    orig = zipfile.ZipFile(io.BytesIO(x))
    assert all(novo.read(n) == orig.read(n) for n in orig.namelist())


def test_escreve_numero_texto_e_apaga_mantendo_estilo_e_o_resto():
    x = montar_xlsb({"PLAN": {"A1": 1.0, "C1": 3.0, "B5": "x", "A9": ("f", 9.0)}, "OUTRA": {"A1": 5.0}}, linhas_extras=50)
    ed = XlsbEditor(x)
    ed.escrever("PLAN", "B1", 2)                                  # entre duas células da linha
    ed.escrever("PLAN", "C1", "TROCADO")                          # troca (texto vai para a tabela compartilhada)
    ed.escrever("PLAN", "B5", None)                               # apaga
    ed.escrever("PLAN", "D3", "NOVA LINHA")                       # linha que não existia
    ed.escrever("PLAN", "A20", 7.5)                               # depois da última usada (entre as linhas vazias formatadas)
    ed.escrever("PLAN", "E2", "TEXTO ANTIGO")                     # texto que já existe: reaproveita o índice
    novo = ed.salvar()
    e2 = XlsbEditor(novo)
    assert e2.ler("PLAN", ["A1", "B1", "C1", "B5", "D3", "A20", "A9", "E2"]) == {
        "A1": 1.0, "B1": 2.0, "C1": "TROCADO", "B5": None, "D3": "NOVA LINHA", "A20": 7.5, "A9": "=fórmula", "E2": "TEXTO ANTIGO"}
    z, z0 = zipfile.ZipFile(io.BytesIO(novo)), zipfile.ZipFile(io.BytesIO(x))
    assert z.read("xl/vbaProject.bin") == z0.read("xl/vbaProject.bin")
    assert z.read("xl/worksheets/sheet2.bin") == z0.read("xl/worksheets/sheet2.bin")          # aba não editada: igual
    assert "xl/worksheets/binaryIndex1.bin" not in z.namelist() and "xl/worksheets/binaryIndex2.bin" in z.namelist()
    assert b"binaryIndex1" not in z.read("[Content_Types].xml") and b"binaryIndex1" not in z.read("xl/worksheets/_rels/sheet1.bin.rels")
    assert calc_prop(novo)[24] & 1 and not calc_prop(x)[24] & 1                                  # recalcula tudo ao abrir
    regs = _ler_registros(z.read("xl/worksheets/sheet1.bin"))
    c1 = next(p for t, _b, p in regs if t == 7 and struct.unpack_from("<I", p, 0)[0] == 2)
    assert c1[4:8] == b"\x07\x00\x00\x00"                                                         # estilo da célula mantido
    sst = [p for t, _b, p in _ler_registros(z.read("xl/sharedStrings.bin"))]
    assert struct.unpack_from("<II", sst[0], 0)[1] == 3                                          # TEXTO ANTIGO + TROCADO + NOVA LINHA


def test_celula_com_formula_e_recusada():
    ed = XlsbEditor(montar_xlsb({"P": {"A1": ("f", 1.0)}}))
    assert ed.tem_formula("P", "A1") and not ed.tem_formula("P", "B1")
    ed.escrever("P", "A1", 2)
    with pytest.raises(ValueError, match="fórmula"):
        ed.salvar()


def test_coluna_le_textos_compartilhados_e_inline():
    ed = XlsbEditor(montar_xlsb({"M": {"A2": ("isst", 0), "A3": "BOA VIAGEM", "B3": "RECIFE", "A4": 4.0}}))
    assert ed.coluna("M", "A", 2) == [(2, "TEXTO ANTIGO"), (3, "BOA VIAGEM"), (4, 4.0)]


# ── preenchimento ──
def mini_icp():
    return montar_xlsb({
        "DASHBORD": {"C4": "UNIDADE DE PROJETOS", "E4": ("f", 0), "H13": None},
        "ODI": {"D3": ("f", 0), "C11": "M", "D11": 999.0, "E11": 9.0, "AH11": ("f", 0)},          # lista de um preenchimento anterior: é limpa
        "ODD": {"D3": ("f", 0)},
        "DESAT2": {"D2": "VELHO", "E2": 1.0, "F2": "LM"},
        "MUNICÍPIO_UTD": {"A1": "BAIRRO", "B1": "MUNICIPIO", "A2": "BOA VIAGEM", "B2": "RECIFE", "A3": "CENTRO", "B3": "CARUARU", "A4": "CENTRO", "B4": "RECIFE"},
        "N1": {"A4": None, "G6": 3.0},
    }, linhas_extras=20)


@pytest.fixture
def mapa_falso(monkeypatch):
    """O mapeamento (icp_mapa) tem testes próprios: aqui ele devolve um bloco N1 e um item da DESAT."""
    def odi(ents, com_parametros=True):
        return {"linhas": [], "sem_bloco": [{"ativo": "ATR_TEMP", "modo": "LM", "itens": {}}],
                "blocos": [{"aba": "N1", "titulo": "N1", "l": 4, "cabo": False, "celulas": [{"celula": "A4", "valor": 2.0}],
                            "ajustes": [{"celula": "G6", "valor": 1.5, "codigo": "3428086", "de": 3.0}], "avisos": ["G9 travado"], "avulsos": [],
                            "ativos": ["N1"], "gerados": {"3428086": 3.0, "SDEMU3203II": 2.0, "2202040": 32.04864}}]}

    def odd(ents):
        return {"sem_item": [], "linhas": [{"tipo": "POSTE", "categoria": "POSTE_DT", "item": "PT_DT_9 A 14 METROS", "qtd": 1.0, "modo": "LM",
                                            "ativos": "11300D", "obs": "", "gerados": {"SDEMU1004RD": 1.0}}]}
    monkeypatch.setattr("services.icp_preencher.mapear_odi", odi)
    monkeypatch.setattr("services.icp_preencher.mapear_odd", odd)


ODI = [{"mdo": "MATERIAL", "codigo": "3428086", "desc": "PARAFUSO", "qtd": 3}, {"mdo": "MAO-DE-OBRA", "codigo": "SDEMU3203II", "desc": "INST", "qtd": 2},
       {"mdo": "MATERIAL", "codigo": "2402002", "desc": "CARTUCHO", "qtd": 3}, {"mdo": "MATERIAL", "codigo": "2202040", "desc": "CABO", "qtd": 32.05},
       {"mdo": "MATERIAL", "codigo": "3428086", "desc": "PARAFUSO", "qtd": 1}]
ODD = [{"mdo": "MAO-DE-OBRA", "codigo": "SDEMU1004RD", "desc": "RETIRAR POSTE", "qtd": 1}, {"mdo": "MATERIAL", "codigo": "7930005", "desc": "SUCATA", "qtd": 1}]
CAB = {"nota": "123", "sap": "900", "bairro": "Boa Viagem", "municipio": "Recife", "projetista": "GABRIEL", "area": "urbano",
       "tipo_nota": "EXTENSÃO DE REDE MT (PDE)", "placa": "pl 12"}


def test_preenche_titulo_abas_desat_e_listas_com_avulsos(mapa_falso):
    r = preencher_icp(mini_icp(), [], ODI, ODD, CAB)
    ed = XlsbEditor(r["arquivo"])
    assert ed.ler("DASHBORD", ["C4", "H13", "H14", "H15", "H16"]) == {"C4": "BOA VIAGEM", "H13": "URBANO", "H14": "EXTENSÃO DE REDE MT (PDE)",
                                                                       "H15": "RECIFE", "H16": "PL 12"}
    assert ed.ler("ODI", ["D4", "G4", "D5", "G5", "D7", "D3"]) == {"D4": "123", "G4": "900", "D5": "Boa Viagem", "G5": "Recife", "D7": "GABRIEL", "D3": "=fórmula"}
    assert ed.ler("N1", ["A4", "G6"]) == {"A4": 2.0, "G6": 1.5}
    assert ed.ler("DESAT2", ["B2", "C2", "D2", "E2", "F2"]) == {"B2": "POSTE", "C2": "POSTE_DT", "D2": "PT_DT_9 A 14 METROS", "E2": 1.0, "F2": "LM"}
    lista = [list(ed.ler("ODI", [f"{c}{l}" for c in "CDEFG"]).values()) for l in range(11, 16)]
    assert lista == [["M", 2202040.0, 32.05, 1600.0, "CABO"],                   # gerado (a sobra de arredondamento não vira avulso)
                     ["M", 3428086.0, 3.0, 1600.0, "PARAFUSO"],                 # gerado: 3 das 4 unidades
                     ["N", "SDEMU3203II", 2.0, 1000.0, "INST"],
                     ["M", 2402002.0, 3.0, 1600.0, "CARTUCHO"],                 # avulsos no fim
                     ["M", 3428086.0, 1.0, 1600.0, "PARAFUSO"]]
    assert ed.ler("ODI", ["AH11"]) == {"AH11": "=fórmula"}
    assert [list(ed.ler("ODD", [f"{c}{l}" for c in "CDEF"]).values()) for l in (11, 12)] == [["N", "SDEMU1004RD", 1.0, 1000.0], ["M", 7930005.0, 1.0, 1600.0]]
    assert r["resumo"]["odi"]["avulsos"] == 2 and r["resumo"]["odd"]["avulsos"] == 1
    assert any("G9 travado" in a for a in r["avisos"]) and any("ATR_TEMP" in a for a in r["avisos"])


def test_local_pelo_municipio_e_avisos_do_titulo(mapa_falso):
    ed = XlsbEditor(preencher_icp(mini_icp(), [], [], [], {"bairro": "Centro", "municipio": "Caruaru"})["arquivo"])
    assert ed.ler("DASHBORD", ["C4"]) == {"C4": "CENTRO"}
    r = preencher_icp(mini_icp(), [], [], [], {"bairro": "Inexistente"})
    assert any("MUNICÍPIO_UTD" in a for a in r["avisos"]) and any("área" in a for a in r["avisos"]) and any("tipo da nota" in a for a in r["avisos"])


def test_arquivo_que_nao_e_icp():
    with pytest.raises(ErroICP):
        preencher_icp(b"nao e zip", [], [], [], {})
    with pytest.raises(ErroICP, match="DASHBORD"):
        preencher_icp(montar_xlsb({"X": {}}), [], [], [], {})


def test_dividir_codigo_automatico_vai_avulso():
    g, a, av = _dividir({"SDETU5011SI": {"tipo": "N", "qtd": 1, "desc": ""}}, {"SDETU5011SI": 1, "999": 2})
    assert g == [] and a == [("N", "SDETU5011SI", 1, "")] and av == ["999: as abas da ICP geram 2, mas o orçamento não tem"]


def test_altura_do_poste_ambigua():
    assert [icp_mapa.altura_do_poste(n) for n in ("11300D", "12600D", "111000R", "75150F", "101500D")] == [11, 12, 11, 7.5, 10]


# ── rota ──
@pytest.fixture
def client(tmp_path, monkeypatch, mapa_falso):
    monkeypatch.setattr(database, "DB_PATH", str(tmp_path / "teste.db"))
    database.init_db()
    import app as appmod
    import routers.orcamento as ro
    monkeypatch.setattr(ro, "get_merged_orcamento", lambda _uid: [])
    return TestClient(appmod.app)


def test_rota_exportar_icp(client):
    h = {"Authorization": f"Bearer {create_jwt_token('u', 'u@x.com', 'operador')}"}
    assert "PLANO DE OBRAS" in client.get("/api/orcamento/icp-titulo", headers=h).json()["tipos_nota"]
    dados = {"odi": ODI, "odd": ODD, "cabecalho": {"nota": "1"}, "pedido": {"cabos": [], "outros": [], "obra": {"municipio": "RECIFE", "bairro": "BOA VIAGEM"}}}
    r = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    assert r.status_code == 200 and r.headers["content-type"].startswith("application/vnd.ms-excel.sheet.binary")
    info = json.loads(base64.b64decode(r.headers["X-ICP-Avisos"]))
    assert info["resumo"]["odi"] == {"gerados": 3, "avulsos": 2}
    assert XlsbEditor(r.content).ler("DASHBORD", ["C4"]) == {"C4": "BOA VIAGEM"}           # local vem da obra quando o cabeçalho não tem
    sem_pedido = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps({"odi": ODI})})
    assert sem_pedido.status_code == 400 and "Montar Orçamento" in sem_pedido.json()["detail"]
    xlsx = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsx", b"x")}, data={"dados": json.dumps(dados)})
    assert xlsx.status_code == 400
