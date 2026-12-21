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
from services.icp_preencher import ErroICP, preencher_icp
from services.icp_xlsb import XlsbEditor, _ler_registros, _registro, coluna_linha


# ── mini .xlsb ──
def _ws(s):
    return struct.pack("<I", len(s)) + s.encode("utf-16le")


def montar_xlsb(abas, textos=("TEXTO ANTIGO",), linhas_extras=0, colunas=None, linhas_formatadas=()):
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
        sh = bytearray(_registro(129, b""))
        for a, b, ixfe in (colunas or {}).get(nome, []):                                # BrtColInfo: formato da coluna
            sh += _registro(60, struct.pack("<IIIIH", a, b, 2560, ixfe, 2))
        sh += _registro(145, b"")
        ultima = max(por_linha) if por_linha else 0
        for l in list(sorted(por_linha)) + list(range(ultima + 1, ultima + 1 + linhas_extras)):
            cols = por_linha.get(l, {})
            fmt = (nome, l) in linhas_formatadas                                        # linha com formato próprio (fGhostDirty, estilo 11)
            sh += _registro(0, struct.pack("<IIH", l, 11 if fmt else 0, 300) + bytes([0, 0x40 if fmt else 0, 0]) + struct.pack("<I", 1) + struct.pack("<II", min(cols or [0]), max(cols or [0])))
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


def test_celula_nova_herda_o_formato_da_linha_ou_da_coluna():
    """Célula criada com o estilo 0 (Normal, bloqueado) travava a macro da PESQUISA, que apaga a SERV com a aba protegida."""
    x = montar_xlsb({"P": {"A1": 1.0, "A3": 1.0}}, colunas={"P": [(1, 3, 163)]}, linhas_formatadas={("P", 2)})
    ed = XlsbEditor(x)
    for ref in ("B1", "E1", "C2", "B3", "D10"):                 # B1: coluna formatada; E1: sem formato; C2: linha nova; B3: linha com formato; D10: linha nova
        ed.escrever("P", ref, "x")
    regs = _ler_registros(zipfile.ZipFile(io.BytesIO(ed.salvar())).read("xl/worksheets/sheet1.bin"))
    estilos, linhas, linha = {}, {}, None
    for t, _b, p in regs:
        if t == 0:
            linha = struct.unpack_from("<I", p, 0)[0]
            linhas[linha] = (struct.unpack_from("<I", p, 4)[0], p[11])
        elif t == 7:
            estilos[(linha, struct.unpack_from("<I", p, 0)[0])] = struct.unpack_from("<I", p, 4)[0] & 0xFFFFFF
    assert estilos == {(0, 1): 163, (0, 4): 0, (1, 2): 163, (2, 1): 11, (9, 3): 163}
    assert linhas[1] == (0, 0) and linhas[9] == (0, 0)          # linha nova: sem formato próprio, não oculta


def test_celula_com_formula_e_recusada():
    ed = XlsbEditor(montar_xlsb({"P": {"A1": ("f", 1.0)}}))
    assert ed.tem_formula("P", "A1") and not ed.tem_formula("P", "B1")
    ed.escrever("P", "A1", 2)
    with pytest.raises(ValueError, match="fórmula"):
        ed.salvar()


def test_coluna_le_textos_compartilhados_e_inline():
    ed = XlsbEditor(montar_xlsb({"M": {"A2": ("isst", 0), "A3": "BOA VIAGEM", "B3": "RECIFE", "A4": 4.0}}))
    assert ed.coluna("M", "A", 2) == [(2, "TEXTO ANTIGO"), (3, "BOA VIAGEM"), (4, 4.0)]


# ── calculador de fórmulas ──
def test_calculador_semantica_do_excel():
    vals = {"P": {(0, 0): 2.0, (1, 0): "x", (2, 0): 4.0, (0, 1): "a", (1, 1): "B", (2, 1): "a", (0, 2): 10.0, (1, 2): 20.0, (2, 2): 30.0,
                  (5, 0): "PROJETO", (6, 0): 2402000.0}}
    f = {"P": {"E1": "=SUMIF(B1:B3;\"A\";C1:C3)", "E2": "=IF(A9=\"\";\"vazio\";\"cheio\")", "E3": "=A2*2", "E4": "=IFERROR(A2*2;-1)",
               "E5": "=VLOOKUP(\"b\";B1:C3;2;0)", "E6": "=ROUND(2.345;2)+ROUNDUP(0.1;0)", "E7": "=OR(A1=2;A6)", "E8": "=A9",
               "E9": "=SUMIF(A1:A9;\"2402000\";C1:C9)", "E10": "=$'P'.A1&\"-\"&LEFT(\"ABCDE\";2)", "E11": "=SUM(A1:A3)",
               "E12": "=VLOOKUP(\"2402000\";A7:B7;1;0)", "E13": "=$'X'.$#REF!$#REF!", "E14": "=IF(A1>1;;5)"}}
    from services.icp_formula import ErroExcel, Livro
    L = Livro(f, lambda a: vals.get(a, {}))
    v = lambda ref: L.valor("P", int(ref[1:]) - 1, ord(ref[0]) - 65)
    assert v("E1") == 40.0                                              # texto sem maiúsculas
    assert v("E2") == "vazio" and v("E8") == 0.0                        # vazio = "" na comparação; fórmula que aponta para vazio dá 0
    assert isinstance(v("E3"), ErroExcel) and v("E4") == -1.0           # texto em conta: #VALUE!
    assert v("E5") == 20.0 and v("E6") == 3.35 and v("E7") is True       # OR ignora texto vindo de referência
    assert v("E9") == 0.0                                               # (a coluna C não tem linha 7) — critério numérico casa com número
    assert v("E10") == "2-AB" and v("E11") == 6.0                       # SUM ignora texto
    assert isinstance(v("E12"), ErroExcel)                              # VLOOKUP não converte texto em número
    assert isinstance(v("E13"), ErroExcel) and v("E13").codigo == "#REF!"
    assert v("E14") == 0.0                                              # argumento omitido


# ── preenchimento: mini-ICP com a cadeia das macros ──
def F(cache=0.0):
    return ("f", cache)


MODELO = {
    "formulas": {
        "DASHBORD": {"H4": "=VLOOKUP($C$4;$MUNICÍPIO_UTD.A:E;4;0)", "B10": "=VLOOKUP($C$4;$MUNICÍPIO_UTD.A:E;5;0)"},
        "N1": {"D6": '=IF(AND($A$4<>"";G6<>"");$A$4*G6;"")', "L6": '=IF(D6<>"";C6;"")', "M6": "=D6",
               "D7": '=IF(AND($A$4<>"";G7<>"");G7;"")', "L7": '=IF(D7<>"";C7;"")', "M7": "=D7"},
        "XXX": {"A1": "=$N1.L6", "B1": "=$N1.M6", "A2": "=$N1.L7", "B2": "=$N1.M7"},
        "Mat_Base_2": {f"{c}{r}": f for r in (4, 5, 6) for c, f in (("B", f"=N{r}"), ("C", f"=ROUND(G{r};2)"), ("G", f"=SUMIF($XXX.$A:$A;N{r};$XXX.$B:$B)"))},
        "TAB-DESAT": {"F1": '=SUMIFS($DESAT2.$E$2:$E$100;$DESAT2.$D$2:$D$100;"PT_DT_9 A 14 METROS")*1',
                      "F2": '=SUMIFS($DESAT2.$E$2:$E$100;$DESAT2.$D$2:$D$100;"PT_DT_9 A 14 METROS")*2'},
        "DESAT3": {f"{c}{r}": f for r in (2, 3, 4) for c, f in (("C", f"=ROUND(K{r};2)"), ("K", f"=SUMIF($'TAB-DESAT'.E:E;B{r};$'TAB-DESAT'.F:F)"))},
    },
    "ultimas": {},
    "filtros": {"Mat_Base_2": {"cabecalho": 3, "fim": 6}, "DESAT3": {"cabecalho": 1, "fim": 4}},
    "limpar_tudo": [["N1", "A:A"], ["DESAT2", "B2:F100"], ["10.", "C:G"]],
}


def mini_icp():
    return montar_xlsb({
        "DASHBORD": {"C4": "UNIDADE DE PROJETOS", "H4": F(), "B10": F(), "B14": "VELHO", "B16": "VELHO", "H13": "X"},
        "MUNICÍPIO_UTD": {"A1": "BAIRRO", "B1": "MUNICIPIO", "D1": "REGIAO", "E1": "CONTRATO",
                          "A2": "BOA VIAGEM", "B2": "RECIFE", "D2": "METROPOLITANO", "E2": 4600084574.0,
                          "A3": "CENTRO", "B3": "CARUARU", "D3": "CENTRO", "E3": 4600088280.0,
                          "A4": "UNIDADE DE PROJETOS", "D4": "RECIFE"},
        "GRUPO_ITEM": {"A1": "CONT", "B1": "CONTRATO", "C1": "GRUPO", "D1": "ITEM", "E1": "EPS",
                       "A2": 4600060426.0, "B2": 4600060426.0, "C2": "PI1", "D2": 40.0, "E2": "ECO",
                       "A3": 4600084574.0, "B3": 4600084574.0, "C3": "LP1", "D3": 10.0, "E3": "TELLUS",
                       "A4": 4600084574.0, "B4": 4600084574.0, "C4": "LP1", "D4": 20.0, "E4": "TELLUS"},
        "Planilha3": {"A1": "CONT", "B1": "EPS", "C1": "TIPO", "D1": "COD", "E1": "QUANT", "F1": "CENTRO", "G1": "DESC",
                      "A2": 4600060426.0, "B2": "ECO", "C2": "N", "D2": "SDX1", "E2": 0.0, "F2": 1000.0, "G2": "OUTRO",
                      "A3": 4600084574.0, "B3": "TELLUS", "C3": "N", "D3": "SDX2", "E3": 0.0, "F3": 1000.0, "G3": "SERV A",
                      "A4": 4600084574.0, "B4": "TELLUS", "C4": "N", "D4": "SDX3", "E4": 0.0, "F4": 1000.0, "G4": "SERV B"},
        "SERV": {"B3": "LIXO", "B5": "LIXO"},
        "N1": {"A4": 9.0, "C6": 3428086.0, "G6": 3.0, "D6": F(), "L6": F(), "M6": F(), "C7": "SDEMU3203II", "G7": 1.0, "D7": F(), "L7": F(), "M7": F()},
        "XXX": {"A1": F(), "B1": F(), "A2": F(), "B2": F()},
        "Mat_Base_2": {"A3": "TIPO", "B3": "CODIGO", "C3": "QTD", "D3": "CENTRO", "E3": "DESCRIÇÃO",
                       "A4": "M", "B4": F(), "C4": F(), "D4": 1600.0, "E4": "PARAFUSO ICP", "G4": F(), "N4": 3428086.0,
                       "A5": "M", "B5": F(), "C5": F(), "D5": 1600.0, "E5": "ZERADO", "G5": F(), "N5": 9999999.0,
                       "A6": "N", "B6": F(), "C6": F(), "D6": 1000.0, "E6": "INST ICP", "G6": F(), "N6": "SDEMU3203II"},
        "DESAT2": {"B2": "VELHO", "D2": "VELHO", "E2": 5.0},
        "TAB-DESAT": {"E1": "SDEMU1004RD", "F1": F(), "E2": 7930005.0, "F2": F()},
        "DESAT3": {"A1": "TIPO", "B1": "CÓDIGO", "C1": "QTD", "D1": "CENTRO", "E1": "DESCRIÇÃO DO MATERIAL",
                   "A2": "N", "B2": "SDEMU1004RD", "C2": F(), "D2": 1000.0, "E2": "RETIRAR POSTE ICP", "K2": F(),
                   "A3": "M", "B3": 7930005.0, "C3": F(), "D3": 1600.0, "E3": "SUCATA ICP", "K3": F(),
                   "A4": "M", "B4": 7777777.0, "C4": F(), "D4": 1600.0, "E4": "ZERADA", "K4": F()},
        "ODI": {"D3": F(), "C11": "M", "D11": 999.0, "E11": 9.0, "C30": "M"},
        "ODD": {"D3": F(), "C11": "M", "D11": 888.0},
        "10.": {"C3": "TIPO", "C50": "LIXO"},
    }, linhas_extras=20)


@pytest.fixture
def mapa_falso(monkeypatch):
    """O mapeamento (icp_mapa) tem testes próprios: aqui ele devolve o bloco N1 (A4 = 2, G6 = 1,5) e uma remoção de poste."""
    def odi(ents, com_parametros=True):
        return {"linhas": [], "sem_bloco": [{"ativo": "ATR_TEMP", "modo": "LM", "itens": {}}],
                "blocos": [{"aba": "N1", "titulo": "N1", "l": 4, "cabo": False, "celulas": [{"celula": "A4", "valor": 2.0}],
                            "ajustes": [{"celula": "G6", "valor": 1.5, "codigo": "3428086", "de": 3.0}], "avisos": ["G9 travado"], "avulsos": [],
                            "ativos": ["N1"], "gerados": {}}]}

    def odd(ents):
        return {"sem_item": [], "linhas": [{"tipo": "POSTE", "categoria": "POSTE_DT", "item": "PT_DT_9 A 14 METROS", "qtd": 1.0, "modo": "LM",
                                            "ativos": "11300D", "obs": "", "gerados": {}}]}
    monkeypatch.setattr("services.icp_preencher.mapear_odi", odi)
    monkeypatch.setattr("services.icp_preencher.mapear_odd", odd)
    monkeypatch.setattr("services.icp_macros._MODELO", MODELO)


ODI = [{"mdo": "MATERIAL", "codigo": "3428086", "desc": "PARAFUSO", "qtd": 4}, {"mdo": "MAO-DE-OBRA", "codigo": "SDEMU3203II", "desc": "INST", "qtd": 1},
       {"mdo": "MATERIAL", "codigo": "2402002", "desc": "CARTUCHO", "qtd": 3}]
ODD = [{"mdo": "MAO-DE-OBRA", "codigo": "SDEMU1004RD", "desc": "RETIRAR POSTE", "qtd": 1}, {"mdo": "MATERIAL", "codigo": "7930005", "desc": "SUCATA", "qtd": 1},
       {"mdo": "MATERIAL", "codigo": "7901004", "desc": "FERRO", "qtd": 0.6}]
CAB = {"nota": "123", "sap": "900", "bairro": "Boa Viagem", "municipio": "Recife", "projetista": "GABRIEL", "area": "urbano",
       "tipo_nota": "EXTENSÃO DE REDE MT (PDE)", "placa": "pl 12"}


def linhas(ed, aba, ini, fim, cols="CDEFG"):
    return [[ed.ler(aba, [f"{c}{l}"]).get(f"{c}{l}") for c in cols] for l in range(ini, fim + 1)]


def test_roteiro_das_macros(mapa_falso):
    r = preencher_icp(mini_icp(), [], ODI, ODD, CAB)
    ed = XlsbEditor(r["arquivo"])
    assert r["passos"][:2] == ["LIMPAR TUDO", "PESQUISA = BOA VIAGEM"]
    # LIMPAR TUDO + componentes: o A4 antigo (9) sai e entra o do orçamento
    assert ed.ler("N1", ["A4", "G6"]) == {"A4": 2.0, "G6": 1.5}
    # PESQUISA: contratos do local (GRUPO_ITEM) em B14 e serviços (Planilha3) na SERV; o que havia antes é apagado
    assert linhas(ed, "DASHBORD", 14, 16, "BCDE") == [[4600084574.0, "LP1", 10.0, "TELLUS"], [4600084574.0, "LP1", 20.0, "TELLUS"], [None] * 4]
    assert linhas(ed, "SERV", 2, 5, "BCDEFGH") == [["CONT", "EPS", "TIPO", "COD", "QUANT", "CENTRO", "DESC"],
                                                  [4600084574.0, "TELLUS", "N", "SDX2", 0.0, 1000.0, "SERV A"],
                                                  [4600084574.0, "TELLUS", "N", "SDX3", 0.0, 1000.0, "SERV B"], [None] * 7]
    assert r["resumo"]["contrato"] == "4600084574"
    # campos (a pesquisa apaga H13:L18 antes; depois entram os do orçamento)
    assert ed.ler("DASHBORD", ["C4", "H13", "H14", "H15", "H16"]) == {"C4": "BOA VIAGEM", "H13": "URBANO", "H14": "EXTENSÃO DE REDE MT (PDE)",
                                                                       "H15": "RECIFE", "H16": "PL 12"}
    assert ed.ler("ODI", ["D4", "G4", "D5", "G5", "D7", "D3"]) == {"D4": "123", "G4": "900", "D5": "Boa Viagem", "G5": "Recife", "D7": "GABRIEL", "D3": "=fórmula"}
    # GERAR LISTA: Mat_Base_2 calculada, na ordem da aba, sem a linha zerada → "10." (com o cabeçalho) e ENVIAR ODI → ODI
    assert linhas(ed, "10.", 3, 6) == [["TIPO", "CODIGO", "QTD", "CENTRO", "DESCRIÇÃO"], ["M", 3428086.0, 3.0, 1600.0, "PARAFUSO ICP"],
                                       ["N", "SDEMU3203II", 1.0, 1000.0, "INST ICP"], [None] * 5]
    assert ed.ler("10.", ["C50"]) == {"C50": None}
    assert linhas(ed, "ODI", 11, 14) == [["M", 3428086.0, 4.0, 1600.0, "PARAFUSO ICP"],      # a ICP deu 3: corrigido na linha para o orçamento
                                         ["N", "SDEMU3203II", 1.0, 1000.0, "INST ICP"],
                                         ["M", 2402002.0, 3.0, 1600.0, "CARTUCHO"],          # a ICP não gera: avulso no fim
                                         [None] * 5]
    assert ed.ler("ODI", ["C30"]) == {"C30": None}
    # DESAT2 + Gerar Material: DESAT3 calculada → ODD (cabeçalho na linha 10), avulso no fim
    assert linhas(ed, "DESAT2", 2, 2, "BCDEF") == [["POSTE", "POSTE_DT", "PT_DT_9 A 14 METROS", 1.0, "LM"]]
    assert linhas(ed, "ODD", 10, 14) == [["TIPO", "CÓDIGO", "QTD", "CENTRO", "DESCRIÇÃO DO MATERIAL"], ["N", "SDEMU1004RD", 1.0, 1000.0, "RETIRAR POSTE ICP"],
                                         ["M", 7930005.0, 1.0, 1600.0, "SUCATA ICP"], ["M", 7901004.0, 0.6, 1600.0, "FERRO"], [None] * 5]
    assert {k: v for k, v in r["resumo"]["odi"].items() if k != "lista_avulsos"} == {"gerados": 2, "ajustados": 1, "removidos": 0, "avulsos": 1}
    assert any("7930005" in a and "corrigida" in a for a in r["avisos"])                       # a ICP gera a mais: corrigido e avisado
    assert any("G9 travado" in a for a in r["avisos"]) and any("ATR_TEMP" in a for a in r["avisos"])


def test_sem_local_as_macros_de_lista_nao_rodam(mapa_falso):
    r = preencher_icp(mini_icp(), [], ODI, ODD, {"bairro": "Inexistente", "municipio": "Nenhum"})
    ed = XlsbEditor(r["arquivo"])
    assert any("MUNICÍPIO_UTD" in a for a in r["avisos"]) and any("área" in a for a in r["avisos"]) and any("tipo da nota" in a for a in r["avisos"])
    assert "GERAR LISTA" not in " ".join(r["passos"])
    assert linhas(ed, "ODI", 11, 13)[:3] == [["M", 3428086.0, 4.0, 1600.0, "PARAFUSO"], ["N", "SDEMU3203II", 1.0, 1000.0, "INST"],
                                             ["M", 2402002.0, 3.0, 1600.0, "CARTUCHO"]]                 # tudo avulso


def test_campos_vem_do_titulo_da_obra(mapa_falso):
    cab = {"titulo": "OLBV -I CJA AL-01 U PL 5 RECIFE", "bairro": "Boa Viagem", "municipio": "Recife", "area": "RURAL"}     # o título manda
    r = preencher_icp(mini_icp(), [], [], [], cab)
    ed = XlsbEditor(r["arquivo"])
    assert ed.ler("DASHBORD", ["H13", "H14", "H15", "H16", "H17", "H18"]) == {
        "H13": "URBANO", "H14": "PLANO DE OBRAS", "H15": "RECIFE", "H16": "PL 5", "H17": "INSTALAÇÃO DE CONJUNTO MED ALIMENTADOR", "H18": "AL-01"}
    assert not any("área" in a or "tipo da nota" in a for a in r["avisos"])
    assert r["resumo"]["do_titulo"]["alimentador"] == "AL-01"


def test_ler_titulo():
    from services.icp_titulo import ler_titulo
    assert ler_titulo("OLBV -EXT MT  U PL 1234 RECIFE") == {"tipo_nota": "EXTENSÃO DE REDE MT (PDE)", "area": "URBANO", "municipio": "RECIFE", "placa": "PL 1234"}
    assert ler_titulo("OOCR -MEL RD  R  CARUARU") == {"tipo_nota": "PLANO DE OBRAS", "plano": "MELHORAMENTO DE REDE", "area": "RURAL", "municipio": "CARUARU"}
    assert ler_titulo("OLBV -ALT CAR MT/BT  U BARRA 02 Jaboatão dos Guararapes")["placa"] == "BARRA 02"
    assert ler_titulo("OLBV -EXT RD SUBTR  U  RECIFE")["tipo_nota"] == "PROJETO DE REDE SUBTERRÂNEA EXTEN"     # a sigla também é de plano: vale a do tipo
    assert ler_titulo("Rede da rua X") == {} and ler_titulo("") == {}


def test_local_pelo_municipio(mapa_falso):
    ed = XlsbEditor(preencher_icp(mini_icp(), [], [], [], {"bairro": "Centro", "municipio": "Caruaru"})["arquivo"])
    assert ed.ler("DASHBORD", ["C4", "B14"]) == {"C4": "CENTRO", "B14": None}                   # Caruaru: contrato sem itens na GRUPO_ITEM


def test_arquivo_que_nao_e_icp():
    with pytest.raises(ErroICP):
        preencher_icp(b"nao e zip", [], [], [], {})
    with pytest.raises(ErroICP, match="DASHBORD"):
        preencher_icp(montar_xlsb({"X": {}}), [], [], [], {})


def test_ajuste_manual_deixa_a_lista_igual_ao_orcamento():
    from services.icp_preencher import _ajustar
    orc = {"2202040": {"tipo": "M", "qtd": 32.05, "desc": ""}, "SDETU5011SI": {"tipo": "N", "qtd": 1, "desc": "D"}, "3428086": {"tipo": "M", "qtd": 2, "desc": "P"}}
    icp = [["M", 400057.0, 3.0, 1600.0, "PARA-RAIOS"], ["M", 2202040.0, 32.0486, 1600.0, "CABO"], ["M", 3428086.0, 5.0, 1600.0, "PAR"], ["M", 3428086.0, 1.0, 1600.0, "PAR"]]
    final, av, avisos, cont = _ajustar(orc, icp, "ODI")
    assert final == [("M", 2202040.0, 32.05, 1600.0, "CABO"), ("M", 3428086.0, 2.0, 1600.0, "PAR"), ("N", "SDETU5011SI", 1, 1000, "D")]
    assert cont == {"ajustados": 2, "removidos": 2} and av == [("N", "SDETU5011SI", 1, 1000, "D")]
    assert len(avisos) == 3 and "400057" in avisos[0] and "apagada" in avisos[0]               # o arredondamento do cabo não gera aviso


def test_altura_do_poste_ambigua():
    assert [icp_mapa.altura_do_poste(n) for n in ("11300D", "12600D", "111000R", "75150F", "101500D")] == [11, 12, 11, 7.5, 10]


@pytest.mark.parametrize("versao,fim_desat3", [("1.62", 97), ("1.63", 106)])
def test_modelo_da_icp(versao, fim_desat3):
    """O modelo extraído de cada ICP real cobre o que as macros usam e todas as fórmulas são entendidas pelo calculador (TASK-339: uma por versão)."""
    from services.icp_formula import NaoSuportado, analisar
    from services.icp_macros import carregar_modelo
    import services.icp_macros as im
    im._MODELO = None
    m = carregar_modelo(versao)
    assert m["versao"] == "ICP V" + versao
    assert m["filtros"] == {"Mat_Base_2": {"cabecalho": 3, "fim": 2069}, "DESAT3": {"cabecalho": 1, "fim": fim_desat3}}
    assert len(m["limpar_tudo"]) == 175 and ["DESAT2", "B2:F100"] in m["limpar_tudo"] and m["limpar_tudo"][-1] == ["10.", "C:G"]
    ruins = []
    for aba, fs in m["formulas"].items():
        for ref, f in fs.items():
            try:
                analisar(f, aba)
            except NaoSuportado:
                ruins.append(f"{aba}!{ref}")
    assert ruins == []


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
    t = client.get("/api/orcamento/icp-titulo", headers=h, params={"titulo": "OLBV -EXT MT  U PL 1234 RECIFE"}).json()
    assert "PLANO DE OBRAS" in t["tipos_nota"] and t["lido"]["area"] == "URBANO" and "municipios" not in t
    dados = {"odi": ODI, "odd": ODD, "cabecalho": {"nota": "1"}, "pedido": {"cabos": [], "outros": [], "obra": {"municipio": "RECIFE", "bairro": "BOA VIAGEM"}}}
    r = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    assert r.status_code == 200 and r.headers["content-type"].startswith("application/zip")      # TASK-281: ICP + relatório detalhado num .zip
    info = json.loads(base64.b64decode(r.headers["X-ICP-Avisos"]))
    assert info["resumo"]["odi"] == {"gerados": 2, "ajustados": 1, "removidos": 0, "avulsos": 1} and info["passos"][0] == "LIMPAR TUDO"
    import io, zipfile
    from openpyxl import load_workbook
    z = zipfile.ZipFile(io.BytesIO(r.content))
    nomes = sorted(z.namelist())
    assert nomes == ["ORCAMENTO_ICP.xlsb", "ORCAMENTO_ORCAMENTO.xlsx"]
    assert XlsbEditor(z.read("ORCAMENTO_ICP.xlsb")).ler("DASHBORD", ["C4"]) == {"C4": "BOA VIAGEM"}   # local vem da obra quando o cabeçalho não tem
    wb = load_workbook(io.BytesIO(z.read("ORCAMENTO_ORCAMENTO.xlsx")))
    assert "Mudanças ICP" in wb.sheetnames and "Relatório ODI" in wb.sheetnames
    ws = wb["Mudanças ICP"]
    linhas = [[c.value for c in r] for r in ws.iter_rows()]
    assert ["TIPO", "CÓDIGO", "QTD", "CENTRO", "DESCRIÇÃO DO MATERIAL", "VALOR GERADO PELA ICP", "VALOR ALTERADO", "POR QUÊ"] in linhas
    assert any(l[7] == "A obra usa este material, mas nenhuma estrutura da ICP o gera." for l in linhas)   # o avulso da ODI aparece, com o POR QUÊ (TASK-285)
    sem_pedido = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps({"odi": ODI})})
    assert sem_pedido.status_code == 400 and "Montar Orçamento" in sem_pedido.json()["detail"]
    xlsx = client.post("/api/orcamento/exportar-icp", headers=h, files={"file": ("ICP.xlsx", b"x")}, data={"dados": json.dumps(dados)})
    assert xlsx.status_code == 400


def test_rota_icp_envia_arquivos_separados_com_nomes_da_nota(client):
    import io
    from email import policy
    from email.parser import BytesParser
    from openpyxl import load_workbook

    h = {"Authorization": f"Bearer {create_jwt_token('u', 'u@x.com', 'operador')}"}
    dados = {"odi": ODI, "odd": ODD, "projeto": "081", "cabecalho": {"nota": "NOTA 9101568525"},
             "pedido": {"cabos": [], "outros": []}}
    r = client.post("/api/orcamento/exportar-icp?formato=arquivos", headers=h,
                    files={"file": ("ICP.xlsb", mini_icp())}, data={"dados": json.dumps(dados)})
    assert r.status_code == 200
    tipo = r.headers["content-type"]
    assert tipo.startswith("multipart/form-data; boundary=")
    partes = list(BytesParser(policy=policy.default).parsebytes(
        f"Content-Type: {tipo}\r\n\r\n".encode() + r.content).iter_parts())
    assert [parte.get_param("name", header="Content-Disposition") for parte in partes] == ["icp", "relatorio"]
    assert [parte.get_filename() for parte in partes] == [
        "NOTA_9101568525_ICP.xlsb", "NOTA_9101568525_RELATORIO_ORÇAMENTO.xlsx",
    ]
    assert XlsbEditor(partes[0].get_payload(decode=True)).ler("DASHBORD", ["C4"]) is not None
    wb = load_workbook(io.BytesIO(partes[1].get_payload(decode=True)))
    assert "Mudanças ICP" in wb.sheetnames
    assert "X-ICP-Avisos" in r.headers
