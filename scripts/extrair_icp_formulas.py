"""scripts/extrair_icp_formulas.py — Gera data/icp/icp_v162_formulas.json a partir da planilha ICP (TASK-267).

Uso (precisa do LibreOffice com o Python UNO e, para a lista do LIMPAR TUDO, do oletools):
    python scripts/extrair_icp_formulas.py "C:/caminho/ICP_-V1.62.xlsb"

Guarda o que o OrçaCore precisa para reproduzir as macros da ICP sem o Excel (services/icp_macros.py):
- as fórmulas (texto) de tudo que a "Gerar lista" (Mat_Base_2) e a "Gerar Material"/ODD (DESAT3) copiam, e da DASHBORD (UTD, região, EPS, contrato,
  título), fechadas pelas referências — as abas de estrutura (L, M, D, G…), a XXX, a TAB-DESAT etc.;
- a última linha usada de cada aba (colunas inteiras como A:A);
- as faixas do filtro (AutoFilter) da Mat_Base_2 e da DESAT3;
- as abas/faixas que a macro do botão LIMPAR TUDO (Limp_Tudo3) apaga, lidas do VBA.
Os VALORES das células sem fórmula não entram: são lidos do arquivo que o usuário envia.
"""
import json
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from scripts.extrair_icp import _abrir                                      # noqa: E402
from services.icp_formula import NaoSuportado, analisar, col_letras, referencias  # noqa: E402

PASTA = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "icp")
VERSAO = "1.62"                                                             # TASK-339: 2º argumento = versão da ICP (ex.: 1.63)


def _saida(versao):
    return os.path.join(PASTA, f"icp_v{versao.replace('.', '')}_formulas.json")


SAIDA = _saida(VERSAO)
RAIZES = [("XXX", "A1:B6000"), ("Mat_Base_2", "A1:E2700"), ("DESAT3", "A1:E200"),
          ("DASHBORD", "E4"), ("DASHBORD", "H4"), ("DASHBORD", "B7:H7"), ("DASHBORD", "B10:D10"), ("DASHBORD", "L7"), ("DASHBORD", "M4")]
CORRECOES = {"TAB-DESAT": ("#NAME?", "$M$1:$P$400")}                        # nome definido que o LibreOffice não importa do .xlsb (ver icp_orcar)


def _formulas_da_aba(aba):
    from com.sun.star.sheet.CellFlags import FORMULA
    saida = {}
    rangos = aba.queryContentCells(FORMULA)
    for end in rangos.getRangeAddresses():
        bloco = aba.getCellRangeByPosition(end.StartColumn, end.StartRow, end.EndColumn, end.EndRow).getFormulaArray()
        for i, linha in enumerate(bloco):
            for j, f in enumerate(linha):
                if str(f).startswith("=") or str(f).startswith("{"):
                    saida[(end.StartRow + i, end.StartColumn + j)] = str(f)
    return saida


def _ultima(aba):
    cur = aba.createCursor()
    cur.gotoEndOfUsedArea(False)
    return cur.getRangeAddress().EndRow


def _limpar_tudo(caminho):
    """[(aba, faixa)] apagadas pela Limp_Tudo3 (Sheets("X").Select → Range("A:A").Select → Selection.ClearContents) + a Limp_Relat_Import no fim."""
    vba = subprocess.run(["olevba", "--decode", "-c", caminho], capture_output=True, text=True, errors="replace").stdout
    m = re.search(r"Sub Limp_Tudo3\(\)(.*?)End Sub", vba, re.S)
    if not m:
        raise SystemExit("não achei a Sub Limp_Tudo3 no VBA")
    aba = sel = None
    saida = []
    for l in m.group(1).splitlines():
        l = l.strip()
        if l.startswith("'"):
            continue
        if (x := re.match(r'Sheets\("([^"]+)"\)\.Select', l)):
            aba = x.group(1)
        elif (x := re.match(r'(?:ActiveSheet\.)?Range\("([^"]+)"\)\.Select', l)):
            sel = x.group(1)
        elif l == "Selection.ClearContents":
            saida.append([aba, sel])
        elif (x := re.match(r'(?:ActiveSheet\.)?Range\("([^"]+)"\)\.ClearContents', l)):
            saida.append([aba, x.group(1)])
    if "Call Limp_Relat_Import" in m.group(1):
        saida.append([aba, "C:G"])                                          # Limp_Relat_Import: Columns("C:G") da aba ativa no fim (a "10.")
    return saida


def main():
    global VERSAO, SAIDA
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    if len(sys.argv) > 2:                                                     # TASK-339: python scripts/... ICP.xlsb 1.63
        VERSAO, SAIDA = sys.argv[2], _saida(sys.argv[2])
    caminho = sys.argv[1]
    proc, doc = _abrir(caminho)
    try:
        abas = doc.Sheets
        cache, ultimas = {}, {}

        def formulas(nome):
            if nome not in cache:
                if not abas.hasByName(nome):
                    cache[nome] = {}
                    return cache[nome]
                sh = abas.getByName(nome)
                cache[nome] = _formulas_da_aba(sh)
                ultimas[nome] = _ultima(sh)
                if nome in CORRECOES:
                    a, b = CORRECOES[nome]
                    cache[nome] = {k: v.replace(a, b) for k, v in cache[nome].items()}
            return cache[nome]

        modelo, pend, vistos, faixas_vistas = {}, [], set(), set()

        def incluir_faixa(nome, r1, c1, r2, c2):
            fs = formulas(nome)
            if r2 is None:
                r2 = ultimas.get(nome, 0)
            for (r, c) in fs:
                if r1 <= r <= r2 and c1 <= c <= c2:
                    pend.append((nome, r, c))

        for nome, faixa in RAIZES:
            formulas(nome)
            m = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", faixa)
            c1, r1 = m.group(1), int(m.group(2)) - 1
            c2, r2 = (m.group(3), int(m.group(4)) - 1) if m.group(3) else (c1, r1)
            from services.icp_formula import col_num
            incluir_faixa(nome, r1, col_num(c1), r2, col_num(c2))
        nao = []
        while pend:
            k = pend.pop()
            if k in vistos:
                continue
            vistos.add(k)
            nome, r, c = k
            f = formulas(nome).get((r, c))
            if f is None:
                continue
            modelo.setdefault(nome, {})[f"{col_letras(c)}{r + 1}"] = f
            try:
                refs = referencias(analisar(f, nome))
            except NaoSuportado as e:
                nao.append(f"{nome}!{col_letras(c)}{r + 1}: {e}")
                continue
            for tipo, ref in refs:
                if tipo == "cel":
                    formulas(ref[0])
                    pend.append(ref)
                else:
                    a, r1, c1, r2, c2 = ref
                    chave = (a, r1, c1, r2, c2)
                    if chave in faixas_vistas:
                        continue
                    faixas_vistas.add(chave)
                    formulas(a)
                    incluir_faixa(a, min(r1, r2 if r2 is not None else r1), min(c1, c2), None if r2 is None else max(r1, r2), max(c1, c2))
        for nome in list(cache):
            formulas(nome)
    finally:
        doc.close(True)
        proc.terminate()

    from services.icp_xlsb import XlsbEditor, _ler_registros
    import struct
    ed = XlsbEditor(open(caminho, "rb").read())
    filtros = {}
    for nome in ("Mat_Base_2", "DESAT3"):
        for t, _b, p in _ler_registros(ed._dados(ed.abas[nome])):
            if t == 161:                                                     # BrtBeginAFilter: linhas e colunas (0-based) do filtro
                r1, r2, c1, c2 = struct.unpack_from("<IIII", p, 0)
                filtros[nome] = {"cabecalho": r1 + 1, "fim": r2 + 1}
    dados = {"versao": "ICP V" + VERSAO, "formulas": modelo, "ultimas": {k: v for k, v in ultimas.items() if k in modelo or k in cache},
             "filtros": filtros, "limpar_tudo": _limpar_tudo(caminho), "nao_suportadas": nao}
    with open(SAIDA, "w", encoding="utf-8") as arq:
        json.dump(dados, arq, ensure_ascii=False, separators=(",", ":"))
    print(f"{sum(len(v) for v in modelo.values())} fórmulas em {len(modelo)} abas; não suportadas: {len(nao)}; filtros: {filtros} → {SAIDA}")
    for x in nao[:20]:
        print("  ", x)


if __name__ == "__main__":
    main()
