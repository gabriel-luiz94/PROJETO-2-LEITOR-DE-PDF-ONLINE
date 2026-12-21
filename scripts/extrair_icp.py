"""scripts/extrair_icp.py — Gera data/icp/icp_v162.json a partir da planilha ICP (TASK-256).

Uso (precisa do LibreOffice com o Python UNO):  python scripts/extrair_icp.py "C:/caminho/ICP_-V1.62.xlsb"

Lê da ICP, sem gravar nada nela:
- os blocos das abas de estrutura, poste, cabo etc.: título (coluna B, a quantidade vai na coluna A da mesma linha) e os itens (MDO, código,
  fator da coluna G, se a célula G está travada pela proteção da aba e como a coluna D usa A e G);
- as listas da DESAT1 (tipo → categoria → item) e os códigos de cada item na TAB-DESAT (o que a DESAT2 gera de ODD).
"""
import json
import os
import re
import subprocess
import sys
import time
import uuid

PASTA = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "icp")
VERSAO = "1.62"                                                             # TASK-339: 2º argumento = versão da ICP (ex.: 1.63)


def _saida(versao):
    return os.path.join(PASTA, f"icp_v{versao.replace('.', '')}.json")


SAIDA = _saida(VERSAO)
ABAS_IGNORADAS = {"OBSOLETOS"}


def _abrir(caminho):
    import uno
    from com.sun.star.beans import PropertyValue

    def prop(n, v):
        p = PropertyValue()
        p.Name, p.Value = n, v
        return p

    pipe = "icp" + uuid.uuid4().hex[:8]
    proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--nologo", "--norestore", "--nodefault", f"--accept=pipe,name={pipe};urp;"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    ctx = None
    for _ in range(90):
        try:
            lc = uno.getComponentContext()
            res = lc.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", lc)
            ctx = res.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            break
        except Exception:  # noqa: BLE001
            time.sleep(1)
    desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(caminho)), "_blank", 0, (prop("Hidden", True), prop("MacroExecutionMode", 0)))
    return proc, doc


def _codigo(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def _tipo_d(formula):
    """Como a coluna D calcula a quantidade: GxA (fator × quantidade do bloco), G (só o fator), A (só a quantidade) ou X (outra conta)."""
    if re.search(r"G\d+\s*\*\s*\$?A|\$?A\$?\d+\s*\*\s*G", formula):
        return "GxA"
    if re.search(r"(?<![A-Z])G\d+", formula):
        return "G"
    return "A" if re.search(r"\$?A\$?\d+", formula) else "X"


def _blocos(doc):
    saida = []
    for nome in doc.Sheets.getElementNames():
        if nome in ABAS_IGNORADAS:
            continue
        aba = doc.Sheets.getByName(nome)
        protegida = aba.isProtected()
        faixa = aba.getCellRangeByName("A1:N700")
        d, f = faixa.getDataArray(), faixa.getFormulaArray()
        n, i = len(d), 0
        while i < n - 1:
            titulo = str(d[i][1]).strip()
            if titulo and str(d[i + 1][1]).strip().upper() == "MATERIAL" and str(d[i + 1][2]).strip().upper().startswith("C"):
                itens, j = [], i + 2
                while j < n:
                    cod = _codigo(d[j][2])
                    if not cod or not (cod[:1].isdigit() or cod[:2].upper() == "SD"):
                        break
                    fd, fg, gv = str(f[j][3]), str(f[j][6]), d[j][6]
                    g = "F" if fg.startswith("=") else (float(gv) if isinstance(gv, float) else None)
                    refs = sorted({int(x) for x in re.findall(r"\$?A\$?(\d+)", fd)})
                    mdo = str(d[j][1]).strip().upper()[:1]
                    item = {"l": j + 1, "mdo": mdo if mdo in ("M", "N") else "", "cod": cod, "g": g, "d": _tipo_d(fd), "a": refs[0] if refs else None}
                    if protegida and aba.getCellByPosition(6, j).CellProtection.IsLocked:
                        item["trava"] = True                                # a aba é protegida e o fator (G) não pode ser mudado pelo usuário
                    itens.append(item)
                    j += 1
                if itens:
                    saida.append({"aba": nome, "l": i + 1, "titulo": titulo, "itens": itens})
                i = j
                continue
            i += 1
    return saida


def _desat(doc):
    d1 = doc.Sheets.getByName("DESAT1").getCellRangeByName("A1:AB60").getDataArray()
    coluna = lambda j: [str(d1[i][j]).strip() for i in range(len(d1)) if str(d1[i][j]).strip()]
    tipos = coluna(0)                                                       # A: a lista dos tipos (POSTE, ESTRUTURA, ...); B repete a A
    listas = {}
    for j in range(2, len(d1[0])):                                          # demais colunas: cabeçalho = tipo ou categoria, abaixo os itens
        valores = coluna(j)
        if valores:
            listas.setdefault(valores[0], valores[1:])
    categoria_de, tipo_de = {}, {}
    for tipo in tipos:
        for cat in listas.get(tipo, []):
            tipo_de[cat] = tipo
            for item in listas.get(cat, []):
                categoria_de[item] = cat
    t = doc.Sheets.getByName("TAB-DESAT").getCellRangeByName("A1:P600").getDataArray()
    itens, atual = [], None
    for linha in t[1:]:
        nome = str(linha[0]).strip()
        if nome:
            atual = {"item": nome, "categoria": categoria_de.get(nome, ""), "tipo": tipo_de.get(categoria_de.get(nome, ""), ""), "itens": []}
            itens.append(atual)
        cod = _codigo(linha[4])
        if atual is not None and cod and (cod[:1].isdigit() or cod[:2].upper() == "SD"):
            try:
                fator = float(linha[2])
            except (TypeError, ValueError):
                fator = 0.0
            atual["itens"].append({"mdo": str(linha[3]).strip().upper()[:1], "cod": cod, "f": fator})
    return [x for x in itens if x["categoria"] and x["itens"]]


def main():
    global VERSAO, SAIDA
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    if len(sys.argv) > 2:                                                     # TASK-339: python scripts/... ICP.xlsb 1.63
        VERSAO, SAIDA = sys.argv[2], _saida(sys.argv[2])
    proc, doc = _abrir(sys.argv[1])
    try:
        dados = {"versao": "ICP V" + VERSAO, "blocos": _blocos(doc), "desat": _desat(doc)}
    finally:
        doc.close(True)
        proc.terminate()
    os.makedirs(os.path.dirname(SAIDA), exist_ok=True)
    with open(SAIDA, "w", encoding="utf-8") as arq:
        json.dump(dados, arq, ensure_ascii=False, separators=(",", ":"))
    print(f"{len(dados['blocos'])} blocos, {len(dados['desat'])} itens de desativação → {SAIDA}")


if __name__ == "__main__":
    main()
