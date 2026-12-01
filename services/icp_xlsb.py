"""services/icp_xlsb.py — Escreve valores em células de um .xlsb sem converter o arquivo (TASK-266).

A planilha ICP tem macros (VBA), botões, Power Pivot, tabela dinâmica e abas protegidas. Abrir e salvar por outro programa estraga parte disso.
Aqui o arquivo é tratado como o pacote ZIP que ele é: só os registros das células alteradas mudam, dentro da aba (formato BIFF12, [MS-XLSB]).
Todo o resto (vbaProject.bin, desenhos, modelo de dados, estilos) é copiado byte a byte.

O que muda além das células:
- o índice binário (binaryIndexN.bin) das abas editadas sai do pacote, porque guarda posições que deixam de valer (o Excel não precisa dele);
- a flag "recalcular tudo ao abrir" (fFullCalcOnLoad do BrtCalcProp) é ligada: os valores guardados das fórmulas estão desatualizados até o Excel recalcular.

Só aceita escrever em célula sem fórmula; célula com fórmula é recusada (ValueError) para não quebrar fórmulas compartilhadas e a cadeia de cálculo.
"""
import io
import re
import struct
import zipfile

# Registros [MS-XLSB] usados
BRT_ROW_HDR = 0
CELULAS = {1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 62}       # BrtCellBlank, Rk, Error, Bool, Real, St, Isst, Fmla(String/Num/Bool/Error), RString
FORMULAS = {8, 9, 10, 11}
BRT_CELL_BLANK, BRT_CELL_REAL, BRT_CELL_ST = 1, 5, 6
BRT_BEGIN_SHEET_DATA, BRT_END_SHEET_DATA = 145, 146
BRT_BUNDLE_SH = 156
BRT_CALC_PROP = 157
BRT_CELL_ISST, BRT_SST_ITEM, BRT_BEGIN_SST, BRT_END_SST = 7, 19, 159, 160


class _Isst(int):
    """Índice de um texto na tabela de textos compartilhados (sharedStrings.bin) — é como o Excel grava texto em célula."""

_REL_INDICE = "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex"


def _ler_registros(d, ate_linha=None):
    """[(tipo, bytes do registro inteiro, payload)] na ordem do arquivo.
    Com `ate_linha` (0-based) para na primeira linha (BrtRowHdr) depois dela — que entra na lista — e o resto não é lido: as abas da ICP têm
    ~1 milhão de linhas formatadas e só as primeiras centenas interessam. O resto começa em `_ler_registros.resto` (offset)."""
    saida, i, n = [], 0, len(d)
    while i < n:
        ini = i
        t = d[i] & 0x7F
        if d[i] & 0x80:
            t |= (d[i + 1] & 0x7F) << 7
            i += 2
        else:
            i += 1
        tam, desl = 0, 0
        for _ in range(4):
            b = d[i]
            i += 1
            tam |= (b & 0x7F) << desl
            desl += 7
            if not b & 0x80:
                break
        saida.append((t, d[ini:i + tam], d[i:i + tam]))
        i += tam
        if ate_linha is not None and t == BRT_ROW_HDR and struct.unpack_from("<I", d, i - tam)[0] > ate_linha:
            break
    _ler_registros.resto = i
    return saida


def _registro(tipo, payload):
    cab = bytearray()
    if tipo < 0x80:
        cab.append(tipo)
    else:
        cab += bytes(((tipo & 0x7F) | 0x80, (tipo >> 7) & 0x7F))
    n = len(payload)
    while True:
        b = n & 0x7F
        n >>= 7
        cab.append(b | (0x80 if n else 0))
        if not n:
            break
    return bytes(cab) + payload


def coluna_linha(ref):
    """"G12" → (coluna 0-based, linha 0-based)."""
    m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", str(ref).strip())
    if not m:
        raise ValueError(f"referência inválida: {ref}")
    col = 0
    for ch in m.group(1).upper():
        col = col * 26 + ord(ch) - 64
    return col - 1, int(m.group(2)) - 1


def _celula(tipo, col, estilo, valor):
    base = struct.pack("<I", col) + estilo
    if tipo == BRT_CELL_REAL:
        return _registro(tipo, base + struct.pack("<d", float(valor)))
    if tipo == BRT_CELL_ISST:
        return _registro(tipo, base + struct.pack("<I", int(valor)))
    if tipo == BRT_CELL_ST:
        s = str(valor)
        return _registro(tipo, base + struct.pack("<I", len(s)) + s.encode("utf-16le"))
    return _registro(BRT_CELL_BLANK, base)


def _tipo_do_valor(v):
    if v is None or v == "":
        return BRT_CELL_BLANK
    if isinstance(v, _Isst):
        return BRT_CELL_ISST
    if isinstance(v, bool):
        raise ValueError("valor lógico não suportado")
    if isinstance(v, (int, float)):
        return BRT_CELL_REAL
    return BRT_CELL_ST


def _cabecalho_linha(payload, col):
    """BrtRowHdr com a faixa de colunas (rgBrtColspan) cobrindo `col`."""
    fixo = payload[:13]
    n = struct.unpack_from("<I", payload, 13)[0]
    faixas = [list(struct.unpack_from("<II", payload, 17 + 8 * k)) for k in range(n)]
    resto = payload[17 + 8 * n:]
    bloco = col // 1024
    alvo = next((f for f in faixas if f[0] // 1024 == bloco), None)
    if alvo is None:
        faixas.append([col, col])
        faixas.sort()
    else:
        alvo[0], alvo[1] = min(alvo[0], col), max(alvo[1], col)
    return fixo + struct.pack("<I", len(faixas)) + b"".join(struct.pack("<II", a, b) for a, b in faixas) + resto


def _nova_linha(linha, modelo, cols):
    """BrtRowHdr de uma linha que não existe na aba (altura e flags copiadas da linha anterior)."""
    base = bytearray(modelo[:13]) if modelo else bytearray(struct.pack("<IIH", 0, 0, 300) + b"\x00\x00\x00")
    struct.pack_into("<I", base, 0, linha)
    struct.pack_into("<I", base, 4, 0)
    base[10], base[11], base[12] = 0, base[11] & 0x20, 0               # só a altura: sem formato próprio, oculta, nível de tópico (TASK-268)
    p = bytes(base) + struct.pack("<I", 0)
    for c in cols:
        p = _cabecalho_linha(p, c)
    return _registro(BRT_ROW_HDR, p)


def _editar_aba(dados, edicoes):
    """Aplica {(linha, col): valor} no stream da aba. Devolve o stream novo."""
    regs = _ler_registros(dados, max(l for l, _c in edicoes) if edicoes else None)
    resto = dados[_ler_registros.resto:]
    por_linha = {}
    for (l, c), v in edicoes.items():
        por_linha.setdefault(l, {})[c] = v
    pendentes = sorted(por_linha)
    saida = bytearray()
    dentro, linha_atual, modelo = False, None, None
    restantes = {}                                                    # edições da linha atual ainda não gravadas {col: valor}
    colunas = []                                                      # BrtColInfo: (primeira, última, estilo)

    def estilo_novo(col, linha_hdr):
        """TASK-268: célula que não existia herda o formato como o Excel faz — o da linha (se ela tem formato próprio) ou o da coluna.
        Com o estilo 0 (Normal, BLOQUEADO) a célula travava a macro que apaga a faixa com a aba protegida (SERV na PESQUISA)."""
        if linha_hdr is not None and len(linha_hdr) > 11 and linha_hdr[11] & 0x40:          # fGhostDirty: a linha tem formato
            return struct.pack("<I", struct.unpack_from("<I", linha_hdr, 4)[0] & 0xFFFFFF)
        for a, b, ixfe in colunas:
            if a <= col <= b:
                return struct.pack("<I", ixfe & 0xFFFFFF)
        return b"\x00\x00\x00\x00"

    def fechar_linha():
        for c in sorted(restantes):
            saida.extend(_celula(_tipo_do_valor(restantes[c]), c, estilo_novo(c, modelo), restantes[c]))
        restantes.clear()

    def criar_linhas_ate(limite):
        while pendentes and (limite is None or pendentes[0] < limite):
            l = pendentes.pop(0)
            cels = por_linha[l]
            saida.extend(_nova_linha(l, modelo, cels))
            for c in sorted(cels):
                saida.extend(_celula(_tipo_do_valor(cels[c]), c, estilo_novo(c, None), cels[c]))

    for tipo, bruto, p in regs:
        if tipo == BRT_BEGIN_SHEET_DATA:
            dentro = True
            saida.extend(bruto)
            continue
        if not dentro:
            if tipo == 60:                                             # BrtColInfo (antes da área de dados): colFirst, colLast, largura, estilo
                a, b, _w, ixfe = struct.unpack_from("<IIII", p, 0)
                colunas.append((a, b, ixfe))
            saida.extend(bruto)
            continue
        if tipo == BRT_ROW_HDR:
            fechar_linha()
            rw = struct.unpack_from("<I", p, 0)[0]
            criar_linhas_ate(rw)
            linha_atual, modelo = rw, p
            if pendentes and pendentes[0] == rw:
                pendentes.pop(0)
                restantes.update(por_linha[rw])
                for c in por_linha[rw]:
                    p = _cabecalho_linha(p, c)
                saida.extend(_registro(BRT_ROW_HDR, p))
            else:
                saida.extend(bruto)
            continue
        if tipo == BRT_END_SHEET_DATA:
            fechar_linha()
            criar_linhas_ate(None)
            dentro = False
            saida.extend(bruto)
            continue
        if tipo in CELULAS and restantes:
            col = struct.unpack_from("<I", p, 0)[0]
            for c in sorted(x for x in restantes if x < col):            # edições antes desta célula
                saida.extend(_celula(_tipo_do_valor(restantes[c]), c, estilo_novo(c, modelo), restantes.pop(c)))
            if col in restantes:
                if tipo in FORMULAS:
                    raise ValueError(f"a célula {_ref(col, linha_atual)} tem fórmula e não pode ser escrita")
                v = restantes.pop(col)
                saida.extend(_celula(_tipo_do_valor(v), col, p[4:8], v))     # mantém o estilo da célula
                continue
        saida.extend(bruto)
    if dentro and resto:                                              # parou numa linha depois das editadas: o que falta é copiado como está
        return bytes(saida) + resto
    if pendentes or restantes:
        raise ValueError("a aba não tem área de dados (BrtBeginSheetData)")
    return bytes(saida) + resto


def _ref(col, linha):
    s, n = "", col + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return f"{s}{(linha or 0) + 1}"


def ler_celulas(dados_aba, refs, textos=()):
    """Valores de células (número, texto inline/compartilhado como índice, None) — para conferência nos testes."""
    alvo = {coluna_linha(r)[::-1]: r for r in refs}
    saida, linha = {}, None
    for tipo, _b, p in _ler_registros(dados_aba, max((l for l, _c in alvo), default=0)):
        if tipo == BRT_ROW_HDR:
            linha = struct.unpack_from("<I", p, 0)[0]
        elif tipo in CELULAS:
            col = struct.unpack_from("<I", p, 0)[0]
            ref = alvo.get((linha, col))
            if ref is None:
                continue
            if tipo == BRT_CELL_REAL:
                saida[ref] = struct.unpack_from("<d", p, 8)[0]
            elif tipo == BRT_CELL_ST:
                n = struct.unpack_from("<I", p, 8)[0]
                saida[ref] = p[12:12 + 2 * n].decode("utf-16le")
            elif tipo == BRT_CELL_ISST:
                i = struct.unpack_from("<I", p, 8)[0]
                saida[ref] = textos[i] if i < len(textos) else f"<texto {i}>"
            elif tipo in FORMULAS:
                saida[ref] = "=fórmula"
            elif tipo == BRT_CELL_BLANK:
                saida[ref] = None
            else:
                saida[ref] = f"<registro {tipo}>"
    return saida


class XlsbEditor:
    """Abre o .xlsb (bytes), recebe escritas por aba/célula e devolve o arquivo novo em `salvar()`."""

    def __init__(self, conteudo: bytes):
        self._zip = zipfile.ZipFile(io.BytesIO(conteudo))
        self._infos = self._zip.infolist()
        self._edicoes = {}                                            # caminho da aba → {(linha, col): valor}
        self.abas = self._mapear_abas()

    def _mapear_abas(self):
        rels = self._zip.read("xl/_rels/workbook.bin.rels").decode("utf-8")
        alvo = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship[^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels)}
        alvo.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)})
        abas = {}
        for tipo, _b, p in _ler_registros(self._zip.read("xl/workbook.bin")):
            if tipo != BRT_BUNDLE_SH:
                continue
            n = struct.unpack_from("<I", p, 8)[0]
            rid = p[12:12 + 2 * n].decode("utf-16le")
            o = 12 + 2 * n
            m = struct.unpack_from("<I", p, o)[0]
            nome = p[o + 4:o + 4 + 2 * m].decode("utf-16le")
            caminho = alvo.get(rid, "")
            caminho = caminho.lstrip("/")
            abas[nome] = caminho if caminho.startswith("xl/") else "xl/" + caminho
        return abas

    def escrever(self, aba, ref, valor):
        if aba not in self.abas:
            raise ValueError(f"a planilha não tem a aba '{aba}'")
        col, linha = coluna_linha(ref)
        if isinstance(valor, str) and valor != "":
            valor = self._indice_texto(valor)
        self._edicoes.setdefault(self.abas[aba], {})[(linha, col)] = valor

    def _dados(self, caminho):
        cache = self.__dict__.setdefault("_cache", {})
        if caminho not in cache:
            cache[caminho] = self._zip.read(caminho)
        return cache[caminho]

    def ler(self, aba, refs):
        return ler_celulas(self._dados(self.abas[aba]), refs, self._textos() + self.__dict__.get("_novos_textos", []))

    def _indice_texto(self, s):
        """Índice do texto na tabela compartilhada; texto novo entra no fim dela (gravada em `salvar`)."""
        mapa = self.__dict__.get("_mapa_textos")
        if mapa is None:
            mapa = {}
            for i, t in enumerate(self._textos()):
                mapa.setdefault(t, i)
            self._mapa_textos, self._novos_textos = mapa, []
        if s not in mapa:
            mapa[s] = len(self._textos()) + len(self._novos_textos)
            self._novos_textos.append(s)
        return _Isst(mapa[s])

    def tem_formula(self, aba, ref):
        """A célula tem fórmula no arquivo original? (cache por aba)"""
        cache = self.__dict__.setdefault("_formulas", {})
        col, lin = coluna_linha(ref)
        ate, cels = cache.get(aba, (-1, None))
        if lin > ate:                                                  # lê até um pouco além (as escritas vêm em sequência): dobra a cada falta
            ate, cels, linha = max(lin * 2, ate * 2, 1000), set(), None
            for tipo, _b, p in _ler_registros(self._dados(self.abas[aba]), ate):
                if tipo == BRT_ROW_HDR:
                    linha = struct.unpack_from("<I", p, 0)[0]
                elif tipo in FORMULAS:
                    cels.add((linha, struct.unpack_from("<I", p, 0)[0]))
            cache[aba] = (ate, cels)
        return (lin, col) in cels

    def _textos(self):
        if getattr(self, "_sst", None) is None:
            self._sst = []
            if "xl/sharedStrings.bin" in self._zip.namelist():
                for tipo, _b, p in _ler_registros(self._zip.read("xl/sharedStrings.bin")):
                    if tipo == 19:                                     # BrtSSTItem: flags (1) + XLWideString
                        n = struct.unpack_from("<I", p, 1)[0]
                        self._sst.append(p[5:5 + 2 * n].decode("utf-16le", "replace"))
        return self._sst

    ERROS = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!", 0x2A: "#N/A"}

    def valores(self, aba, ate=None, colunas=None):
        """{(linha, col) 0-based: valor} das células da aba (até a linha `ate`, 0-based; só as `colunas` 0-based, se dadas).
        Número → float, texto → str, lógico → bool, erro → ("#erro", código); fórmula → o valor guardado. As edições feitas aqui não entram."""
        cache = self.__dict__.setdefault("_cache_valores", {})
        chave = (aba, ate, frozenset(colunas) if colunas is not None else None)
        if chave in cache:
            return dict(cache[chave])
        saida, linha = {}, None
        textos = self._textos()
        for tipo, _b, p in _ler_registros(self._dados(self.abas[aba]), ate):
            if tipo == BRT_ROW_HDR:
                linha = struct.unpack_from("<I", p, 0)[0]
                continue
            if tipo not in CELULAS or tipo == BRT_CELL_BLANK or linha is None or (ate is not None and linha > ate):
                continue
            col = struct.unpack_from("<I", p, 0)[0]
            if colunas is not None and col not in colunas:
                continue
            if tipo in (BRT_CELL_REAL, 9):
                v = struct.unpack_from("<d", p, 8)[0]
            elif tipo == 2:
                rk = struct.unpack_from("<I", p, 8)[0]
                v = (struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0] if not rk & 2 else float(rk >> 2)) / (100 if rk & 1 else 1)
            elif tipo == BRT_CELL_ISST:
                i = struct.unpack_from("<I", p, 8)[0]
                v = textos[i] if i < len(textos) else ""
            elif tipo in (BRT_CELL_ST, 8):                            # texto inline, fórmula com texto
                n = struct.unpack_from("<I", p, 8)[0]
                v = p[12:12 + 2 * n].decode("utf-16le", "replace")
            elif tipo == 62:                                           # texto formatado (BrtCellRString: flags + XLWideString)
                n = struct.unpack_from("<I", p, 9)[0]
                v = p[13:13 + 2 * n].decode("utf-16le", "replace")
            elif tipo in (4, 10):
                v = bool(p[8])
            elif tipo in (3, 11):
                v = ("#erro", self.ERROS.get(p[8], "#N/A"))
            else:
                continue
            saida[(linha, col)] = v
        cache[chave] = saida                                           # valores do arquivo original (as edições não entram): pode guardar
        return dict(saida)

    def coluna(self, aba, col, inicio=1, fim=100000):
        """Valores (texto ou número) da coluna `col` ("A") entre as linhas `inicio` e `fim` (1-based), na ordem; células com fórmula usam o valor guardado."""
        c0 = coluna_linha(f"{col}1")[0]
        saida, linha = [], None
        for tipo, _b, p in _ler_registros(self._dados(self.abas[aba]), fim - 1):
            if tipo == BRT_ROW_HDR:
                linha = struct.unpack_from("<I", p, 0)[0] + 1
                continue
            if tipo not in CELULAS or linha is None or not (inicio <= linha <= fim) or struct.unpack_from("<I", p, 0)[0] != c0:
                continue
            if tipo == 7:                                              # BrtCellIsst
                i = struct.unpack_from("<I", p, 8)[0]
                v = self._textos()[i] if i < len(self._textos()) else ""
            elif tipo in (BRT_CELL_ST, 8):                             # texto inline / fórmula com resultado texto
                n = struct.unpack_from("<I", p, 8)[0]
                v = p[12:12 + 2 * n].decode("utf-16le", "replace")
            elif tipo in (BRT_CELL_REAL, 9):
                v = struct.unpack_from("<d", p, 8)[0]
            elif tipo == 2:                                            # RK
                rk = struct.unpack_from("<I", p, 8)[0]
                v = (struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0] if not rk & 2 else float(rk >> 2)) / (100 if rk & 1 else 1)
            else:
                continue
            saida.append((linha, v))
        return saida

    def salvar(self) -> bytes:
        novos = {caminho: _editar_aba(self._dados(caminho), ed) for caminho, ed in self._edicoes.items() if ed}
        retirar, rels_novos = set(), {}
        for caminho in novos:                                          # índice binário das abas editadas: sai do pacote
            pasta, arq = caminho.rsplit("/", 1)
            rel = f"{pasta}/_rels/{arq}.rels"
            if rel not in self._zip.namelist():
                continue
            texto = self._zip.read(rel).decode("utf-8")
            for m in re.finditer(r"<Relationship\b[^>]*/>", texto):
                if _REL_INDICE in m.group(0):
                    alvo = re.search(r'Target="([^"]+)"', m.group(0)).group(1)
                    retirar.add(f"{pasta}/{alvo}")
                    texto = texto.replace(m.group(0), "")
            rels_novos[rel] = texto.encode("utf-8")
        tipos = self._zip.read("[Content_Types].xml").decode("utf-8")
        for r in retirar:
            tipos = re.sub(r'<Override PartName="/' + re.escape(r) + r'"[^>]*/>', "", tipos)
        saida = io.BytesIO()
        with zipfile.ZipFile(saida, "w") as z:
            for info in self._infos:
                nome = info.filename
                if nome in retirar:
                    continue
                if nome in novos:
                    dados = novos[nome]
                elif nome in rels_novos:
                    dados = rels_novos[nome]
                elif nome == "[Content_Types].xml":
                    dados = tipos.encode("utf-8")
                elif nome == "xl/workbook.bin" and novos:
                    dados = _calcular_ao_abrir(self._zip.read(nome))
                elif nome == "xl/sharedStrings.bin" and self.__dict__.get("_novos_textos"):
                    dados = _acrescentar_textos(self._zip.read(nome), self._novos_textos, sum(1 for ed in self._edicoes.values() for v in ed.values() if isinstance(v, _Isst)))
                else:
                    dados = self._zip.read(nome)
                novo = zipfile.ZipInfo(nome, date_time=info.date_time)
                novo.compress_type, novo.external_attr, novo.create_system = info.compress_type, info.external_attr, info.create_system
                z.writestr(novo, dados)
        return saida.getvalue()


def _calcular_ao_abrir(dados):
    saida = bytearray()
    for tipo, bruto, p in _ler_registros(dados):
        if tipo == BRT_CALC_PROP and len(p) >= 26:
            p = bytearray(p)
            p[24] |= 0x01                                              # fFullCalcOnLoad
            saida.extend(_registro(tipo, bytes(p)))
        else:
            saida.extend(bruto)
    return bytes(saida)


def _acrescentar_textos(dados, novos, usos):
    """sharedStrings.bin com os textos novos no fim (BrtSSTItem simples) e as contagens do BrtBeginSst atualizadas."""
    saida = bytearray()
    for tipo, bruto, p in _ler_registros(dados):
        if tipo == BRT_BEGIN_SST:
            total, unicos = struct.unpack_from("<II", p, 0)
            saida.extend(_registro(tipo, struct.pack("<II", total + usos, unicos + len(novos)) + p[8:]))
        elif tipo == BRT_END_SST:
            for t in novos:
                saida.extend(_registro(BRT_SST_ITEM, b"\x00" + struct.pack("<I", len(t)) + t.encode("utf-16le")))
            saida.extend(bruto)
        else:
            saida.extend(bruto)
    return bytes(saida)
