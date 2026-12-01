"""services/icp_formula.py — Calculador das fórmulas da ICP que o caminho "Gerar lista / Gerar ODD" usa (TASK-267).

O OrçaCore não tem Excel nem LibreOffice no desktop. Para reproduzir o que as macros copiam (valores CALCULADOS da Mat_Base_2 e da DESAT3), as fórmulas
das abas envolvidas são lidas (texto, no formato do LibreOffice: separador ";", referência a outra aba "$ABA.A1" ou "$'ABA X'.A1") e calculadas aqui.

Suporta o subconjunto que a ICP V1.62 usa nesse caminho: números, textos, referências (célula, faixa, coluna inteira, outra aba), + - * / ^ & e
comparações, e as funções IF, AND, OR, NOT, SUM, SUMIF, SUMIFS, VLOOKUP (exata), IFERROR, ISERROR, ISBLANK, ROUND, ROUNDUP, ROUNDDOWN, INT, ABS, MAX,
MIN, FLOOR, CEILING, MROUND, LEFT, RIGHT, LEN, UPPER, TRIM, VALUE, CONCATENATE. Semântica do Excel: célula vazia vale 0 em conta e "" em comparação; texto em conta é #VALUE!;
textos comparados sem diferenciar maiúsculas; erros se propagam.
"""
import math
import re


class ErroExcel(Exception):
    """Valor de erro do Excel (#VALUE!, #N/A, #DIV/0!, #REF!, #NAME?)."""

    def __init__(self, codigo):
        super().__init__(codigo)
        self.codigo = codigo

    def __repr__(self):
        return self.codigo


class NaoSuportado(Exception):
    pass


VAZIO = None                                                           # célula vazia


# ───────────────────────────── referências ─────────────────────────────

def col_num(letras):
    n = 0
    for ch in letras.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def col_letras(c):
    s, n = "", c + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


_ABA = r"(?:\$?'((?:[^']|'')+)'|\$?([A-Za-z_À-ÿ][\w\-À-ÿ]*))\."
_CEL = r"\$?([A-Za-z]{1,3})\$?(\d+)"
_COL = r"\$?([A-Za-z]{1,3})"

_TOKENS = [
    ("str", r'"(?:[^"]|"")*"'),
    ("faixa", "(?:" + _ABA + ")?" + _CEL + r":(?:" + _ABA + r")?" + _CEL),
    ("colunas", "(?:" + _ABA + ")?" + _COL + r":(?:" + _ABA + r")?" + _COL + r"(?![\d(A-Za-z])"),
    ("cel", "(?:" + _ABA + ")?" + _CEL + r"(?![\w(])"),
    ("num", r"\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?"),
    ("func", r"[A-Za-z_][A-Za-z0-9_.]*(?=\()"),
    ("bool", r"(?:TRUE|FALSE)(?![\w(])"),
    ("refquebrada", r"(?:\$?'(?:[^']|'')+'\.|\$?[A-Za-z_À-ÿ][\w\-À-ÿ]*\.)?\$?#REF!(?:\$?#REF!)?(?::\$?#REF!(?:\$?#REF!)?)?"),
    ("erro", r"#(?:N/A|VALUE!|REF!|DIV/0!|NAME\?|NUM!|NULL!)"),
    ("op", r"<>|<=|>=|[-+*/^&=<>(),;%]"),
    ("esp", r"\s+"),
]
_RE = re.compile("|".join(f"(?P<{n}>{p})" for n, p in _TOKENS))


def _aba(m1, m2, padrao):
    if m1 is not None:
        return m1.replace("''", "'")
    return m2 if m2 is not None else padrao


def tokenizar(texto, aba):
    s = texto[1:] if texto.startswith("=") else texto
    pos, saida = 0, []
    while pos < len(s):
        m = _RE.match(s, pos)
        if not m:
            raise NaoSuportado(f"fórmula não entendida perto de: {s[pos:pos + 20]!r}")
        tipo, txt = m.lastgroup, m.group(0)
        pos = m.end()
        if tipo == "esp":
            continue
        if tipo == "str":
            saida.append(("str", txt[1:-1].replace('""', '"')))
        elif tipo == "num":
            saida.append(("num", float(txt)))
        elif tipo == "bool":
            saida.append(("bool", txt.upper() == "TRUE"))
        elif tipo == "erro":
            saida.append(("erro", txt))
        elif tipo == "refquebrada":                                    # referência apagada na própria ICP ($'CE-4'.$#REF!$#REF!): vale #REF!
            saida.append(("erro", "#REF!"))
        elif tipo == "func":
            saida.append(("func", txt.upper()))
        elif tipo == "op":
            saida.append(("op", ";" if txt == "," else txt))
        else:
            saida.append((tipo, _ref_do_token(tipo, txt, aba)))
    return saida


def _ref_do_token(tipo, txt, aba):
    if tipo == "cel":
        m = re.fullmatch("(?:" + _ABA + ")?" + _CEL, txt)
        return (_aba(m.group(1), m.group(2), aba), int(m.group(4)) - 1, col_num(m.group(3)))
    if tipo == "faixa":
        m = re.fullmatch("(?:" + _ABA + ")?" + _CEL + r":(?:" + _ABA + r")?" + _CEL, txt)
        a = _aba(m.group(1), m.group(2), aba)
        return (a, int(m.group(4)) - 1, col_num(m.group(3)), int(m.group(8)) - 1, col_num(m.group(7)))
    m = re.fullmatch("(?:" + _ABA + ")?" + _COL + r":(?:" + _ABA + r")?" + _COL, txt)
    a = _aba(m.group(1), m.group(2), aba)
    return (a, 0, col_num(m.group(3)), None, col_num(m.group(6)))      # coluna inteira: fim = última linha usada


# ───────────────────────────── análise ─────────────────────────────

class _Parser:
    def __init__(self, tokens):
        self.t, self.i = tokens, 0

    def ver(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def tomar(self, tipo=None, valor=None):
        tk = self.ver()
        if tk[0] is None or (tipo and tk[0] != tipo) or (valor is not None and tk[1] != valor):
            raise NaoSuportado(f"esperava {valor or tipo}, veio {tk}")
        self.i += 1
        return tk

    def expr(self):
        return self.comparacao()

    def comparacao(self):
        a = self.concat()
        while self.ver()[0] == "op" and self.ver()[1] in ("=", "<>", "<", ">", "<=", ">="):
            op = self.tomar()[1]
            a = ("cmp", op, a, self.concat())
        return a

    def concat(self):
        a = self.soma()
        while self.ver() == ("op", "&"):
            self.tomar()
            a = ("&", a, self.soma())
        return a

    def soma(self):
        a = self.mult()
        while self.ver()[0] == "op" and self.ver()[1] in ("+", "-"):
            op = self.tomar()[1]
            a = ("ar", op, a, self.mult())
        return a

    def mult(self):
        a = self.pot()
        while self.ver()[0] == "op" and self.ver()[1] in ("*", "/"):
            op = self.tomar()[1]
            a = ("ar", op, a, self.pot())
        return a

    def pot(self):
        a = self.unario()
        while self.ver() == ("op", "^"):
            self.tomar()
            a = ("ar", "^", a, self.unario())
        return a

    def unario(self):
        if self.ver()[0] == "op" and self.ver()[1] in ("-", "+"):
            op = self.tomar()[1]
            v = self.unario()
            return ("neg", v) if op == "-" else v
        v = self.primario()
        while self.ver() == ("op", "%"):
            self.tomar()
            v = ("ar", "/", v, ("num", 100.0))
        return v

    def primario(self):
        tk = self.ver()
        if tk[0] in ("num", "str", "bool", "erro"):
            self.tomar()
            return tk
        if tk[0] in ("cel", "faixa", "colunas"):
            self.tomar()
            return tk
        if tk == ("op", "("):
            self.tomar()
            v = self.expr()
            self.tomar("op", ")")
            return v
        if tk[0] == "func":
            nome = self.tomar()[1]
            self.tomar("op", "(")
            args = []
            if self.ver() != ("op", ")"):
                while True:
                    if self.ver() in (("op", ";"), ("op", ")")):
                        args.append(("vazio",))                         # argumento omitido: IF(A;;B)
                    else:
                        args.append(self.expr())
                    if self.ver() == ("op", ";"):
                        self.tomar()
                        continue
                    break
            self.tomar("op", ")")
            return ("func", nome, args)
        raise NaoSuportado(f"token inesperado {tk}")


def analisar(texto, aba):
    t = str(texto).strip()
    if t.startswith("{") and t.endswith("}"):
        raise NaoSuportado("fórmula matricial")
    p = _Parser(tokenizar(t, aba))
    arv = p.expr()
    if p.i != len(p.t):
        raise NaoSuportado(f"sobrou {p.t[p.i:]}")
    return arv


def referencias(arv):
    """Referências (cel/faixa/colunas) de uma árvore — para fechar o conjunto de fórmulas na extração."""
    if not isinstance(arv, tuple):
        return []
    if arv[0] in ("cel", "faixa", "colunas"):
        return [arv]
    saida = []
    for x in arv[1:]:
        if isinstance(x, tuple):
            saida += referencias(x)
        elif isinstance(x, list):
            for y in x:
                saida += referencias(y)
    return saida


# ───────────────────────────── cálculo ─────────────────────────────

class Faixa:
    def __init__(self, livro, aba, r1, c1, r2, c2):
        self.livro, self.aba, self.r1, self.c1, self.r2, self.c2 = livro, aba, r1, c1, r2, c2

    def celulas(self):
        for r in range(self.r1, self.r2 + 1):
            yield [self.livro.valor(self.aba, r, c) for c in range(self.c1, self.c2 + 1)]

    def coluna(self, k):
        return [self.livro.valor(self.aba, r, self.c1 + k) for r in range(self.r1, self.r2 + 1)]


def _num(v):
    if isinstance(v, ErroExcel):
        raise v
    if v is VAZIO:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    try:
        return float(s.replace(",", ".")) if s else _erro("#VALUE!")
    except ValueError:
        return _erro("#VALUE!")


def _erro(c):
    raise ErroExcel(c)


def _texto(v):
    if isinstance(v, ErroExcel):
        raise v
    if v is VAZIO:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v)


def _bool(v):
    if isinstance(v, ErroExcel):
        raise v
    if v is VAZIO:
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    s = str(v).upper()
    if s in ("TRUE", "FALSE"):
        return s == "TRUE"
    raise ErroExcel("#VALUE!")


def _ordem(v):
    """Excel: números < textos < lógicos; vazio compara como 0 com número e "" com texto."""
    if isinstance(v, bool):
        return (2, v)
    if isinstance(v, (int, float)):
        return (0, float(v))
    return (1, str(v).upper())


def _comparar(op, a, b):
    if isinstance(a, ErroExcel):
        raise a
    if isinstance(b, ErroExcel):
        raise b
    if a is VAZIO:
        a = 0.0 if isinstance(b, (int, float)) and not isinstance(b, bool) else ("" if not isinstance(b, bool) else False)
    if b is VAZIO:
        b = 0.0 if isinstance(a, (int, float)) and not isinstance(a, bool) else ("" if not isinstance(a, bool) else False)
    x, y = _ordem(a), _ordem(b)
    return {"=": x == y, "<>": x != y, "<": x < y, ">": x > y, "<=": x <= y, ">=": x >= y}[op]


def _arred(x, n, modo):
    f = 10 ** int(n)
    if modo == "round":
        return math.copysign(math.floor(abs(x) * f + 0.5 + 1e-9), x) / f
    if modo == "up":
        return math.copysign(math.ceil(abs(x) * f - 1e-9), x) / f
    return math.copysign(math.floor(abs(x) * f + 1e-9), x) / f


def _chave_criterio(v):
    """SUMIF/VLOOKUP comparam texto sem maiúsculas; SUMIF também casa número com texto numérico."""
    if v is VAZIO:
        return ("", "")
    if isinstance(v, bool):
        return ("b", v)
    if isinstance(v, (int, float)):
        return ("n", float(v))
    s = str(v).strip().upper()
    return ("n", float(s)) if re.fullmatch(r"-?\d+(\.\d+)?", s) else ("s", s)


def _criterio(crit):
    """Função de teste de um critério de SUMIF (igualdade ou operador: "<>", ">5", "=X")."""
    if isinstance(crit, str):
        m = re.match(r"^(<>|<=|>=|=|<|>)(.*)$", crit)
        if m:
            op, resto = m.group(1), m.group(2)
            if op == "<>" and resto == "":
                return lambda v: v is not VAZIO and v != ""
            alvo = _chave_criterio(resto)
            if op in ("=", "<>"):
                return (lambda v: _chave_criterio(v) == alvo) if op == "=" else (lambda v: _chave_criterio(v) != alvo)
            num = alvo[1] if alvo[0] == "n" else None
            return lambda v: num is not None and isinstance(v, (int, float)) and not isinstance(v, bool) and _comparar(op, float(v), num)
    alvo = _chave_criterio(crit)
    return lambda v: _chave_criterio(v) == alvo


_ARVORES = {}                                                           # (aba, texto) → árvore: compartilhada entre preenchimentos (o modelo é fixo)


class Livro:
    """Valores e fórmulas de várias abas. `fonte(aba)` devolve {(linha, col): valor} das células sem fórmula; `formulas` = {aba: {"A1": "=..."}}.
    `fixos` = {(aba, linha, col): valor} sobrepõe qualquer célula (o que o preenchimento escreveu ou apagou)."""

    def __init__(self, formulas, fonte, ultimas=None):
        self.formulas = formulas
        self._fonte = fonte
        self._valores = {}
        self._arvores = {}
        self._calc = {}
        self._pilha = set()
        self.fixos = {}
        self.ultimas = ultimas or {}
        self.nao_suportadas = set()
        self._indices = {}

    def _abas_valores(self, aba):
        if aba not in self._valores:
            self._valores[aba] = self._fonte(aba)
        return self._valores[aba]

    def fixar(self, aba, ref_ou_lc, valor):
        if isinstance(ref_ou_lc, str):
            m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", ref_ou_lc)
            lc = (int(m.group(2)) - 1, col_num(m.group(1)))
        else:
            lc = ref_ou_lc
        self.fixos[(aba, lc[0], lc[1])] = valor
        self._calc.clear()
        self._indices.clear()

    def valor(self, aba, r, c):
        k = (aba, r, c)
        if k in self.fixos:
            return self.fixos[k]
        if k in self._calc:
            return self._calc[k]
        f = self.formulas.get(aba, {}).get(f"{col_letras(c)}{r + 1}")
        if f is None:
            v = self._abas_valores(aba).get((r, c), VAZIO)
            return v
        if k in self._pilha:
            return ErroExcel("#REF!")                                  # referência circular
        self._pilha.add(k)
        try:
            arv = _ARVORES.get((aba, f))
            if arv is None:
                arv = analisar(f, aba)
                _ARVORES[(aba, f)] = arv
            v = self._avaliar(arv, aba)
            if isinstance(v, Faixa):
                v = v.livro.valor(v.aba, v.r1, v.c1)
            if v is VAZIO:
                v = 0.0                                                # fórmula que aponta para célula vazia dá 0
        except ErroExcel as e:
            v = e
        except NaoSuportado:
            self.nao_suportadas.add(f"{aba}!{col_letras(c)}{r + 1}")
            v = ErroExcel("#NAME?")
        finally:
            self._pilha.discard(k)
        self._calc[k] = v
        return v

    def ultima_linha(self, aba):
        if aba in self.ultimas:
            return self.ultimas[aba]
        linhas = [r for (r, c) in self._abas_valores(aba)] + [int(re.sub(r"[A-Z]+", "", ref)) - 1 for ref in self.formulas.get(aba, {})]
        self.ultimas[aba] = max(linhas) if linhas else 0                # a maior entre as fórmulas do modelo e os valores do arquivo enviado
        return self.ultimas[aba]

    # avaliação
    def _avaliar(self, n, aba):
        t = n[0]
        if t in ("num", "str", "bool"):
            return n[1]
        if t == "erro":
            return ErroExcel(n[1])
        if t == "vazio":
            return VAZIO
        if t == "cel":
            a, r, c = n[1]
            return self.valor(a, r, c)
        if t == "faixa":
            a, r1, c1, r2, c2 = n[1]
            return Faixa(self, a, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
        if t == "colunas":
            a, _r, c1, _x, c2 = n[1]
            return Faixa(self, a, 0, min(c1, c2), self.ultima_linha(a), max(c1, c2))
        if t == "neg":
            return -_num(self._escalar(n[1], aba))
        if t == "ar":
            a, b = _num(self._escalar(n[2], aba)), _num(self._escalar(n[3], aba))
            op = n[1]
            if op == "+":
                return a + b
            if op == "-":
                return a - b
            if op == "*":
                return a * b
            if op == "/":
                return a / b if b else _erro("#DIV/0!")
            return a ** b
        if t == "&":
            return _texto(self._escalar(n[1], aba)) + _texto(self._escalar(n[2], aba))
        if t == "cmp":
            return _comparar(n[1], self._escalar(n[2], aba), self._escalar(n[3], aba))
        if t == "func":
            return self._funcao(n[1], n[2], aba)
        raise NaoSuportado(t)

    def _escalar(self, n, aba):
        v = self._avaliar(n, aba)
        if isinstance(v, Faixa):                                       # interseção implícita não usada: pega a 1ª célula
            v = self.valor(v.aba, v.r1, v.c1)
        if isinstance(v, ErroExcel):
            raise v
        return v

    def _funcao(self, nome, args, aba):
        av = lambda i: self._escalar(args[i], aba)
        if nome == "IF":
            cond = _bool(av(0))
            if cond:
                return av(1) if len(args) > 1 else True
            return av(2) if len(args) > 2 else False
        if nome == "IFERROR":
            try:
                return av(0)
            except ErroExcel:
                return av(1)
        if nome == "ISERROR":
            try:
                av(0)
                return False
            except ErroExcel:
                return True
        if nome == "ISBLANK":
            return self._avaliar(args[0], aba) is VAZIO
        if nome == "AND":
            return all(_bool(v) for v in self._planos(args, aba, ignorar_texto=True))
        if nome == "OR":
            return any(_bool(v) for v in self._planos(args, aba, ignorar_texto=True))
        if nome == "NOT":
            return not _bool(av(0))
        if nome == "SUM":
            return sum(float(v) for v in self._planos(args, aba, so_numeros=True))
        if nome in ("MAX", "MIN"):
            vs = [float(v) for v in self._planos(args, aba, so_numeros=True)]
            return (max if nome == "MAX" else min)(vs) if vs else 0.0
        if nome in ("ROUND", "ROUNDUP", "ROUNDDOWN"):
            return _arred(_num(av(0)), _num(av(1)) if len(args) > 1 else 0, {"ROUND": "round", "ROUNDUP": "up", "ROUNDDOWN": "down"}[nome])
        if nome in ("FLOOR", "FLOOR.XCL", "CEILING", "CEILING.XCL", "MROUND", "COM.SUN.STAR.SHEET.ADDIN.ANALYSIS.GETMROUND"):
            x, m = _num(av(0)), _num(av(1)) if len(args) > 1 else 1.0
            if not m:
                return 0.0
            q = x / m
            if nome.startswith("FLOOR"):
                return math.floor(q + 1e-9) * m
            if nome.startswith("CEILING"):
                return math.ceil(q - 1e-9) * m
            return math.copysign(math.floor(abs(q) + 0.5 + 1e-9), q) * m           # MROUND
        if nome == "INT":
            return float(math.floor(_num(av(0))))
        if nome == "ABS":
            return abs(_num(av(0)))
        if nome == "SUMIF":
            faixa, crit = self._avaliar(args[0], aba), av(1)
            soma = self._avaliar(args[2], aba) if len(args) > 2 else faixa
            if not (isinstance(crit, str) and re.match(r"^(<>|<=|>=|=|<|>)", crit)):          # igualdade: índice {chave: total} por faixa (a Mat_Base_2 faz
                k = ("sumif", faixa.aba, faixa.r1, faixa.c1, faixa.r2, soma.aba, soma.r1, soma.c1)   # 2 mil SUMIF sobre as 12 mil linhas da XXX)
                ind = self._indices.get(k)
                if ind is None:
                    ind = {}
                    for v, sv in zip(faixa.coluna(0), soma.coluna(0)):
                        if isinstance(v, ErroExcel) or not isinstance(sv, (int, float)) or isinstance(sv, bool):
                            continue
                        ch = _chave_criterio(v)
                        ind[ch] = ind.get(ch, 0.0) + float(sv)
                    self._indices[k] = ind
                return ind.get(_chave_criterio(crit), 0.0)
            teste = _criterio(crit)
            total = 0.0
            for v, s in zip(faixa.coluna(0), soma.coluna(0)):
                if isinstance(v, ErroExcel):
                    continue
                if teste(v) and isinstance(s, (int, float)) and not isinstance(s, bool):
                    total += float(s)
            return total
        if nome == "SUMIFS":
            soma = self._avaliar(args[0], aba)
            pares = [(self._avaliar(args[i], aba), _criterio(av(i + 1))) for i in range(1, len(args), 2)]
            colunas = [f.coluna(0) for f, _ in pares]
            total = 0.0
            for k, s in enumerate(soma.coluna(0)):
                if all(not isinstance(colunas[j][k], ErroExcel) and pares[j][1](colunas[j][k]) for j in range(len(pares))):
                    if isinstance(s, (int, float)) and not isinstance(s, bool):
                        total += float(s)
            return total
        if nome == "VLOOKUP":
            alvo = av(0)
            faixa = self._avaliar(args[1], aba)
            col = int(_num(av(2))) - 1
            exato = len(args) < 4 or not _bool(av(3))
            if not exato:
                raise NaoSuportado("VLOOKUP aproximado")
            k = ("vlookup", faixa.aba, faixa.r1, faixa.c1, faixa.r2)
            ind = self._indices.get(k)
            if ind is None:
                ind = {}
                for r in range(faixa.r1, faixa.r2 + 1):
                    v = self.valor(faixa.aba, r, faixa.c1)
                    if not isinstance(v, ErroExcel) and v is not VAZIO:
                        ind.setdefault(_chave_vlookup(v), r)                # a primeira linha que casa
                self._indices[k] = ind
            r = ind.get(_chave_vlookup(alvo))
            if r is None:
                raise ErroExcel("#N/A")
            return self.valor(faixa.aba, r, faixa.c1 + col)
        if nome == "LEFT":
            return _texto(av(0))[:int(_num(av(1))) if len(args) > 1 else 1]
        if nome == "RIGHT":
            s, n = _texto(av(0)), int(_num(av(1))) if len(args) > 1 else 1
            return s[-n:] if n else ""
        if nome == "LEN":
            return float(len(_texto(av(0))))
        if nome == "UPPER":
            return _texto(av(0)).upper()
        if nome == "TRIM":
            return re.sub(r" +", " ", _texto(av(0)).strip())
        if nome == "VALUE":
            return _num(av(0))
        if nome == "CONCATENATE":
            return "".join(_texto(av(i)) for i in range(len(args)))
        raise NaoSuportado(f"função {nome}")

    def _planos(self, args, aba, so_numeros=False, ignorar_texto=False):
        for a in args:
            v = self._avaliar(a, aba)
            if isinstance(v, Faixa):
                for linha in v.celulas():
                    for x in linha:
                        if isinstance(x, ErroExcel):
                            raise x
                        if x is VAZIO or (isinstance(x, str) and (so_numeros or ignorar_texto)):
                            continue
                        if so_numeros and isinstance(x, bool):
                            continue
                        yield x
            else:
                if isinstance(v, ErroExcel):
                    raise v
                if a[0] == "cel" and (v is VAZIO or (isinstance(v, str) and (so_numeros or ignorar_texto))):
                    continue                                           # texto/vazio vindo de referência é ignorado (SUM, AND, OR)
                if so_numeros:
                    yield _num(v)
                elif v is not VAZIO:
                    yield v


def _chave_vlookup(v):
    """VLOOKUP exato: texto sem maiúsculas; número só casa com número (o Excel não converte)."""
    if isinstance(v, bool):
        return ("b", v)
    if isinstance(v, (int, float)):
        return ("n", float(v))
    return ("s", str(v).strip().upper())
