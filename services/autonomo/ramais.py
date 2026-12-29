"""
services/autonomo/ramais.py — Ativos gerados pelos RAMAIS (TASK-031, fase B).

PORTE FIEL de `recalcularAtivosRamais` + `adicionarAtivosRamais` (static/resumo.js, modal RAMAIS): lê os textos "TROCAR n RS M AC" etc. dos itens
RAMAIS/IP/APOIO, soma os ativos a instalar e a remover e os acrescenta na tabela Outros (entidade '0', texto 'RAMAIS (GERADO)'). Decisão do usuário
(2026-10-02): no modo autônomo os ramais ENTRAM no orçamento. Paridade provada em tests/test_autonomo_ramais.py contra o JS real.
"""
import re

from services.autonomo.montagem import _S

_RE_TROCAR_N = re.compile(r"TROCAR" + _S + r"+([0-9]+)" + _S + r"+RS", re.I)
_RE_TROCAR = re.compile(r"TROCAR" + _S + r"+RS", re.I)

# (trecho do texto em maiúsculas, ativo instalado, fator, ativo removido, fator) — na MESMA ordem do `if / else if` do JS
_CASOS = [
    (("RS M AC", "RS MAC"), "MAC", 20, "MAC", 15),
    (("RS M AM", "RS MAM"), "MAM", 20, "MAM", 15),
    (("RS T AM", "RS TAM"), "TAM", 20, "TAM", 15),
    (("RS M AA", "RS MAA"), "MAM", 20, "MAA", 1),
    (("RS T AA", "RS TAA"), "TAM", 20, "MAA", 2),
]


def calcular_ramais(textos: list) -> tuple:
    """(instalando, removendo): dicionários {ativo: quantidade}."""
    inst, rem = {}, {}
    for texto in textos:
        texto = (texto or "").strip(" \t\n\v\f\r ﻿")
        m = _RE_TROCAR_N.search(texto)
        qtd = int(m.group(1)) if m else (1 if _RE_TROCAR.search(texto) else 0)
        if qtd <= 0:
            continue
        up = texto.upper()
        for gatilhos, a_inst, f_inst, a_rem, f_rem in _CASOS:
            if any(g in up for g in gatilhos):
                inst[a_inst] = inst.get(a_inst, 0) + qtd * f_inst
                rem[a_rem] = rem.get(a_rem, 0) + qtd * f_rem
                break
        if "CP-REDE" in up or "CP REDE" in up or "CPREDE" in up:
            inst["CPREDE"] = inst.get("CPREDE", 0) + qtd
    return inst, rem


def linhas_ramais(textos: list) -> list:
    """Linhas a acrescentar em Outros: primeiro as de instalação (I), depois as de remoção (R), cada grupo na ORDEM EM QUE O ATIVO APARECEU (o JS usa `Object.keys`, sem ordenar; só o texto de resumo do modal é ordenado)."""
    inst, rem = calcular_ramais(textos)
    linhas = [{"entidade": "0", "operacao": "I", "ativo": f"{inst[k]}-{k}", "texto": "RAMAIS (GERADO)"} for k in inst]
    linhas += [{"entidade": "0", "operacao": "R", "ativo": f"{rem[k]}-{k}", "texto": "RAMAIS (GERADO)"} for k in rem]
    return linhas


# ── TASK-346: base com os ativos de peça (CONC, CONP_P4, RAMAL), como a planilha da Paraíba ──────────────────────────────────────────────
# MESMA lógica de lerRamal/calcularRamais (static/modais_obra_dados.js); paridade em tests/test_modais_obra_346.py. Sem ajustes da pessoa: rede M35, sem corrosão.
_MARCAS = ("CONC", "CONP_P4", "RAMAL")
_PROJETOS = ("PARAIBANOVO",)          # TASK-348: só estes projetos usam os modais novos (mesma lista em static/modais_obra_dados.js)
_RE_RAMAL = re.compile(r"RS" + _S + r"*([MT])" + _S + r"*(AC|AM|AA|SA|AS)")
_RE_COMPRIMENTO = re.compile(r"\[" + _S + r"*([0-9]+(?:[.,][0-9]+)?)" + _S + r"*M")
_RE_CPREDE = re.compile(r"CP(?:-|" + _S + r")?REDE")
_RE_QTD_RS = re.compile(r"([0-9]+)" + _S + r"*X?" + _S + r"*RS")
_RE_IP = re.compile(r"(?:^|[^A-Z0-9])IP(?:[^A-Z0-9]|$)")
_RE_VEZES = re.compile(r"([0-9]+)" + _S + r"*X|X" + _S + r"*([0-9]+)")


def usa_ativos_de_peca(ctx, projeto) -> bool:
    """O projeto usa os modais novos? Só os de ``_PROJETOS``, com os ativos de peça na base. ``ctx`` = anotacao_outros.contexto_da_base(...)."""
    return str(projeto or "").strip().upper() in _PROJETOS and all(m in ctx["nomes"] or m in ctx["apelidos"] for m in _MARCAS)


_RE_CABO_COM_ALCA = re.compile(r"(?<![A-WYZ])(?:(?:CAA|CAL|CA|CAZ|P)\s*\d|M\s*[123]\s*X|MAM\b)", re.IGNORECASE)


def aviso_retensionamento(cabos: list, base: list = None):
    """TASK-349: na base v16 da Paraíba a alça e o rabicho do retensionamento saem do Preencher pela obra (tela), não do cabo. O modo autônomo só avisa. None = não há retensionamento, ou a base (anterior à v16) ainda gera a alça no cabo."""
    if any(re.match(r"RETENS_MAT\(.*:=.*ALCA", str(l.get("ativo") or ""), re.IGNORECASE) for l in base or []):
        return None
    n = sum(1 for c in cabos or [] if str(c.get("operacao") or "").strip().upper() in ("M", "*M") and _RE_CABO_COM_ALCA.search(str(c.get("ativo") or "")))
    return f"Retensionamento em {n} vão(s): as alças e os rabichos não entram no modo autônomo. Abra a obra no Resumo e use Conexões > Preencher pela obra." if n else None


def ler_ramal(texto) -> dict:
    """"TROCAR 3 RS M AC CP-REDE [65m]" → {q, s, tipo, m, cp, varios}; ``m`` = comprimento total da linha."""
    u = str(texto or "").upper()
    achados = _RE_RAMAL.findall(u)
    if achados:
        fase, tipo = achados[0]
        n, c = _RE_QTD_RS.search(u), _RE_COMPRIMENTO.search(u)
        return {"q": int(n.group(1)) if n else 1, "s": "TROCAR" if "TROCAR" in u else "REINST" if "REINST" in u else "",
                "tipo": ("MONO," if fase == "M" else "TRI,") + ("AS" if tipo == "SA" else tipo), "m": c.group(1).replace(",", ".") if c else "",
                "cp": bool(_RE_CPREDE.search(u)), "varios": len(achados) > 1}
    s = "IP" if _RE_IP.search(u) else "RECAL" if re.search("CAL[CÇ]ADA", u) else "BASE" if re.search("CONC.*BASE", u) else ""
    x = _RE_VEZES.search(re.sub(r"\[.*?\]", "", u))
    return {"q": int(x.group(1) or x.group(2)) if s and x else 1, "s": s, "tipo": "MONO,AC", "m": "", "cp": False, "varios": False}


def calcular_ramais_de_peca(textos: list) -> tuple:
    """(instalando, removendo, avisos) com conectores, cabo e mão de obra. Sem comprimento, 20 m instalando e 15 m retirando por ramal."""
    inst, rem, avisos = {}, {}, []

    def mais(d, k, n):
        if n > 0:
            d[k] = int((d.get(k, 0) + n) * 100 + 0.5) / 100

    total = mono = 0
    for texto in textos:
        x = ler_ramal(texto)
        q, nome = x["q"], texto or "linha digitada"
        if not x["s"] or not q:
            continue
        if x["varios"]:
            avisos.append(f"{nome}: tem mais de um ramal na linha, só o primeiro entra")
        if x["s"] in ("RECAL", "BASE"):
            mais(inst, x["s"], q)
            continue
        if x["s"] == "IP":
            mais(inst, "IPRI(M35)", q)
            continue
        fase, tipo = x["tipo"].split(",")
        tri, troca = fase == "TRI", x["s"] == "TROCAR"
        if (troca and tipo == "AS") or (not troca and tipo == "AA"):
            avisos.append(f"{nome}: esta combinação de ramal não existe na base, não entra")
            continue
        if x["cp"]:
            mais(inst, "CPREDE", q)
        m = float(x["m"] or 0)
        instala, retira, mdo = m or (q * 20 if troca else 0), m or (q * 15 if troca else 0), "AM" if tipo == "AA" else tipo
        mais(inst, f"RAMAL({x['s']},{fase},{tipo},M35,N)", q)
        if troca:
            cabo = "MAC" if tipo == "AC" else "TAM" if tri else "MAM"
            mais(inst, cabo, instala)
            if tipo == "AA":
                mais(rem, "MAA", q * (2 if tri else 1))
            else:
                mais(rem, cabo, retira)
        mais(inst, mdo, instala)
        if tipo != "AA":
            mais(rem, mdo, retira)
        total += q
        mono += 0 if tri else q
    mais(inst, "FITA_RAMAL", total)
    mais(inst, "ABRAC_FASE", mono)
    return inst, rem, avisos


def linhas_ramais_de_peca(textos: list) -> list:
    """No máximo duas linhas a acrescentar em Outros, uma I e uma R, com os ativos separados por espaço, como o botão do modal."""
    inst, rem, _avisos = calcular_ramais_de_peca(textos)
    return [{"entidade": "0", "operacao": op, "texto": "RAMAIS (GERADO)", "ativo": " ".join(f"{int(q) if float(q).is_integer() else q}-{a}" for a, q in d.items())}
            for op, d in (("I", inst), ("R", rem)) if d]
