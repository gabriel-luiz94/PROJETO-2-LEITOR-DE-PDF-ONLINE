"""services/icp_encaixe.py — Encaixa os avulsos da ICP nos blocos que a própria ICP já tem (TASK-280).

Depois do ENVIAR ODI / Gerar ODD, o que o orçamento tem e a ICP não gerou (ou gerou a menos) viraria avulso no fim da lista — e some se alguém
rodar as macros de novo. Aqui, antes disso, cada um desses códigos é procurado nas abas de estrutura/catálogo da ICP:

- ODI: um bloco que tenha o código num fator G editável (não travado):
  1. bloco de uma estrutura que o orçamento JÁ USA → o fator G sobe o necessário (G·A; a quantidade A do bloco fica como está);
  2. aba-catálogo (CONECTORES, PARAFUSOS 16X, PINOS «ADD AVULSO»…) → A = 1, o fator do código = a falta e os demais fatores editáveis zerados.
  Bloco de estrutura que o orçamento não usa nunca é ligado (a ICP mostraria uma estrutura que a obra não tem).
- ODD: uma linha nova na DESAT2 com um item da TAB-DESAT que tenha o código (quantidade = falta / fator do código no item).

Cada tentativa é CONFERIDA no emulador (GERAR LISTA + ENVIAR ODI, ou Gerar ODD): só fica se a falta do código diminuir e NENHUM outro código
piorar (nenhuma diferença nova). Senão a tentativa é desfeita. O que não couber em lugar nenhum continua avulso, como antes.
"""
import time

from services.icp_formula import VAZIO
from services.icp_mapa import carregar, _norm

AUTOMATICOS = ("SDETU",)                                                 # distribuição/transporte: a ICP calcula sozinha
# Abas-catálogo: listas de peças soltas (quantidade do bloco em A4 × fator G de cada peça) — é onde quem preenche a ICP põe o que a estrutura
# não traz (a PINOS diz «ADD AVULSO»). Um bloco de ESTRUTURA que o orçamento não usa nunca é ligado: apareceria na ICP uma estrutura que a obra não tem.
CATALOGOS = {"CONECTORES", "PARAF M16X", "FITAS", "PINOS", "ISOLADOR N3-N4", "ESTRI GRAMP", "ALÇAS BT MT", "LAÇO BT"}
_TENTATIVAS_POR_CODIGO = 3


def _cod(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v if v is not VAZIO else "").strip().upper()


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def _tol(alvo):
    return max(0.01, 0.001 * abs(alvo))


def totais_da_lista(lista):
    """Linhas da ICP [tipo, código, qtd, centro, desc] → {código: qtd}."""
    tot = {}
    for l in lista or []:
        c = _cod(l[1])
        if c:
            tot[c] = tot.get(c, 0.0) + _num(l[2])
    return tot


def erros(orcado, lista):
    """{código: |orçado − ICP|} só onde a diferença passa da tolerância (a mesma da conferência)."""
    icp = totais_da_lista(lista)
    out = {}
    for c in set(orcado) | set(icp):
        alvo = orcado.get(c, {}).get("qtd", 0.0) if c in orcado else 0.0
        d = abs(alvo - icp.get(c, 0.0))
        if d > _tol(alvo):
            out[c] = d
    return out


def faltas(orcado, lista, reservado=None):
    """{código: quanto falta na ICP} (orçado > ICP). `reservado` = {código: qtd} que fica de fora do encaixe (vai como avulso de propósito:
    obra de religador, TASK-281)."""
    icp = totais_da_lista(lista)
    out = {}
    for c, t in orcado.items():
        d = t["qtd"] - icp.get(c, 0.0) - (reservado or {}).get(c, 0.0)
        if d > _tol(t["qtd"]) and not c.startswith(AUTOMATICOS):
            out[c] = d
    return out


def _sem_piora(e0, e1, codigo):
    if e1.get(codigo, 0.0) >= e0.get(codigo, 0.0) - 1e-9:
        return False
    return all(v <= e0.get(k, 0.0) + 1e-6 for k, v in e1.items() if k != codigo)


class _Escrita:
    """Escreve na ICP guardando o valor anterior, para desfazer a tentativa."""

    def __init__(self, icp):
        self.icp, self.feitas = icp, []

    def __call__(self, aba, ref, valor, antes):
        """`antes` = o que estava DIGITADO na célula ("" se vazia). Não vem de icp.valor(): uma célula vazia lida como 0 e devolvida como 0
        deixa de ser vazia — e as fórmulas «SE(A4<>"";…)» da ICP passam a gerar itens."""
        if self.icp.escrever(aba, ref, valor):
            self.feitas.append((aba, ref, "" if antes is None else antes))
            return True
        return False

    def desfazer(self):
        for aba, ref, antes in reversed(self.feitas):
            self.icp.escrever(aba, ref, antes)
        self.feitas = []


def encaixar_odi(icp, orcado, lista, usados, fatores, limite_s=45.0, reservado=None):
    """`usados` = {(aba, linha do A): A escrito}; `fatores` = {(aba, linha do G): G escrito}. Devolve (lista nova, encaixes, avisos)."""
    dados = carregar()
    ed = icp.ed
    encaixes, avisos = [], []
    inicio = time.monotonic()
    sujo = False
    for codigo in sorted(faltas(orcado, lista, reservado)):
        if time.monotonic() - inicio > limite_s:
            avisos.append("encaixe de avulsos na ODI interrompido pelo tempo: o restante ficou como avulso")
            break
        cands = []
        for b in dados["blocos"]:
            if b["aba"] not in ed.abas:
                continue
            for i in b["itens"]:
                if _norm(i["cod"]) == codigo and not i.get("trava") and i["d"] in ("G", "GxA"):
                    usado = (usados.get((b["aba"], i["a"])) or 0.0) > 0
                    if not usado and b["aba"] not in CATALOGOS:
                        continue
                    efeitos = sum(1 for j in b["itens"] if j is not i and (j.get("trava") or j["d"] not in ("G", "GxA")) and _num(j["g"]))
                    cands.append((0 if usado else 1, efeitos, b["aba"], b["l"], b, i))
        cands.sort(key=lambda t: t[:4])
        for _u, _ef, aba, _l, b, i in cands[:_TENTATIVAS_POR_CODIGO]:
            falta = faltas(orcado, lista, reservado).get(codigo, 0.0)
            if falta <= 0:
                break
            w = _Escrita(icp)
            a = usados.get((aba, i["a"])) or 0.0
            def g_antes(j):
                v = fatores.get((aba, j["l"]), j["g"])
                return "" if v is None else v
            if a > 0:
                g = _num(fatores.get((aba, i["l"]), i["g"]))
                novo = g + (falta / a if i["d"] == "GxA" else falta)
                ok = w(aba, f"G{i['l']}", round(novo, 6), g_antes(i))
            else:
                ok = True
                for j in b["itens"]:
                    if j is not i and j["d"] in ("G", "GxA") and not j.get("trava") and _num(fatores.get((aba, j["l"]), j["g"])):
                        ok = ok and w(aba, f"G{j['l']}", "", g_antes(j))
                ok = ok and w(aba, f"A{i['a']}", 1, usados.get((aba, i["a"]), "")) and w(aba, f"G{i['l']}", round(falta, 6), g_antes(i))
            if not ok:
                w.desfazer()
                continue
            icp.gerar_lista()
            nova = icp.enviar_odi()
            e0, e1 = erros(orcado, lista), erros(orcado, nova)
            if _sem_piora(e0, e1, codigo):
                for aba_, ref, _antes in w.feitas:
                    v = icp.valor(aba_, ref)
                    chave = (aba_, int(ref[1:]))
                    (usados if ref[0] == "A" else fatores)[chave] = v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
                lista, sujo = nova, False
                encaixes.append({"lista": "ODI", "codigo": codigo, "qtd": round(falta - e1.get(codigo, 0.0), 6), "aba": aba, "bloco": b["titulo"],
                                 "celulas": [ref for _a, ref, _v in w.feitas if ref in (f"A{i['a']}", f"G{i['l']}")]})
                if codigo not in e1:
                    break
            else:
                w.desfazer()
                sujo = True
    if sujo:                                                            # a última tentativa foi desfeita: refaz a lista a partir do estado bom
        icp.gerar_lista()
        lista = icp.enviar_odi()
    return lista, encaixes, avisos


def encaixar_odd(icp, orcado, lista, linhas_desat, linha_inicio, linha_fim, limite_s=45.0, reservado=None):
    """Linhas novas na DESAT2 (a partir de `linha_inicio`) para o que falta na ODD. Devolve (lista nova, encaixes, avisos)."""
    dados = carregar()
    encaixes, avisos = [], []
    inicio = time.monotonic()
    proxima = linha_inicio
    sujo = False
    for codigo in sorted(faltas(orcado, lista, reservado)):
        if time.monotonic() - inicio > limite_s:
            avisos.append("encaixe de avulsos na ODD interrompido pelo tempo: o restante ficou como avulso")
            break
        if proxima > linha_fim:
            avisos.append("a DESAT2 está cheia: o restante da ODD ficou como avulso")
            break
        cands = []
        for x in dados["desat"]:
            for it in x["itens"]:
                if _norm(it["cod"]) == codigo and _num(it.get("f")):
                    cands.append((len(x["itens"]), x["item"], x, _num(it["f"])))
        cands.sort(key=lambda t: t[:2])
        for _n, _item, x, f in cands[:_TENTATIVAS_POR_CODIGO]:
            falta = faltas(orcado, lista, reservado).get(codigo, 0.0)
            if falta <= 0:
                break
            modo = "LV" if codigo.startswith("SDEV") else "LM"
            w = _Escrita(icp)
            ok = True
            for col, v in (("B", x["tipo"]), ("C", x["categoria"]), ("D", x["item"]), ("E", round(falta / f, 6)), ("F", modo)):
                ok = ok and w("DESAT2", f"{col}{proxima}", v, "")
            if not ok:
                w.desfazer()
                continue
            nova = icp.gerar_odd()
            e0, e1 = erros(orcado, lista), erros(orcado, nova)
            if _sem_piora(e0, e1, codigo):
                lista, sujo = nova, False
                encaixes.append({"lista": "ODD", "codigo": codigo, "qtd": round(falta - e1.get(codigo, 0.0), 6), "aba": "DESAT2", "bloco": x["item"],
                                 "celulas": [f"D{proxima}", f"E{proxima}"]})
                linhas_desat.append({"tipo": x["tipo"], "categoria": x["categoria"], "item": x["item"], "qtd": round(falta / f, 6), "modo": modo})
                proxima += 1
                if codigo not in e1:
                    break
            else:
                w.desfazer()
                sujo = True
    if sujo:
        lista = icp.gerar_odd()
    return lista, encaixes, avisos
