"""
services/rascunho_ativo.py — Avalia um RASCUNHO de ativo (cadastro rápido, TASK-147) contra a base atual, sem gravar nada.

Recebe as linhas novas (como o usuário as escreveria na planilha), tira da base as linhas antigas do(s) mesmo(s) ativo(s) no projeto, junta, preenche os COMPONENTES e
roda a MESMA validação da importação da base (`validar_base`). Só devolve os problemas NOVOS (os que a base já tinha antes do rascunho não entram). Opcionalmente simula pedidos
(`ATIVO(parâmetros)`) com a base + rascunho. Função pura: sem banco.
"""
import re

from services.ativo_parametros import agrupar_avisos, nome_base, preencher_componentes, validar_base
from services.fator_formula import normalizar_fator
from services.orcamento_arred import normalizar_arred
from services.orcamento_calc import processar_calculo
from services.orcamento_lv import normalizar_lv

LIMITE_LINHAS = 500
_PREFIXO_LINHA = re.compile(r"^Linha \d+:\s*")


def _escopo(linha) -> str:
    return (linha.get("projeto") or "").strip().upper()


def _normalizar_novas(novas, projeto):
    """→ (linhas normalizadas, erros). Mesma normalização de fator/LV/ARRED da importação."""
    saida, erros = [], []
    for i, l in enumerate(novas, start=1):
        if not isinstance(l, dict):
            erros.append(f"Linha nova {i}: formato inválido.")
            continue
        r = {k: ("" if l.get(k) is None else l.get(k)) for k in ("ativo", "desc_ativo", "componente", "projeto", "mdo", "origem", "codigo", "desc_codigo", "filtro")}
        for k in r:
            r[k] = str(r[k]).strip()
        r["projeto"] = r["projeto"] or (projeto or "").strip()
        try:
            r["lv"] = normalizar_lv(l.get("lv"))
            r["arred"] = normalizar_arred(l.get("arred"))
            r["fator_i"], r["formula_i"] = normalizar_fator(l.get("formula_i") or l.get("fator_i"), "FATOR I")
            r["fator_r"], r["formula_r"] = normalizar_fator(l.get("formula_r") or l.get("fator_r"), "FATOR R")
        except ValueError as e:
            erros.append(f"Linha nova {i}: {e}")
            continue
        saida.append(r)
    return saida, erros


def _sem_ativos(base, nomes, projeto):
    """A base sem as linhas dos ativos `nomes` no escopo do projeto (linha com ATIVO em branco herda o ativo de cima)."""
    proj = (projeto or "").strip().upper()
    saida, atual = [], None
    for l in base:
        cel = (l.get("ativo") or "").strip()
        if cel:
            atual = nome_base(cel)
        if atual in nomes and _escopo(l) == proj:
            continue
        saida.append(l)
    return saida


def _chave(msg: str) -> str:
    return _PREFIXO_LINHA.sub("", msg)


_CACHE_SEM = {}                                                         # TASK-270: impressão digital da base sem o ativo → validação
_CACHE_JUNTAS = {}                                                      # (base sem o ativo, linhas do rascunho) → (linhas com COMPONENTE, nº gerados, validação)


def _digital(linhas):
    return hash(tuple(tuple(sorted((k, str(v)) for k, v in r.items() if k != "id")) for r in linhas))


def _validacao_sem(sem, chave=None):
    """Validação da base SEM o ativo editado: a mesma a cada tecla enquanto a base não muda — calculada uma vez e guardada (até 4 bases)."""
    chave = _digital(sem) if chave is None else chave
    if chave not in _CACHE_SEM:
        if len(_CACHE_SEM) >= 4:
            _CACHE_SEM.pop(next(iter(_CACHE_SEM)))
        _CACHE_SEM[chave] = validar_base(preencher_componentes([dict(x) for x in sem])[0])
    return _CACHE_SEM[chave]


def avaliar(base: list, novas: list, projeto: str, simular: list = None, tirar: list = None) -> dict:
    """`tirar`: nomes de ativos que SAEM da base junto com os das `novas` (renomeação: o nome antigo deixa de existir). {"erros": [...], "avisos": [...], "linhas": [linhas novas com COMPONENTE preenchido], "componentes_gerados": n, "simulacao": [...]|None}."""
    if not isinstance(novas, list) or len(novas) > LIMITE_LINHAS:
        return {"erros": [f"Envie até {LIMITE_LINHAS} linhas."], "avisos": [], "linhas": [], "componentes_gerados": 0, "simulacao": None}
    linhas, erros = _normalizar_novas(novas, projeto)
    if erros:
        return {"erros": erros, "avisos": [], "linhas": [], "componentes_gerados": 0, "simulacao": None}
    nomes = {nome_base(l["ativo"]) for l in linhas if l["ativo"]}
    sem = _sem_ativos(base, nomes | {nome_base(t) for t in (tirar or []) if str(t or "").strip()}, projeto)
    chave_sem = _digital(sem)
    antes = _validacao_sem(sem, chave_sem)                            # TASK-270: igual enquanto se edita o mesmo ativo (guardada)
    chave = (chave_sem, _digital(linhas))
    if chave not in _CACHE_JUNTAS:                                    # TASK-270: a prévia logo depois do rascunho valida as mesmas linhas: reaproveita
        if len(_CACHE_JUNTAS) >= 8:
            _CACHE_JUNTAS.pop(next(iter(_CACHE_JUNTAS)))
        juntas_, n_ = preencher_componentes([dict(x) for x in sem] + [dict(x) for x in linhas])
        _CACHE_JUNTAS[chave] = (juntas_, n_, validar_base([dict(x) for x in juntas_]))
    juntas, n_comp, depois = _CACHE_JUNTAS[chave]
    juntas = [dict(x) for x in juntas]
    ja_erros, ja_avisos = {_chave(x) for x in antes["erros"]}, {_chave(x) for x in antes["avisos"]}
    novos_erros = [e for e in depois["erros"] if _chave(e) not in ja_erros]
    novos_avisos = [a for a in depois["avisos"] if _chave(a) not in ja_avisos]
    avisos_vistos, avisos_detalhe = agrupar_avisos(novos_avisos)                  # TASK-172: só apresentação (ativo com mais de 5 avisos de sobreposição = 1 resumo)
    resposta = {"erros": novos_erros, "avisos": avisos_vistos, "linhas": juntas[len(sem):], "componentes_gerados": n_comp, "simulacao": None}
    if avisos_detalhe:
        resposta["avisos_detalhe"] = avisos_detalhe
    if simular:
        saida = []
        for s in simular[:20]:
            texto = str((s or {}).get("ativo") or "").strip()
            if not texto:
                continue
            try:
                r = processar_calculo([], [{"ativo": texto, "operacao": "I", "entidade": "0"}], projeto, juntas)
                saida.append({"ativo": texto, "resultado": r.get("resultado", []), "nao_encontrados": r.get("nao_encontrados", []), "avisos": r.get("avisos", [])})
            except Exception as e:  # noqa: BLE001 — a simulação nunca derruba a validação
                saida.append({"ativo": texto, "resultado": [], "nao_encontrados": [], "avisos": [f"Não foi possível simular: {e}"]})
        resposta["simulacao"] = saida
    return resposta
