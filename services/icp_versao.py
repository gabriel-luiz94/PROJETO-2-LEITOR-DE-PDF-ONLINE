"""services/icp_versao.py — Qual versão da planilha ICP o OrçaCore está preenchendo (TASK-339).

Cada versão da ICP tem o seu mapa (data/icp/icp_vXYZ.json: blocos das abas e itens da TAB-DESAT) e o seu modelo de fórmulas
(data/icp/icp_vXYZ_formulas.json), gerados pelos scripts/extrair_icp*.py. A versão do arquivo enviado é reconhecida pelo CONTEÚDO
(a ICP não grava o número da versão em célula nenhuma):
- os nomes dos itens de desativação (coluna A da TAB-DESAT) — a V1.63 trocou os trafos (5kVA - AL/CU, 15kVA 3F - AL/CU…);
- os códigos das linhas que mudaram de uma versão para outra nas abas de estrutura (ex.: CE-3 DER!C15 = 2210005 na V1.63).
Fica a versão com mais acertos; empate → a mais nova. `usar(v)` vale para o mapa (services/icp_mapa) e para o modelo (services/icp_macros)
durante o preenchimento; fora dele vale a versão ATUAL (a que a Neoenergia usa hoje).
"""
import contextvars
import json
import os
from contextlib import contextmanager

import config

VERSOES = ("1.62", "1.63")
ATUAL = "1.63"
_versao = contextvars.ContextVar("icp_versao", default=None)
_MAPAS = {}


def atual() -> str:
    return _versao.get() or ATUAL


@contextmanager
def usar(versao):
    tok = _versao.set(versao)
    try:
        yield versao
    finally:
        _versao.reset(tok)


def arquivo(versao, sufixo="") -> str:
    """Caminho do JSON da versão: arquivo("1.63") → data/icp/icp_v163.json; sufixo "_formulas" → o modelo de fórmulas."""
    return os.path.join(config._get_resource_path(os.path.join("data", "icp")), f"icp_v{versao.replace('.', '')}{sufixo}.json")


def _mapa(versao):
    if versao not in _MAPAS:
        with open(arquivo(versao), encoding="utf-8") as a:
            _MAPAS[versao] = json.load(a)
    return _MAPAS[versao]


def _cod(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v if v is not None else "").strip()


def _assinaturas():
    """Por versão: (nomes da desativação, {(aba, linha 1-based, código)} das linhas de bloco que NÃO são iguais em todas as versões)."""
    linhas = {v: {(b["aba"], i["l"], _cod(i["cod"])) for b in _mapa(v)["blocos"] for i in b["itens"]} for v in VERSOES}
    comuns = set.intersection(*linhas.values())
    return {v: ({x["item"] for x in _mapa(v)["desat"]}, linhas[v] - comuns) for v in VERSOES}


def detectar(ed) -> dict:
    """`ed` = XlsbEditor do arquivo enviado. Devolve {"versao", "exata": bool, "pontos": {versão: fração de acertos}}."""
    try:
        nomes = {str(v).strip() for (_l, _c), v in ed.valores("TAB-DESAT", colunas={0}).items() if isinstance(v, str) and v.strip()}
    except Exception:                                                      # noqa: BLE001 — sem a aba: fica só a parte dos blocos
        nomes = set()
    cache = {}

    def codigo(aba, linha):
        if aba not in cache:
            try:
                cache[aba] = ed.valores(aba, colunas={2}) if aba in ed.abas else {}
            except Exception:                                              # noqa: BLE001
                cache[aba] = {}
        return _cod(cache[aba].get((linha - 1, 2)))

    pontos = {}
    for v, (itens, distintas) in _assinaturas().items():
        total = len(itens) + len(distintas)
        certos = len(itens & nomes) + sum(1 for aba, l, c in distintas if codigo(aba, l) == c)
        pontos[v] = round(certos / total, 4) if total else 0.0
    melhor = max(VERSOES, key=lambda v: (pontos[v], VERSOES.index(v)))
    return {"versao": melhor, "exata": pontos[melhor] >= 0.999, "pontos": pontos}
