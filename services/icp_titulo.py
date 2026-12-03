"""services/icp_titulo.py — Lê os campos da ICP a partir do título da obra (TASK-267).

O título do projeto é o que a própria ICP monta na DASHBORD!L7:
    LEFT(ÓRGÃO EXECUTOR; 5) & "-" & SIGLA & " " & ALIMENTADOR/EPS & " " & U|R & " " & PLACA/BARRAMENTO & " " & MUNICÍPIO
    ex.: "OLBV -EXT MT  U PL 1234 RECIFE"   "OOCR -MEL RD  R  CARUARU"
A SIGLA é a do tipo da nota (TIPO DE NOTA E PLANO, colunas A/B) ou, no PLANO DE OBRAS, a do plano (colunas F/G).
Daqui saem área, tipo da nota, plano, alimentador (H18), placa e município; a janela de exportação só pede o que faltar.
O município pode vir abreviado como a ICP o escreve no título («SAO L DA MATA», «JAB GUARARAPES»): volta ao nome completo (TASK-294).
"""
import json
import os
import re
import unicodedata

import config

_DADOS = None


def dados():
    global _DADOS
    if _DADOS is None:
        with open(os.path.join(config._get_resource_path(os.path.join("data", "icp")), "icp_titulo.json"), encoding="utf-8") as a:
            _DADOS = json.load(a)
    return _DADOS


def _n(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def ler_titulo(titulo, municipio=None) -> dict:
    """{area, tipo_nota, plano, alimentador, placa, municipio} encontrados no título (só as chaves achadas). Título fora do formato → {}."""
    d = dados()
    t = re.sub(r"\s+", " ", str(titulo or "")).strip()
    m = re.match(r"^[^-]{1,8}-\s*(.*)$", t)
    if not m:
        return {}
    resto = " " + _n(m.group(1)) + " "
    siglas = [(s, "nota") for s in d.get("siglas_nota", {})] + [(s, "plano") for s in d.get("siglas_plano", {}) if s not in d.get("siglas_nota", {})]
    sigla = next(((s, tipo) for s, tipo in sorted(siglas, key=lambda x: -len(x[0])) if resto.startswith(" " + _n(s) + " ")), None)
    if not sigla:
        return {}
    saida = {}
    if sigla[1] == "nota":
        saida["tipo_nota"] = d["siglas_nota"][sigla[0]]
    else:
        saida["tipo_nota"] = d.get("tipo_com_plano", "PLANO DE OBRAS")
        saida["plano"] = d["siglas_plano"][sigla[0]]
    depois = resto[len(_n(sigla[0])) + 1:]
    m = re.match(r"^\s*(.*?)\s*\b([UR])\b\s*(.*?)\s*$", depois)                # [alimentador] U|R [placa] [município]
    if not m:
        return saida
    if m.group(1):
        saida["alimentador"] = m.group(1)
    saida["area"] = "URBANO" if m.group(2) == "U" else "RURAL"
    cauda = m.group(3)
    # TASK-294: o título da ICP usa o nome ABREVIADO de alguns municípios (Planilha1, coluna C: «SAO L DA MATA»); ele volta ao nome completo
    abrev = {_n(a): _n(c) for a, c in d.get("municipios_abreviados", {}).items()}
    candidatos = sorted({_n(x) for x in d.get("municipios", [])} | set(abrev) | ({_n(municipio)} if municipio else set()), key=len, reverse=True)
    mun = next((c for c in candidatos if c and (cauda == c or cauda.endswith(" " + c))), None)
    if mun:
        saida["municipio"] = abrev.get(mun, mun)
        cauda = cauda[:len(cauda) - len(mun)].strip()
    if cauda:
        saida["placa"] = cauda
    return saida
