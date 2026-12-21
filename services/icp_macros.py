"""services/icp_macros.py — Reproduz, sem o Excel, o que as macros da ICP gravam na planilha (TASK-267).

Cada método faz o que o botão faz, lido do VBA da ICP V1.62:
- limpar_tudo()   → botão LIMPAR TUDO (Limp_Tudo3): coluna A das abas de estrutura, J da OBSOLETOS, DESAT2!B2:F100 e, pela Limp_Relat_Import, "10."!C:G.
- pesquisa(local) → DASHBORD!C4 + Worksheet_Change → ContratoItem2: apaga B14:D50 e H13:L18, acha o contrato (DASHBORD!B10), cola os itens dele
                    (GRUPO_ITEM, coluna A = contrato, colunas B:E) em B14 e, pela Copiarcontrato2, os serviços do contrato (Planilha3!A:G) em SERV!B2.
- campo(...)      → digitar um campo; DASHBORD!H17 também apaga o H18 (LIMPARH18).
- gerar_lista()   → botão GERAR LISTA (Relat_2_Import): linhas da Mat_Base_2 com QTD (o filtro "não vazio"; a aba esconde o zero) → "10."!C1.
- enviar_odi()    → botão ENVIAR ODI (enviar_ODI3): apaga ODI!C11:H400 e cola "10."!C4:G… em ODI!C11.
- gerar_odd()     → botão Gerar Material da DESAT2 (Macro2): apaga a lista da ODD e cola as linhas da DESAT3 com QTD em ODD!C10.
As duas macros de lista abortam com "Informe o local da obra!" quando DASHBORD!H4 = RECIFE (local não escolhido).

Os valores calculados (contrato, Mat_Base_2, DESAT3…) vêm do calculador de fórmulas (services/icp_formula.py) com o modelo
data/icp/icp_vXYZ_formulas.json da versão do arquivo (scripts/extrair_icp_formulas.py; services/icp_versao). O arquivo é escrito por services/icp_xlsb.py.
O que fica de fora (estado de tela, não de dados): filtros que as macros deixam aplicados, aba selecionada, mensagens.
"""
import json
import os
import re

import config
from services.icp_formula import VAZIO, ErroExcel, Livro, _chave_criterio, col_num
from services.icp_xlsb import XlsbEditor

_MODELO = None


_MODELOS = {}


def carregar_modelo(versao=None):
    """Modelo de fórmulas da versão (TASK-339). `_MODELO` (os testes usam) substitui o modelo de qualquer versão."""
    if _MODELO is not None:
        return _MODELO
    from services import icp_versao
    versao = versao or icp_versao.atual()
    if versao not in _MODELOS:
        with open(icp_versao.arquivo(versao, "_formulas"), encoding="utf-8") as a:
            _MODELOS[versao] = json.load(a)
    return _MODELOS[versao]


def _faixa(texto):
    """"B14:D50" → (l1, c1, l2, c2) 0-based; "A:A" → linhas None."""
    m = re.fullmatch(r"([A-Z]+)(\d+)?(?::([A-Z]+)(\d+)?)?", texto.replace("$", "").upper())
    c1 = col_num(m.group(1))
    c2 = col_num(m.group(3)) if m.group(3) else c1
    l1 = int(m.group(2)) - 1 if m.group(2) else None
    l2 = int(m.group(4)) - 1 if m.group(4) else l1
    return l1, c1, l2, c2


def _vazio(v):
    return v is VAZIO or v == ""


class ICPSimulada:
    def __init__(self, conteudo, modelo=None, versao=None, ed=None):
        self.ed = ed or XlsbEditor(conteudo)
        self.modelo = modelo or carregar_modelo(versao)
        self.livro = Livro(self.modelo["formulas"], self._fonte, dict(self.modelo.get("ultimas", {})))
        self.avisos = []
        self.passos = []

    # ── células
    def _fonte(self, aba):
        if aba not in self.ed.abas:
            return {}
        return {k: (ErroExcel(v[1]) if isinstance(v, tuple) else v) for k, v in self.ed.valores(aba).items()}

    def valor(self, aba, ref):
        l, c = _faixa(ref)[:2]
        return self.livro.valor(aba, l, c)

    def escrever(self, aba, ref, valor):
        """Escreve como o usuário/macro escreveria. Célula com fórmula: não escreve (a ICP protege) e avisa."""
        if self.ed.tem_formula(aba, ref):
            self.avisos.append(f"{aba}!{ref} tem fórmula na ICP e não foi escrita")
            return False
        if isinstance(valor, ErroExcel):
            valor = valor.codigo
        self.ed.escrever(aba, ref, None if _vazio(valor) else valor)
        self.livro.fixar(aba, ref, VAZIO if _vazio(valor) else valor)
        return True

    def limpar(self, aba, faixa):
        """ClearContents: apaga os valores (as fórmulas da faixa — não há na ICP V1.62 — ficariam; aqui são mantidas)."""
        if aba not in self.ed.abas:
            return
        l1, c1, l2, c2 = _faixa(faixa)
        cols = set(range(c1, c2 + 1))
        alvo = set()
        for (r, c), _v in self.ed.valores(aba, ate=l2, colunas=cols).items():
            if (l1 is None or l1 <= r <= l2) and not self.ed.tem_formula(aba, _ref(r, c)):
                alvo.add((r, c))
        caminho = self.ed.abas[aba]
        for (r, c), v in list(self.ed._edicoes.get(caminho, {}).items()):          # o que este preenchimento já escreveu na faixa
            if c in cols and (l1 is None or l1 <= r <= l2) and v is not None:
                alvo.add((r, c))
        for r, c in alvo:
            self.ed.escrever(aba, _ref(r, c), None)
            self.livro.fixar(aba, (r, c), VAZIO)

    def _colar(self, aba, linha0, col0, linhas):
        """PasteSpecial xlPasteValues: cada linha (lista de valores) a partir de (linha0, col0); vazio apaga a célula de destino."""
        for i, vals in enumerate(linhas):
            for j, v in enumerate(vals):
                self.escrever(aba, _ref(linha0 + i, col0 + j), v)

    # ── botões
    def limpar_tudo(self):
        for aba, faixa in self.modelo.get("limpar_tudo", []):
            self.limpar(aba, faixa)
        self.passos.append("LIMPAR TUDO")

    def pesquisa(self, local):
        self.escrever("DASHBORD", "C4", local)
        self.limpar("DASHBORD", "B14:D50")                                    # ContratoItem2
        self.limpar("DASHBORD", "H13:L18")
        self.passos.append(f"PESQUISA = {local}")
        if str(local).strip().upper() == "UNIDADE DE PROJETOS":
            self.limpar("SERV", "B3:R10000")
            return
        contrato = self.valor("DASHBORD", "B10")
        if isinstance(contrato, ErroExcel) or _vazio(contrato):
            self.avisos.append(f"o local '{local}' não tem contrato na ICP (DASHBORD!B10 = {contrato!r}): os contratos não foram preenchidos")
            return
        itens = self._filtrar("GRUPO_ITEM", 1, 0, contrato, com_cabecalho=False)
        self._colar("DASHBORD", 13, 1, itens)
        self.passos.append(f"contrato {_texto(contrato)}: {len(itens)} item(ns) em DASHBORD!B14")
        self._copiar_contrato()

    def _filtrar(self, aba, col_ini, col_filtro, valor, com_cabecalho):
        """Linhas visíveis de um AutoFilter "coluna = valor" (a partir da linha 2), colunas de `col_ini` até a última preenchida à direita na 2ª linha."""
        vals = self.ed.valores(aba)
        if not vals:
            return []
        ultima = max(r for r, _c in vals)
        fim_col = col_ini
        while not _vazio(vals.get((1, fim_col + 1), VAZIO)):                 # End(xlToRight) a partir da 1ª linha de dados
            fim_col += 1
        chave = _chave_criterio(valor)
        saida = [[vals.get((0, c), VAZIO) for c in range(col_ini, fim_col + 1)]] if com_cabecalho else []
        for r in range(1, ultima + 1):
            if _vazio(vals.get((r, col_ini), VAZIO)):
                break                                                          # End(xlDown): para no primeiro vazio
            if _chave_criterio(vals.get((r, col_filtro), VAZIO)) == chave:
                saida.append([vals.get((r, c), VAZIO) for c in range(col_ini, fim_col + 1)])
        return saida

    def _copiar_contrato(self):
        """Copiarcontrato2: serviços do contrato (Planilha3, coluna A = DASHBORD!B14) → SERV!B2 (com o cabeçalho)."""
        self.limpar("SERV", "B3:J10000")
        contrato = self.valor("DASHBORD", "B14")
        if _vazio(contrato) or "Planilha3" not in self.ed.abas:
            return
        servicos = self._filtrar("Planilha3", 0, 0, contrato, com_cabecalho=True)
        servicos = [linha[:7] for linha in servicos]                            # A:G (a coluna G foi a âncora do End(xlDown))
        if len(servicos) > 2116:
            self.avisos.append(f"o contrato tem {len(servicos) - 1} serviços; a tabela Servicos da SERV vai até a linha 2117 (confira no Excel)")
        self._colar("SERV", 1, 1, servicos)
        self.passos.append(f"{len(servicos) - 1} serviço(s) do contrato em SERV")

    def campo(self, aba, ref, valor):
        self.escrever(aba, ref, valor)
        if aba == "DASHBORD" and ref.upper() == "H17":
            self.limpar("DASHBORD", "H18")                                    # LIMPARH18

    def _local_escolhido(self, botao):
        if str(self.valor("DASHBORD", "H4")).strip().upper() == "RECIFE":
            self.avisos.append(f"{botao}: a macro para com \"Informe o local da obra!\" (DASHBORD!C4 sem local)")
            return False
        return True

    def _linhas_filtradas(self, aba):
        """Linhas que o filtro "QTD não vazia" deixa passar (a QTD é a coluna C; a aba não mostra zero): cabeçalho + dados, colunas A:E."""
        f = self.modelo["filtros"][aba]
        cab, fim = f["cabecalho"], f["fim"]
        linhas = [[self.livro.valor(aba, r, c) for c in range(5)] for r in range(0, cab)]
        dados = []
        for r in range(cab, fim):
            q = self.livro.valor(aba, r, 2)
            if _vazio(q) or (isinstance(q, (int, float)) and not isinstance(q, bool) and abs(q) < 1e-12):
                continue
            dados.append([self.livro.valor(aba, r, c) for c in range(5)])
        erros = [l for l in dados if any(isinstance(v, ErroExcel) for v in l)]
        if erros:
            self.avisos.append(f"{aba}: {len(erros)} linha(s) com erro de fórmula na lista (ex.: {[_texto(v) for v in erros[0]]})")
        return linhas, dados

    def gerar_lista(self):
        """GERAR LISTA (Relat_2_Import): Mat_Base_2 filtrada → "10."!C1. Devolve as linhas de dados."""
        if not self._local_escolhido("GERAR LISTA"):
            return []
        cabecalho, dados = self._linhas_filtradas("Mat_Base_2")
        self.limpar("10.", "C1:G2700")                                         # a macro cola as COLUNAS A:E inteiras: o que havia abaixo some (TASK-280)
        self._colar("10.", 0, 2, cabecalho + dados)
        self.passos.append(f"GERAR LISTA: {len(dados)} linha(s)")
        return dados

    def enviar_odi(self):
        """ENVIAR ODI (enviar_ODI3): "10."!C4 até o fim da região → ODI!C11 (depois de apagar ODI!C11:H400)."""
        self.limpar("ODI", "C11:H400")
        linhas = []
        r = 3
        while not _vazio(self.livro.valor("10.", r, 2)):
            linhas.append([self.livro.valor("10.", r, c) for c in range(2, 7)])
            r += 1
        self._colar("ODI", 10, 2, linhas)
        self.passos.append(f"ENVIAR ODI: {len(linhas)} linha(s)")
        return linhas

    def gerar_odd(self):
        """Gerar Material (Macro2): apaga a lista da ODD e cola a DESAT3 filtrada em ODD!C10 (cabeçalho na linha 10)."""
        if not self._local_escolhido("GERAR ODD"):
            return []
        cols = {2, 3, 4, 5, 6}
        ultima = max([r for (r, c) in self.ed.valores("ODD", ate=5000, colunas=cols) if r >= 10] or [10])   # a aba tem ~1 milhão de linhas formatadas
        # TASK-292: `valores` não vê o que ESTE preenchimento já colou (Gerar Material de teste no encaixe da DESAT2, que pode ter dado uma lista mais
        # longa): sem isto o fim dessa lista ficava na aba, solto depois das linhas em branco (SDEMU1008RD da obra 9101578692)
        editadas = self.ed._edicoes.get(self.ed.abas.get("ODD"), {}) if "ODD" in self.ed.abas else {}
        ultima = max([ultima] + [r for (r, c), v in editadas.items() if c in cols and r >= 10 and v is not None])
        self.limpar("ODD", f"C11:G{ultima + 1}")
        cabecalho, dados = self._linhas_filtradas("DESAT3")
        self._colar("ODD", 9, 2, cabecalho[-1:] + dados)
        self.passos.append(f"GERAR ODD: {len(dados)} linha(s)")
        return dados


def _ref(r, c):
    from services.icp_formula import col_letras
    return f"{col_letras(c)}{r + 1}"


def _texto(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, ErroExcel):
        return v.codigo
    return "" if v is VAZIO else str(v)
