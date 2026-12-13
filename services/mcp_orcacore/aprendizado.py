"""
services/mcp_orcacore/aprendizado.py — Aprendizado contínuo do agente, por projeto (TASK-315).

Cada decisão nova que o usuário toma durante um orçamento vira uma PROPOSTA de aprendizado do projeto (tema, regra, evidência).
Só depois de APROVADA pelo usuário ela entra nas decisões que o agente lê (`decisoes_registradas`), junto com o manual do projeto.
Estados: proposta → aprovado | rejeitado; aprovado → arquivado (deixa de valer, fica no histórico). Tabela própria `mcp_aprendizado`,
criada aqui (o init_db não muda). O texto é guardado como o usuário/agente escreveu; nunca vira código nem altera a base.
"""
import re
import unicodedata
from datetime import datetime

LIMITE_TEMA = 80
LIMITE_TEXTO = 1000
LIMITE_EVIDENCIA = 500
ESTADOS = ("proposta", "aprovado", "rejeitado", "arquivado")
DECISOES = {"aprovar": "aprovado", "rejeitar": "rejeitado", "arquivar": "arquivado"}
TRANSICOES = {"proposta": ("aprovado", "rejeitado"), "aprovado": ("arquivado",), "rejeitado": (), "arquivado": ()}


class ErroAprendizado(ValueError):
    pass


def _conn():
    import database
    conn = database.get_connection()
    conn.execute("""CREATE TABLE IF NOT EXISTS mcp_aprendizado (
        id INTEGER PRIMARY KEY AUTOINCREMENT, projeto TEXT NOT NULL, tema TEXT NOT NULL, texto TEXT NOT NULL, evidencia TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'proposta', autor TEXT, criado_em TEXT NOT NULL, decidido_em TEXT, decidido_por TEXT, motivo TEXT NOT NULL DEFAULT '')""")
    return conn


def _chave(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"[^a-z0-9]+", " ", t).strip()


def _linha(r) -> dict:
    return {"id": r[0], "projeto": r[1], "tema": r[2], "texto": r[3], "evidencia": r[4], "status": r[5], "criado_em": r[7],
            "decidido_em": r[8], "motivo": r[10]}


_COLUNAS = "id, projeto, tema, texto, evidencia, status, autor, criado_em, decidido_em, decidido_por, motivo"


def registrar(projeto: str, tema: str, texto: str, evidencia: str = "", autor: str = None) -> dict:
    """Nova proposta. Mesmo texto (sem acento, caixa e pontuação) já proposto ou aprovado no projeto → devolve o existente, sem duplicar."""
    projeto, tema, texto, evidencia = (str(x or "").strip() for x in (projeto, tema, texto, evidencia))
    if not projeto:
        raise ErroAprendizado("Projeto não informado.")
    if not tema or not texto:
        raise ErroAprendizado("Informe o tema e o texto do aprendizado.")
    if len(tema) > LIMITE_TEMA or len(texto) > LIMITE_TEXTO or len(evidencia) > LIMITE_EVIDENCIA:
        raise ErroAprendizado(f"Tema até {LIMITE_TEMA}, texto até {LIMITE_TEXTO} e evidência até {LIMITE_EVIDENCIA} caracteres.")
    conn = _conn()
    try:
        for r in conn.execute(f"SELECT {_COLUNAS} FROM mcp_aprendizado WHERE projeto = ? AND status IN ('proposta', 'aprovado')", (projeto,)):
            if _chave(r[3]) == _chave(texto):
                return dict(_linha(r), ja_existia=True)
        cur = conn.execute("INSERT INTO mcp_aprendizado (projeto, tema, texto, evidencia, status, autor, criado_em) VALUES (?, ?, ?, ?, 'proposta', ?, ?)",
                           (projeto, tema, texto, evidencia, autor, datetime.now().isoformat(timespec="seconds")))
        conn.commit()
        r = conn.execute(f"SELECT {_COLUNAS} FROM mcp_aprendizado WHERE id = ?", (cur.lastrowid,)).fetchone()
        return dict(_linha(r), ja_existia=False)
    finally:
        conn.close()


def listar(projeto: str, status: str = None, limite: int = 100) -> list:
    if status and status not in ESTADOS:
        raise ErroAprendizado(f"Status: {', '.join(ESTADOS)}.")
    conn = _conn()
    try:
        sql = f"SELECT {_COLUNAS} FROM mcp_aprendizado WHERE projeto = ?" + (" AND status = ?" if status else "") + " ORDER BY id DESC LIMIT ?"
        args = (projeto, status, limite) if status else (projeto, limite)
        return [_linha(r) for r in conn.execute(sql, args)]
    finally:
        conn.close()


def decidir(projeto: str, id_: int, decisao: str, motivo: str = "", por: str = None) -> dict:
    novo = DECISOES.get(str(decisao or "").strip().lower())
    if not novo:
        raise ErroAprendizado("Decisão: aprovar, rejeitar ou arquivar.")
    conn = _conn()
    try:
        r = conn.execute(f"SELECT {_COLUNAS} FROM mcp_aprendizado WHERE id = ? AND projeto = ?", (int(id_), projeto)).fetchone()
        if not r:
            raise ErroAprendizado(f"Aprendizado {id_} não encontrado no projeto {projeto}.")
        if novo not in TRANSICOES[r[5]]:
            raise ErroAprendizado(f"O aprendizado {id_} está '{r[5]}': não pode passar a '{novo}'.")
        conn.execute("UPDATE mcp_aprendizado SET status = ?, decidido_em = ?, decidido_por = ?, motivo = ? WHERE id = ?",
                     (novo, datetime.now().isoformat(timespec="seconds"), por, str(motivo or "").strip()[:LIMITE_EVIDENCIA], int(id_)))
        conn.commit()
        return _linha(conn.execute(f"SELECT {_COLUNAS} FROM mcp_aprendizado WHERE id = ?", (int(id_),)).fetchone())
    finally:
        conn.close()
