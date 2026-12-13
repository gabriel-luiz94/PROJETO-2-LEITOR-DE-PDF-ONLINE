"""
services/mcp_orcacore/historico.py — Histórico das escritas do agente (TASK-313): antes de cada escrita, a obra inteira (dados_json) é guardada
numa tabela própria (`mcp_historico`, criada aqui, sem mexer no init_db). `desfazer` devolve a obra à versão anterior à última escrita do agente.
Só o dono da obra grava e desfaz; o histórico guarda no máximo LIMITE versões por obra.
"""
from datetime import datetime

LIMITE = 50


def _conn():
    import database
    conn = database.get_connection()
    conn.execute("""CREATE TABLE IF NOT EXISTS mcp_historico (
        id INTEGER PRIMARY KEY AUTOINCREMENT, obra_id TEXT NOT NULL, user_id TEXT, criado_em TEXT NOT NULL,
        descricao TEXT NOT NULL, dados_json TEXT NOT NULL)""")
    return conn


def guardar(obra_id: str, user_id: str, descricao: str, dados_json: str) -> None:
    conn = _conn()
    try:
        conn.execute("INSERT INTO mcp_historico (obra_id, user_id, criado_em, descricao, dados_json) VALUES (?, ?, ?, ?, ?)",
                     (obra_id, user_id, datetime.now().isoformat(timespec="seconds"), descricao, dados_json))
        conn.execute("""DELETE FROM mcp_historico WHERE obra_id = ? AND id NOT IN
                        (SELECT id FROM mcp_historico WHERE obra_id = ? ORDER BY id DESC LIMIT ?)""", (obra_id, obra_id, LIMITE))
        conn.commit()
    finally:
        conn.close()


def ultimo(obra_id: str, user_id: str):
    """(id, descricao, dados_json, criado_em) da última versão guardada pelo usuário, ou None."""
    conn = _conn()
    try:
        return conn.execute("SELECT id, descricao, dados_json, criado_em FROM mcp_historico WHERE obra_id = ? AND user_id IS ? ORDER BY id DESC LIMIT 1",
                            (obra_id, user_id)).fetchone()
    finally:
        conn.close()


def remover(id_: int) -> None:
    conn = _conn()
    try:
        conn.execute("DELETE FROM mcp_historico WHERE id = ?", (id_,))
        conn.commit()
    finally:
        conn.close()


def listar(obra_id: str, user_id: str, limite: int = 10) -> list:
    conn = _conn()
    try:
        return [{"criado_em": r[0], "descricao": r[1]} for r in conn.execute(
            "SELECT criado_em, descricao FROM mcp_historico WHERE obra_id = ? AND user_id IS ? ORDER BY id DESC LIMIT ?", (obra_id, user_id, limite))]
    finally:
        conn.close()
