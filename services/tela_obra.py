"""
services/tela_obra.py — A obra aberta no Resumo, para o agente (MCP) ler e alterar ao vivo (TASK-324).

A tela (static/tela_agente.js, só no OrçaCore instalado) publica a cada mudança as linhas de Cabos e Demais Ativos, o nome e os dados do projeto;
o agente lê essa "obra da tela" (id `tela`) como uma obra salva. Quando o agente altera, a alteração fica PENDENTE e a tela aplica na
próxima consulta (≤ 2 s), com um passo no Ctrl+Z; até lá, as leituras do agente já veem a versão nova. Um registro por usuário (SQLite).
"""
import json
import time

import database

ID = "tela"
TELA_ATIVA_S = 20                      # a tela consultou há menos disso = Resumo aberto
LIMITE_BYTES = 30 * 1024 * 1024


class ErroTela(Exception):
    pass


def _conn():
    conn = database.get_connection()
    conn.execute("""CREATE TABLE IF NOT EXISTS tela_obra (user_id TEXT PRIMARY KEY, projeto TEXT, nome TEXT, sap_json TEXT, dados_json TEXT,
                    versao INTEGER NOT NULL DEFAULT 0, pendente_json TEXT, pendente_id INTEGER NOT NULL DEFAULT 0,
                    visto_em REAL NOT NULL DEFAULT 0, atualizado_em REAL NOT NULL DEFAULT 0)""")
    return conn


def _linha(conn, uid):
    r = conn.execute("SELECT projeto, nome, sap_json, dados_json, versao, pendente_json, pendente_id, visto_em, atualizado_em FROM tela_obra WHERE user_id=?",
                     (str(uid),)).fetchone()
    if not r:
        return None
    return {"projeto": r[0] or "", "nome": r[1] or "", "sap": json.loads(r[2] or "{}"), "dados": json.loads(r[3] or "{}"), "versao": r[4],
            "pendente": json.loads(r[5]) if r[5] else None, "pendente_id": r[6], "visto_em": r[7], "atualizado_em": r[8]}


def _dados_limpos(dados) -> dict:
    if not isinstance(dados, dict) or not isinstance(dados.get("cabos"), list) or not isinstance(dados.get("outros"), list):
        raise ErroTela("Dados da tela inválidos (esperado {cabos: [...], outros: [...]}).")
    return {"cabos": [x for x in dados["cabos"] if isinstance(x, dict)], "outros": [x for x in dados["outros"] if isinstance(x, dict)]}


def publicar(uid, projeto: str, nome: str, sap: dict, dados) -> dict:
    """A tela manda o que está no Resumo. Enquanto há alteração do agente pendente, a tela ainda não a aplicou: o retrato fica para depois."""
    limpos = _dados_limpos(dados)
    texto = json.dumps(limpos, ensure_ascii=False)
    if len(texto.encode("utf-8")) > LIMITE_BYTES:
        raise ErroTela("Obra grande demais para o agente.")
    conn = _conn()
    try:
        atual = _linha(conn, uid)
        agora = time.time()
        if atual and atual["pendente"] is not None:
            conn.execute("UPDATE tela_obra SET visto_em=? WHERE user_id=?", (agora, str(uid)))
            conn.commit()
            return {"versao": atual["versao"], "pendente": True}
        versao = (atual["versao"] if atual else 0) + 1
        conn.execute("""INSERT INTO tela_obra (user_id, projeto, nome, sap_json, dados_json, versao, pendente_json, pendente_id, visto_em, atualizado_em)
                        VALUES (?,?,?,?,?,?,NULL,?,?,?) ON CONFLICT(user_id) DO UPDATE SET projeto=excluded.projeto, nome=excluded.nome,
                        sap_json=excluded.sap_json, dados_json=excluded.dados_json, versao=excluded.versao, visto_em=excluded.visto_em,
                        atualizado_em=excluded.atualizado_em""",
                     (str(uid), str(projeto or ""), str(nome or "")[:120], json.dumps(sap if isinstance(sap, dict) else {}, ensure_ascii=False), texto,
                      versao, atual["pendente_id"] if atual else 0, agora, agora))
        conn.commit()
        return {"versao": versao, "pendente": False}
    finally:
        conn.close()


def pendente(uid):
    """A tela consulta: a alteração do agente a aplicar ({id, dados}) ou None. Também conta como 'Resumo aberto'."""
    conn = _conn()
    try:
        conn.execute("UPDATE tela_obra SET visto_em=? WHERE user_id=?", (time.time(), str(uid)))
        conn.commit()
        atual = _linha(conn, uid)
        if not atual or atual["pendente"] is None:
            return None
        return {"id": atual["pendente_id"], "dados": atual["pendente"]}
    finally:
        conn.close()


def aplicado(uid, pendente_id: int, ok: bool) -> None:
    """A tela aplicou (ok) ou recusou a alteração `pendente_id`. Recusada: o retrato volta a ser o da tela na próxima publicação."""
    conn = _conn()
    try:
        atual = _linha(conn, uid)
        if not atual or atual["pendente_id"] != int(pendente_id):
            return
        conn.execute("UPDATE tela_obra SET pendente_json=NULL, versao=versao+1, atualizado_em=? WHERE user_id=?", (time.time(), str(uid)))
        conn.commit()
    finally:
        conn.close()


def tela_ativa(uid) -> bool:
    conn = _conn()
    try:
        atual = _linha(conn, uid)
        return bool(atual) and time.time() - atual["visto_em"] <= TELA_ATIVA_S
    finally:
        conn.close()


def obra(uid, projeto: str) -> dict:
    """A obra da tela no formato de uma obra salva (id `tela`). ErroTela se o Resumo não está aberto ou está em outro projeto."""
    conn = _conn()
    try:
        atual = _linha(conn, uid)
    finally:
        conn.close()
    if not atual or time.time() - atual["visto_em"] > TELA_ATIVA_S:
        raise ErroTela("O Resumo do OrçaCore não está aberto neste computador (ou não respondeu há mais de 20 s). Abra o Resumo e tente de novo.")
    if str(atual["projeto"]) != str(projeto):
        raise ErroTela(f"O Resumo está no projeto {atual['projeto'] or '(nenhum)'}, não no {projeto}. Troque o projeto na tela ou na conversa.")
    dados = atual["pendente"] if atual["pendente"] is not None else atual["dados"]
    snap = {"cabos": {"bodyId": "body-cabos", "data": dados.get("cabos", [])}, "outros": {"bodyId": "body-outros", "data": dados.get("outros", [])}}
    if atual["sap"]:
        snap["projeto_trabalho"] = {"sap": atual["sap"]}
    return {"id": ID, "nome": atual["nome"] or "(obra aberta na tela)", "projeto": atual["projeto"], "tipo": "obra", "publica": False, "minha": True,
            "data": time.strftime("%d/%m/%Y, %H:%M:%S", time.localtime(atual["atualizado_em"])), "dados_json": json.dumps(snap, ensure_ascii=False),
            "na_tela": True, "aplicando": atual["pendente"] is not None}


def agendar(uid, dados_json: str) -> None:
    """O agente gravou a obra da tela: vira a alteração pendente (a tela aplica em ≤ 2 s)."""
    try:
        snap = json.loads(dados_json) if isinstance(dados_json, str) else dados_json
        dados = _dados_limpos({"cabos": snap["cabos"]["data"], "outros": snap["outros"]["data"]})
    except (KeyError, TypeError, ValueError) as e:
        raise ErroTela(f"Alteração inválida para a tela: {e}")
    conn = _conn()
    try:
        cur = conn.execute("UPDATE tela_obra SET pendente_json=?, pendente_id=pendente_id+1, atualizado_em=? WHERE user_id=?",
                           (json.dumps(dados, ensure_ascii=False), time.time(), str(uid)))
        if cur.rowcount != 1:
            raise ErroTela("O Resumo não está aberto.")
        conn.commit()
    finally:
        conn.close()
