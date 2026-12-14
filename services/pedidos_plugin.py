"""
services/pedidos_plugin.py — Pedidos do agente (MCP) para o plugin do nanoCAD (TASK-323).

O agente pede "leia este DWG"; o plugin, que consulta o OrçaCore a cada poucos segundos, pega o pedido do MESMO usuário, abre o desenho no
nanoCAD, lê com o leitor dele (Pernambuco, identificador de cercas, CADSUITE…) e devolve o envelope `.obra`, que vira uma obra nova.
Fila no banco local (tabela `plugin_pedidos`); quando o plugin consultou pela última vez fica em memória.
"""
import json
import threading
import time
from datetime import datetime

import database

ESTADOS = ("pendente", "lendo", "concluido", "erro")
VALIDADE_PENDENTE_S = 15 * 60          # pedido que ninguém pegou em 15 min vence
VALIDADE_LENDO_S = 20 * 60             # leitura que não respondeu em 20 min vira erro
PLUGIN_ATIVO_S = 30                    # o plugin consultou há menos disso = conectado

_vistos = {}
_trava = threading.Lock()


class ErroPedido(Exception):
    pass


def _conn():
    conn = database.get_connection()
    conn.execute("""CREATE TABLE IF NOT EXISTS plugin_pedidos (id INTEGER PRIMARY KEY AUTOINCREMENT, user_id TEXT NOT NULL, projeto TEXT NOT NULL,
                    tipo TEXT NOT NULL, parametros_json TEXT NOT NULL, estado TEXT NOT NULL, resultado_json TEXT,
                    criado_em REAL NOT NULL, atualizado_em REAL NOT NULL)""")
    return conn


def plugin_visto(user_id) -> None:
    with _trava:
        _vistos[str(user_id)] = time.time()


def plugin_ativo(user_id) -> bool:
    with _trava:
        return time.time() - _vistos.get(str(user_id), 0) <= PLUGIN_ATIVO_S


def _vencer(conn):
    agora = time.time()
    conn.execute("UPDATE plugin_pedidos SET estado='erro', resultado_json=?, atualizado_em=? WHERE estado='pendente' AND criado_em < ?",
                 (json.dumps({"mensagem": "Nenhum plugin pegou o pedido a tempo (o nanoCAD estava aberto e conectado?)."}), agora,
                  agora - VALIDADE_PENDENTE_S))
    conn.execute("UPDATE plugin_pedidos SET estado='erro', resultado_json=?, atualizado_em=? WHERE estado='lendo' AND atualizado_em < ?",
                 (json.dumps({"mensagem": "O plugin começou a ler e não respondeu."}), agora, agora - VALIDADE_LENDO_S))


def _linha(r) -> dict:
    return {"id": r[0], "user_id": r[1], "projeto": r[2], "tipo": r[3], "parametros": json.loads(r[4] or "{}"), "estado": r[5],
            "resultado": json.loads(r[6]) if r[6] else None,
            "criado_em": datetime.fromtimestamp(r[7]).isoformat(timespec="seconds"),
            "atualizado_em": datetime.fromtimestamp(r[8]).isoformat(timespec="seconds")}


CAMPOS = "id, user_id, projeto, tipo, parametros_json, estado, resultado_json, criado_em, atualizado_em"


def criar(user_id, projeto: str, parametros: dict, tipo: str = "ler") -> dict:
    conn = _conn()
    try:
        _vencer(conn)
        abertos = conn.execute("SELECT COUNT(*) FROM plugin_pedidos WHERE user_id=? AND estado IN ('pendente','lendo')", (str(user_id),)).fetchone()[0]
        if abertos >= 3:
            raise ErroPedido("Já há pedidos esperando o plugin. Espere terminarem (ver_pedido_plugin).")
        agora = time.time()
        cur = conn.execute("INSERT INTO plugin_pedidos (user_id, projeto, tipo, parametros_json, estado, criado_em, atualizado_em) VALUES (?,?,?,?,?,?,?)",
                           (str(user_id), str(projeto), tipo, json.dumps(parametros, ensure_ascii=False), "pendente", agora, agora))
        conn.commit()
        return obter(cur.lastrowid, user_id, conn)
    finally:
        conn.close()


def obter(pedido_id, user_id, conn=None) -> dict:
    proprio = conn is None
    conn = conn or _conn()
    try:
        if proprio:
            _vencer(conn)
            conn.commit()
        r = conn.execute(f"SELECT {CAMPOS} FROM plugin_pedidos WHERE id=? AND user_id=?", (int(pedido_id), str(user_id))).fetchone()
        if not r:
            raise ErroPedido(f"Pedido {pedido_id} não encontrado.")
        return _linha(r)
    finally:
        if proprio:
            conn.close()


def proximo(user_id) -> dict:
    """O plugin pega o pedido pendente mais antigo do usuário (vira 'lendo'); None se não houver."""
    plugin_visto(user_id)
    conn = _conn()
    try:
        _vencer(conn)
        r = conn.execute(f"SELECT {CAMPOS} FROM plugin_pedidos WHERE user_id=? AND estado='pendente' ORDER BY id LIMIT 1", (str(user_id),)).fetchone()
        if not r:
            conn.commit()
            return None
        cur = conn.execute("UPDATE plugin_pedidos SET estado='lendo', atualizado_em=? WHERE id=? AND estado='pendente'", (time.time(), r[0]))
        conn.commit()
        if cur.rowcount != 1:
            return None
        return obter(r[0], user_id, conn)
    finally:
        conn.close()


def concluir(pedido_id, user_id, resultado: dict, ok: bool) -> dict:
    conn = _conn()
    try:
        r = conn.execute("SELECT estado FROM plugin_pedidos WHERE id=? AND user_id=?", (int(pedido_id), str(user_id))).fetchone()
        if not r:
            raise ErroPedido(f"Pedido {pedido_id} não encontrado.")
        if r[0] != "lendo":
            raise ErroPedido(f"O pedido {pedido_id} não está em leitura (estado: {r[0]}).")
        conn.execute("UPDATE plugin_pedidos SET estado=?, resultado_json=?, atualizado_em=? WHERE id=?",
                     ("concluido" if ok else "erro", json.dumps(resultado, ensure_ascii=False), time.time(), int(pedido_id)))
        conn.commit()
        return obter(pedido_id, user_id, conn)
    finally:
        conn.close()


def gravar_obra_do_plugin(user: dict, pedido: dict, envelope: dict, gravar=None) -> dict:
    """Envelope `.obra` (leitor-obra) do plugin → obra nova do usuário no projeto do pedido. Devolve {obra, nome, cabos, outros}."""
    from services import obras_arquivo
    if gravar is None:
        from routers.obras import gravar_obra as gravar
    projeto = pedido["projeto"]
    if isinstance(envelope, dict):
        envelope = dict(envelope, projeto=projeto)                   # a leitura é do projeto pedido
    pronta = obras_arquivo.validar_importacao(envelope, projeto)
    nome = str(pedido["parametros"].get("nome") or pronta["nome"] or "obra").strip()[:120]
    dados = json.loads(obras_arquivo.dados_json_para_gravar({**pronta["dados"], "totalizadora": pronta["dados"].get("totalizadora", [])}))
    trabalho = envelope.get("projeto_trabalho") if isinstance(envelope.get("projeto_trabalho"), dict) else None
    if trabalho:
        dados["projeto_trabalho"] = trabalho
    obra_id = f"obra_{int(time.time() * 1000)}_{pedido['id']}"
    gravar(user, {"id": obra_id, "nome": nome, "data": datetime.now().strftime("%d/%m/%Y, %H:%M:%S"),
                  "dados_json": json.dumps(dados, ensure_ascii=False), "projeto": projeto, "publica": False, "tipo": "obra"})
    return {"obra": obra_id, "nome": nome, "cabos": len(pronta["dados"]["cabos"]), "outros": len(pronta["dados"]["outros"])}
