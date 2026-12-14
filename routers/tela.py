"""
routers/tela.py (TASK-324) — a obra aberta no Resumo ↔ agente (MCP). Só no OrçaCore instalado (desktop).

    GET  /api/tela/ativo                  a tela deve sincronizar? (desktop)
    POST /api/tela/obra                   a tela publica o que está no Resumo {projeto, nome, sap, dados:{cabos, outros}}
    GET  /api/tela/pendente               alteração do agente a aplicar (ou null)
    POST /api/tela/pendente/{id}/aplicado {ok}
"""
from typing import Any, Dict, Optional

from fastapi import APIRouter, HTTPException, Request
from pydantic import BaseModel

router = APIRouter(prefix="/api/tela", tags=["tela"])


class Publicacao(BaseModel):
    projeto: str = ""
    nome: str = ""
    sap: Optional[Dict[str, Any]] = None
    dados: Dict[str, Any]


class Aplicado(BaseModel):
    ok: bool = True


def _uid(request: Request) -> str:
    u = getattr(request.state, "user", None)
    if not u or not u.get("user_id"):
        raise HTTPException(status_code=401, detail="Não autenticado.")
    return u["user_id"]


def _desktop() -> bool:
    from config import APP_MODE
    return APP_MODE == "desktop"


@router.get("/ativo")
def ativo(request: Request):
    _uid(request)
    return {"sincronizar": _desktop()}


@router.post("/obra")
def publicar(corpo: Publicacao, request: Request):
    from services import tela_obra
    uid = _uid(request)
    if not _desktop():
        return {"ignorado": True}
    try:
        return tela_obra.publicar(uid, corpo.projeto, corpo.nome, corpo.sap or {}, corpo.dados)
    except tela_obra.ErroTela as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.get("/pendente")
def pendente(request: Request):
    from services import tela_obra
    uid = _uid(request)
    if not _desktop():
        return {"pendente": None}
    return {"pendente": tela_obra.pendente(uid)}


@router.post("/pendente/{pendente_id}/aplicado")
def aplicado(pendente_id: int, corpo: Aplicado, request: Request):
    from services import tela_obra
    tela_obra.aplicado(_uid(request), pendente_id, corpo.ok)
    return {"ok": True}
