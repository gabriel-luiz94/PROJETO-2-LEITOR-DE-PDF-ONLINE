"""
routers/ponte_mcp.py (TASK-328) — ponte do conector MCP no OrçaCore ONLINE (ver services/mcp_orcacore/ponte.py).

    *    /ponte/{chave}/mcp                  o conector do claude.ai (o pedido vai para o computador da chave)
    GET  /ponte/{chave}/pedidos?espera=25    o OrçaCore do computador busca os pedidos (espera longa)
    POST /ponte/{chave}/resposta/{id}        e devolve a resposta

Fora de /api: não usa o login do OrçaCore; a proteção é a chave secreta no caminho (a mesma do modo túnel).
"""
from fastapi import APIRouter, Request
from fastapi.responses import JSONResponse, Response
from fastapi.concurrency import run_in_threadpool

router = APIRouter(prefix="/ponte", tags=["ponte-mcp"])


def _chave_ok(chave: str) -> bool:
    return 24 <= len(chave or "") <= 128 and all(c.isalnum() or c in "-_" for c in chave)


@router.api_route("/{chave}/mcp", methods=["GET", "POST", "DELETE"])
async def mcp(chave: str, request: Request):
    from services.mcp_orcacore.ponte import PONTE
    if not _chave_ok(chave):
        return Response(status_code=404)
    corpo = await request.body()
    r = await run_in_threadpool(PONTE.encaminhar, chave, request.method, dict(request.headers), corpo)
    return Response(content=r["corpo"], status_code=r["status"], media_type=r["cabecalhos"].get("content-type"))


@router.get("/{chave}/pedidos")
async def pedidos(chave: str, espera: float = 25.0):
    from services.mcp_orcacore.ponte import PONTE
    if not _chave_ok(chave):
        return Response(status_code=404)
    return JSONResponse(await run_in_threadpool(PONTE.buscar, chave, espera))


@router.post("/{chave}/resposta/{pedido_id}")
async def resposta(chave: str, pedido_id: str, request: Request):
    from services.mcp_orcacore.ponte import PONTE
    if not _chave_ok(chave):
        return Response(status_code=404)
    d = await request.json()
    PONTE.responder(chave, pedido_id, int(d.get("status") or 200), str(d.get("content_type") or "application/json"), str(d.get("corpo") or ""))
    return {"ok": True}
