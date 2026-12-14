"""
routers/conectar_ia.py (TASK-317) — «Conectar IA»: liga o servidor MCP + túnel da Cloudflare no OrçaCore desktop.

    GET  /api/conectar-ia           estado (disponível? ligado? URL do conector)
    POST /api/conectar-ia/ligar     {projeto, escrita, nova_chave}
    POST /api/conectar-ia/desligar

Só no modo desktop e só com o pacote `mcp` presente (vem no .exe); na versão online responde disponivel=false e recusa ligar.
O pacote `mcp` e services.mcp_orcacore são importados dentro das funções: o resto do OrçaCore não depende deles.
"""
from fastapi import APIRouter, HTTPException, Request
from pydantic import BaseModel

router = APIRouter(prefix="/api/conectar-ia", tags=["conectar-ia"])


class Ligar(BaseModel):
    projeto: str = ""
    escrita: bool = True
    nova_chave: bool = False


def _disponivel() -> tuple:
    from config import APP_MODE
    if APP_MODE != "desktop":
        return False, "Disponível só no OrçaCore instalado no computador."
    try:
        import mcp  # noqa: F401
    except ImportError:
        return False, "Esta instalação não traz o servidor MCP (pacote mcp). Atualize o OrçaCore."
    return True, ""


def _usuario(request: Request) -> dict:
    u = getattr(request.state, "user", None)
    if not u:
        raise HTTPException(status_code=401, detail="Não autenticado.")
    return u


@router.get("")
def estado(request: Request):
    _usuario(request)
    ok, motivo = _disponivel()
    if not ok:
        return {"disponivel": False, "motivo": motivo, "estado": "desligado"}
    from services.mcp_orcacore.conexao import CONEXAO
    return {"disponivel": True, **CONEXAO.status()}


@router.post("/ligar")
def ligar(dados: Ligar, request: Request):
    u = _usuario(request)
    ok, motivo = _disponivel()
    if not ok:
        raise HTTPException(status_code=400, detail=motivo)
    from services.mcp_orcacore.conexao import CONEXAO
    usuario = {"user_id": u.get("sub") or u.get("user_id"), "email": u.get("email") or "", "role": u.get("role") or "viewer"}
    return {"disponivel": True, **CONEXAO.ligar(usuario, dados.projeto.strip(), dados.escrita, dados.nova_chave)}


@router.post("/desligar")
def desligar(request: Request):
    _usuario(request)
    ok, _ = _disponivel()
    if not ok:
        return {"disponivel": False, "estado": "desligado"}
    from services.mcp_orcacore.conexao import CONEXAO
    return {"disponivel": True, **CONEXAO.desligar()}
