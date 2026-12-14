"""
services/mcp_orcacore/http.py — Modo HTTP do servidor MCP, para testar o conector do claude.ai por um túnel (TASK-316).

`python orcacore_mcp.py --http` escuta só em 127.0.0.1 e responde MCP em JSON, sem SSE e sem sessão (funciona com o túnel rápido
da Cloudflare, que não aceita SSE). O endereço leva uma chave secreta no caminho — `/mcp/<chave>` — porque o conector do claude.ai
sem login não manda cabeçalho de autenticação em todas as contas; qualquer outro caminho responde 404. A chave fica num arquivo ao lado
do banco do OrçaCore e pode ser trocada (`--nova-chave`). A escrita vem LIGADA neste modo (pedido do usuário); `--sem-escrita` desliga.
"""
import os
import secrets
import sys

PORTA_PADRAO = 8765
ARQUIVO_CHAVE = "mcp_chave.txt"


def caminho_da_chave() -> str:
    import database
    return os.path.join(os.path.dirname(os.path.abspath(database.DB_PATH)), ARQUIVO_CHAVE)


def chave(nova: bool = False) -> str:
    """A chave do endereço: lida do arquivo; criada (ou trocada, com `nova`) quando não existe. Só letras, números, - e _."""
    cam = caminho_da_chave()
    if not nova and os.path.isfile(cam):
        atual = open(cam, encoding="utf-8").read().strip()
        if len(atual) >= 24 and all(c.isalnum() or c in "-_" for c in atual):
            return atual
    valor = secrets.token_urlsafe(32)
    with open(cam, "w", encoding="utf-8") as f:
        f.write(valor)
    try:
        os.chmod(cam, 0o600)
    except OSError:
        pass
    return valor


def montar_app(servidor, chave_secreta: str):
    """App ASGI: o MCP em /mcp/<chave> (JSON, sem sessão); o host do túnel é aceito (a proteção é a chave no caminho)."""
    from mcp.server.transport_security import TransportSecuritySettings
    return servidor.streamable_http_app(streamable_http_path=f"/mcp/{chave_secreta}", json_response=True, stateless_http=True,
                                        transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False))


def rodar(porta: int = PORTA_PADRAO, nova_chave: bool = False, escrita: bool = True) -> None:
    import uvicorn
    if escrita:
        os.environ["ORCACORE_MCP_ESCRITA"] = "1"
    else:
        os.environ.pop("ORCACORE_MCP_ESCRITA", None)
    from services.mcp_orcacore.servidor import criar_servidor
    k = chave(nova_chave)
    app = montar_app(criar_servidor(), k)
    print("\n".join([
        "Servidor MCP do OrçaCore (modo HTTP de teste)",
        f"  Local:   http://127.0.0.1:{porta}/mcp/{k}",
        f"  Escrita: {'LIGADA' if escrita else 'desligada'}",
        "",
        "Em outra janela, abra o túnel:",
        f"  cloudflared tunnel --url http://127.0.0.1:{porta}",
        "No claude.ai (Customize > Connectors > Add custom connector), sem login, cole:",
        f"  https://<endereço que o cloudflared mostrar>.trycloudflare.com/mcp/{k}",
        "Não compartilhe este endereço: quem tiver a chave usa o OrçaCore como você. Para trocar a chave: --nova-chave.",
        "",
    ]), file=sys.stderr, flush=True)
    uvicorn.run(app, host="127.0.0.1", port=porta, log_level="warning")
