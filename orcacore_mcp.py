"""
orcacore_mcp.py — Servidor MCP do OrçaCore (TASK-312), para um agente de IA (Claude Desktop, Claude Code ou outro) usar o OrçaCore.

Uso (no mesmo computador e na mesma pasta do OrçaCore):
    pip install -r requirements-mcp.txt
    python orcacore_mcp.py

Variáveis: ORCACORE_MCP_PROJETO (código do projeto, ex.: 081), ORCACORE_MCP_EMAIL (qual usuário, se houver mais de um),
ORCACORE_MCP_TOKEN (alternativa: token do OrçaCore), ORCACORE_MCP_ESCRITA=1 (liga as ferramentas de escrita),
ORCACORE_MCP_BANCO (o banco_resumo.db do OrçaCore instalado, quando este código roda de outra pasta). Detalhes: docs/MCP.md.
"""
import logging
import os
import sys

os.chdir(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
logging.basicConfig(stream=sys.stderr, level=logging.WARNING)          # stdout é o canal do MCP: nada de log nele


def main():
    banco = os.environ.get("ORCACORE_MCP_BANCO", "").strip().strip('"')
    if banco:
        if not os.path.isfile(banco):
            sys.exit(f"ORCACORE_MCP_BANCO não encontrado: {banco}")
        import database
        database.DB_PATH = banco                               # o banco do OrçaCore instalado (obras e sessão do usuário)
    from services.mcp_orcacore.servidor import criar_servidor
    criar_servidor().run("stdio")


if __name__ == "__main__":
    main()
