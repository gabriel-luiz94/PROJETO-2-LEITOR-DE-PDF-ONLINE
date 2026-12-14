"""
orcacore_mcp.py — Servidor MCP do OrçaCore (TASK-312), para um agente de IA (Claude Desktop, Claude Code ou outro) usar o OrçaCore.

Uso (no mesmo computador e na mesma pasta do OrçaCore):
    pip install -r requirements-mcp.txt
    python orcacore_mcp.py              (stdio: Claude Desktop / Claude Code no mesmo computador)
    python orcacore_mcp.py --http       (HTTP de teste, para o conector do claude.ai por um túnel; escrita ligada)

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


def _argumentos(argv):
    import argparse
    p = argparse.ArgumentParser(description="Servidor MCP do OrçaCore")
    p.add_argument("--http", action="store_true", help="modo HTTP de teste (túnel + conector do claude.ai); escrita ligada")
    p.add_argument("--porta", type=int, default=None, help="porta local do modo HTTP (padrão 8765)")
    p.add_argument("--nova-chave", action="store_true", help="troca a chave secreta do endereço do modo HTTP")
    p.add_argument("--sem-escrita", action="store_true", help="no modo HTTP, deixa as ferramentas de escrita desligadas")
    return p.parse_args(argv)


def main(argv=None):
    args = _argumentos(sys.argv[1:] if argv is None else argv)
    banco = os.environ.get("ORCACORE_MCP_BANCO", "").strip().strip('"')
    if banco:
        if not os.path.isfile(banco):
            sys.exit(f"ORCACORE_MCP_BANCO não encontrado: {banco}")
        import database
        database.DB_PATH = banco                               # o banco do OrçaCore instalado (obras e sessão do usuário)
    if args.http:
        from services.mcp_orcacore import http
        http.rodar(porta=args.porta or http.PORTA_PADRAO, nova_chave=args.nova_chave, escrita=not args.sem_escrita)
        return
    from services.mcp_orcacore.servidor import criar_servidor
    criar_servidor().run("stdio")


if __name__ == "__main__":
    main()
