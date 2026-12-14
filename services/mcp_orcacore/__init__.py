"""
services/mcp_orcacore — Servidor MCP do OrçaCore (TASK-312/313/314).

`nucleo` = as ferramentas como funções Python puras (testáveis, sem a biblioteca `mcp`); `historico` = o desfazer das escritas;
`servidor` = o registro das ferramentas no servidor MCP (importa `mcp` só ali). Nada do resto do OrçaCore importa este pacote.
"""
