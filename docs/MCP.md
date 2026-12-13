# Agente de orçamento via MCP (TASK-312/313/314)

O `orcacore_mcp.py` é um servidor MCP: ele deixa um agente de IA (Claude Desktop, Claude Code ou outro compatível com MCP) usar o OrçaCore
com as mesmas regras da tela — obras salvas, base, vinculação, cálculo, cava em rocha e "Conferir com a ICP". Nada é reescrito: o servidor chama
o código do OrçaCore. O resto do OrçaCore não depende dele (a biblioteca `mcp` fica em `requirements-mcp.txt`, fora do `requirements.txt`).

## Instalar (no computador que tem o OrçaCore)

1. Python 3.11 ou mais novo e o código do OrçaCore nesta pasta (o mesmo repositório).
2. `pip install -r requirements.txt -r requirements-mcp.txt`
3. Entre no OrçaCore pelo menos uma vez neste computador: o agente usa o mesmo usuário (tabela `sessoes`).

## Ligar no Claude Desktop

Edite o `claude_desktop_config.json` do Claude Desktop (no app: *Settings → Developer → Edit Config*) e reinicie o app:

```json
{
  "mcpServers": {
    "orcacore": {
      "command": "python",
      "args": ["C:\\caminho\\do\\OrcaCore\\orcacore_mcp.py"],
      "env": {
        "ORCACORE_MCP_PROJETO": "081",
        "ORCACORE_MCP_EMAIL": "seu.email@empresa.com.br"
      }
    }
  }
}
```

No Claude Code: `claude mcp add orcacore -e ORCACORE_MCP_PROJETO=081 -- python /caminho/orcacore_mcp.py`.

| Variável | Para quê |
| --- | --- |
| `ORCACORE_MCP_PROJETO` | Código do projeto padrão (ex.: `081`). Cada ferramenta aceita `projeto` para trocar. |
| `ORCACORE_MCP_EMAIL` | Qual usuário do OrçaCore, quando mais de um já entrou neste computador. |
| `ORCACORE_MCP_TOKEN` | Alternativa ao e-mail: um token do OrçaCore (o agente age como o dono do token). |
| `ORCACORE_MCP_BANCO` | Caminho do `banco_resumo.db` do OrçaCore instalado (.exe), quando o código roda de outra pasta. |
| `ORCACORE_MCP_ESCRITA` | `1` liga as ferramentas de escrita (etapa 2). Sem ela, o agente só lê. |

## Ferramentas

Leitura (sempre): `listar_obras`, `abrir_obra`, `validar_obra`, `calcular_orcamento`, `detalhar_resultado`, `consultar_ativo`, `prever_cava`,
`comparar_com_icp`, `decisoes_registradas`.

Escrita (com `ORCACORE_MCP_ESCRITA=1`): `adicionar_linhas`, `editar_linha`, `remover_linhas`, `lancar_cava`, `desfazer`, `exportar`.

- Linhas são `C<n>` (Cabos) e `O<n>` (Demais Ativos), como `abrir_obra` mostra.
- No máximo 10 linhas por chamada; só obras do próprio usuário; nunca obra-modelo.
- Antes de cada escrita a obra inteira é guardada (`mcp_historico`); `desfazer` volta uma escrita por vez.
- `exportar` só grava arquivos numa pasta deste computador (relatório .xlsx e, com a ICP, a ICP preenchida .xlsb). Não envia nada.
- O agente nunca altera a base, a vinculação ou a configuração do projeto.

## Manual do agente

`data/mcp/manual_agente.md`: fluxo, convenções, decisões de base já tomadas, diferenças esperadas com a ICP, o que nunca fazer e quando perguntar.
O agente lê pela ferramenta `decisoes_registradas`. Mantenha este arquivo atualizado quando uma decisão nova for tomada.

## Roteiro completo (etapa 3)

O servidor publica o prompt `orcar_obra(obra, municipio, caminho_icp, pasta)`: o agente segue o fluxo inteiro (validar → corrigir o mecânico →
cava → calcular → comparar com a ICP → classificar as diferenças → perguntar as dúvidas → exportar) e para nas dúvidas.

## Ainda não feito

- Servidor remoto (HTTP com login, para usar fora deste computador).
- Rodar o servidor de dentro do `.exe` (hoje precisa do Python e do código-fonte).
- Conjunto das 10 obras de teste e as metas de cada etapa (documento "Agente de orçamento do OrçaCore via MCP").
