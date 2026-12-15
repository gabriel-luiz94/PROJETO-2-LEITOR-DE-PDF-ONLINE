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
`comparar_com_icp`, `decisoes_registradas`, `listar_aprendizados`.

Aprendizado (sempre): `registrar_aprendizado` (cria uma proposta), `decidir_aprendizado` (aprovar, rejeitar, arquivar).

Base de orçamento (sempre, sem gravar): `buscar_na_base` (nome, apelido, descrição, código SAP), `ler_ativo_base` (todas as linhas de um ativo, com a
assinatura), `verificar_ativo` (confere um ativo com parâmetros como seria escrito na obra e mostra o que gera), `propor_mudanca_base` (prévia de uma
mudança ou de um ativo novo: validação igual à importação da base, diff, quem chama o ativo e simulação nas obras do projeto que o usam).

Regras de vínculo (sempre, sem gravar): `ler_regras_vinculo` (Tabela de Estruturas; com `estrutura`, diz qual regra vale para ela) e
`propor_regra_vinculo` (adicionar/alterar/remover uma regra: validação da tela, antes/depois e simulação nas obras que têm a estrutura —
ativos com os parâmetros preenchidos, avisos de vínculo e orçamento).

Vínculo da obra (sempre): `analisar_vinculos` (cabos, pontas, estruturas O<n>/O<n>.<k>, regra, parâmetros recebidos, pendências).

Escrita (com `ORCACORE_MCP_ESCRITA=1`): `ler_desenho_no_plugin` (o plugin do nanoCAD — aberto e conectado com o mesmo usuário — abre o DWG/DXF, lê com o leitor dele, com o identificador de cercas, e a leitura vira uma obra nova já vinculada; `ver_pedido_plugin` acompanha), `vincular` (liga/desliga um cabo às estruturas; substituir, acrescentar, remover), `vincular_automaticamente` (pela geometria do desenho), `criar_obra` (obra nova sua, vazia ou cópia de outra, com até 10 linhas iniciais e o município/bairro), `adicionar_linhas`, `editar_linha`, `remover_linhas`, `lancar_cava`, `desfazer`, `exportar`;
e, **só para administradores**, `publicar_mudanca_base` (grava o ativo na base oficial, local + nuvem, exigindo a assinatura da prévia) e
`desfazer_mudanca_base` (volta à versão anterior; de novo, refaz). Cada publicação vai para o registro de auditoria.
Também só para administradores: `publicar_regra_vinculo` (exige a assinatura da prévia; recusa se a tabela mudou) e `desfazer_regra_vinculo`.

- Linhas são `C<n>` (Cabos) e `O<n>` (Demais Ativos), como `abrir_obra` mostra.
- No máximo 10 linhas por chamada; só obras do próprio usuário; nunca obra-modelo.
- Antes de cada escrita a obra inteira é guardada (`mcp_historico`); `desfazer` volta uma escrita por vez.
- `exportar` só grava arquivos numa pasta deste computador (relatório .xlsx e, com a ICP, a ICP preenchida .xlsb). Não envia nada.
- A base e as regras de vínculo só mudam por `publicar_mudanca_base`/`publicar_regra_vinculo`, depois que o usuário aprova a prévia; o resto da configuração do projeto (cabos, scripts, postes, exportação) o agente não altera.

## Manual do agente, por projeto

- `data/mcp/manual_agente.md`: a parte comum (fluxo, convenções gerais, aprendizado, o que nunca fazer, quando perguntar).
- `data/mcp/projetos/<código>.md`: o que vale só naquele projeto (hoje `081.md`, Neoenergia Pernambuco: escrita dos ativos, decisões de base,
  diferenças esperadas com a ICP). Projeto sem arquivo usa só a parte comum. Para um projeto novo, crie `<código>.md` com seções `## `.

O agente lê tudo pela ferramenta `decisoes_registradas`, que junta a parte comum, o manual do projeto e os aprendizados aprovados do projeto.

## Aprendizado contínuo

Cada decisão nova que o usuário toma durante um orçamento (um código para um par de cabos, uma diferença aceita, uma escrita) o agente registra
como **proposta** do projeto (`registrar_aprendizado`: tema, regra em uma ou duas frases, evidência). A proposta não vale como regra: só depois que
o usuário aprova (`decidir_aprendizado`) ela entra em `decisoes_registradas` e passa a valer nos próximos orçamentos do mesmo projeto.

- Por projeto: o que se aprende no 081 não vale no 229.
- Sem duplicar: o mesmo texto (ignorando acento, caixa e pontuação) proposto de novo devolve o existente.
- Estados: proposta → aprovado ou rejeitado; aprovado → arquivado (deixa de valer, fica no histórico com o motivo).
- O agente só aprova, rejeita ou arquiva quando o usuário pede; a ferramenta é marcada como destrutiva, e os clientes MCP que respeitam essa marca pedem confirmação antes de rodar.
- Fica na tabela `mcp_aprendizado` do banco do OrçaCore deste computador. Quando um aprendizado se firmar, vale passá-lo para o
  `data/mcp/projetos/<código>.md` (e arquivar o aprendizado), para valer em todos os computadores.

## Roteiro completo (etapa 3)

O servidor publica o prompt `orcar_obra(obra, municipio, caminho_icp, pasta)`: o agente segue o fluxo inteiro (validar → corrigir o mecânico →
cava → calcular → comparar com a ICP → classificar as diferenças → perguntar as dúvidas → exportar) e para nas dúvidas.

## Botão «Conectar IA» (OrçaCore instalado) — TASK-317

No OrçaCore desktop, a tela inicial tem o botão **Conectar IA**. Ele faz os passos abaixo sozinho, sem Python nem Prompt de Comando:
1. escolha o **projeto padrão** e se a IA **pode alterar obras** (vem marcado) e clique em **Ligar**;
2. o OrçaCore sobe o servidor MCP só em `127.0.0.1`, com o **usuário logado**, e abre o túnel rápido da Cloudflare. Na primeira vez ele baixa o
   `cloudflared` da release oficial no GitHub e confere o SHA-256 publicado (fica em `ferramentas/`, ao lado do banco). Se o `cloudflared` já estiver
   no PATH (ex.: `winget install Cloudflare.cloudflared`) ou em `ORCACORE_CLOUDFLARED`, usa esse;
3. a tela mostra a **URL para o conector** (`https://….trycloudflare.com/mcp/<chave>`) com o botão Copiar. Cole no claude.ai em
   *Customize → Connectors → Add custom connector*, sem login.

Fechar o OrçaCore ou clicar em **Desligar** encerra o servidor e o túnel. O endereço muda a cada vez que liga; a chave só muda com "Gerar chave nova".
Na versão online (Render) o botão responde "disponível só no OrçaCore instalado".

### Três modos de conexão (TASK-328)

No modal **Conectar IA**, escolha como o claude.ai chega até este computador. As opções ficam salvas (`mcp_conexao.json`, ao lado do banco).

| Modo | Endereço | Precisa de | Atrás de proxy da empresa |
|---|---|---|---|
| **Cloudflare (teste)** | muda a cada vez que liga | nada (o OrçaCore baixa o `cloudflared`) | costuma falhar: o túnel usa a porta 7844, que não passa por proxy HTTP |
| **ngrok** | fixo (domínio da conta grátis, `….ngrok-free.app`) | só a conta grátis e o **authtoken**: o OrçaCore baixa o ngrok (confere a assinatura digital), usa o domínio da conta e guarda tudo | funciona (usa `proxy_url`) |
| **Ponte pelo OrçaCore online** | fixo (`https://<online>/ponte/<chave>/mcp`) | só o endereço do OrçaCore online | funciona (o computador só faz HTTPS de saída) |

- **Proxy:** o campo é opcional. Em branco, vale o proxy que a rede adaptativa escolheu ou o do Windows.
- **Ligar ao abrir o OrçaCore:** religa sozinho ao iniciar, com o último usuário e as mesmas opções. Com ngrok ou ponte, o conector do claude.ai é configurado **uma vez só**.
- **Ponte:** o online guarda os pedidos só em memória e repassa ao computador que está buscando (long polling). Se o computador não buscou nos últimos 70 s, o online responde 503 («o OrçaCore do computador não está conectado»). A primeira chamada pode demorar enquanto o Render acorda; depois disso, a própria busca mantém o online acordado.

## Teste pelo túnel (conector do claude.ai) — TASK-316

Para conversar com o OrçaCore a partir do claude.ai (web, celular ou app), sem servidor na nuvem:

1. **Inicie o servidor em modo HTTP** (no computador do OrçaCore, na pasta do código):
   ```
   python orcacore_mcp.py --http
   ```
   Ele escuta só em `127.0.0.1:8765` (troque com `--porta`), responde em JSON (sem SSE) e mostra o endereço com a **chave secreta**:
   `http://127.0.0.1:8765/mcp/<chave>`. **A escrita vem ligada** neste modo; `--sem-escrita` desliga.
   A chave fica em `mcp_chave.txt`, ao lado do banco do OrçaCore; `--nova-chave` troca (o endereço antigo para de funcionar).
2. **Abra o túnel** em outra janela (precisa do [`cloudflared`](https://developers.cloudflare.com/cloudflare-one/networks/connectors/cloudflare-tunnel/downloads/)):
   ```
   cloudflared tunnel --url http://127.0.0.1:8765
   ```
   Ele mostra um endereço `https://<palavras>.trycloudflare.com`.
3. **No claude.ai**: *Customize → Connectors → Add custom connector*, sem login, com a URL
   `https://<palavras>.trycloudflare.com/mcp/<chave>`. Ligue o conector na conversa e peça, por exemplo, "liste minhas obras do 081".

Cuidados:
- **Quem tem o endereço com a chave usa o OrçaCore como você**, inclusive para escrever. Não compartilhe; se vazar, rode com `--nova-chave`.
- O túnel rápido é de teste: **o endereço muda** sempre que o `cloudflared` reinicia (atualize a URL do conector) e não tem garantia de funcionamento.
- Só funciona com o computador ligado e os dois comandos rodando. Qualquer caminho diferente de `/mcp/<chave>` responde 404.
- O conector vê as obras como estão gravadas no OrçaCore; reabra a obra na tela para ver o que o agente mudou.

## Outros assistentes (MCP é um padrão aberto)

A mesma URL do Conectar IA (`https://….trycloudflare.com/mcp/<chave>`, sem login) serve para:
- **ChatGPT**, no modo desenvolvedor: *Plugins → + → Add custom MCP server*, autenticação "sem autenticação". As ferramentas de escrita pedem confirmação.
- **Gemini CLI** (`settings.json` → `mcpServers: {"orcacore": {"httpUrl": "<URL>"}}`) e outros clientes MCP por HTTP.
- O app do Gemini (Custom apps) hoje só aceita contas pessoais nos EUA.

## Ainda não feito

- Servidor remoto com login (OAuth) e endereço fixo (hoje: túnel rápido de teste com chave no caminho).
- Rodar o servidor de dentro do `.exe` (hoje precisa do Python e do código-fonte).
- Conjunto das 10 obras de teste e as metas de cada etapa (documento "Agente de orçamento do OrçaCore via MCP").


## Obra aberta na tela (TASK-324)

No OrçaCore instalado, o Resumo publica a cada 2 s o que está na tela (Cabos e Demais Ativos, nome e dados do projeto). O agente lê essa obra como `tela`
(`ver_obra_aberta`) e pode alterá-la com as ferramentas de escrita: a alteração aparece na tela em até 2 s, com um passo de Ctrl+Z, e só é gravada quando você
clicar em Salvar. Rotas: `/api/tela/ativo`, `/api/tela/obra`, `/api/tela/pendente`, `/api/tela/pendente/{id}/aplicado` (só fazem efeito no desktop).
