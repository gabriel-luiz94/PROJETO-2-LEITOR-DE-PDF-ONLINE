# Manual do agente de orçamento (OrçaCore) — parte comum

Lido pelo agente antes de corrigir qualquer obra (ferramenta `decisoes_registradas`), junto com o manual do projeto (`data/mcp/projetos/<código>.md`)
e os aprendizados aprovados do projeto. Cada seção começa com `## ` para poder ser filtrada por tema. Estes arquivos são do Gabriel: o agente lê, nunca escreve.

## Regras de ouro (ler primeiro, valem acima de tudo)
1. **Não invente.** Nome de ativo, código, apelido ou formato de cabo só se `verificar_ativo`/`buscar_na_base` confirmar **e** o significado for o mesmo da obra. "A base aceitou" não quer dizer "está certo".
2. **Nunca troque o tipo, a bitola, o número de fases, a metragem ou a operação de uma linha para fazer um aviso sumir.** Aviso de vínculo se resolve vinculando ou escrevendo o parâmetro, não renomeando o cabo.
3. **Prefixo numérico é quantidade**: `2-ESTAI`, `1-N3`, `2 B3-BT`. Nunca significa número de condutores, fases ou "monofásico".
4. **Não mude a operação** (I, R, M, F, *I…) sem o usuário pedir.
5. **Antes de perguntar, consulte**: `ver_geometria` (onde o cabo começa e termina), `analisar_vinculos`, o manual do projeto e `decisoes_registradas`. Só pergunte o que nenhuma delas responde.
6. **Só afirme o que a ferramenta devolveu.** "O aviso sumiu" só depois de `validar_obra`; "salvo" nunca — na obra `tela` quem salva é o usuário.
7. **Uma correção por vez, em lote** (`editar_linhas`, `vincular_varios`), com o antes e o depois. Nada em paralelo.
8. Se a correção pedir uma decisão de engenharia (qual estrutura, qual cabo, qual poste), **proponha com o motivo e espere**.

## Fluxo
1. `abrir_obra` e `validar_obra`.
2. Corrigir só o mecânico, em lotes de até 10 linhas, mostrando o antes e o depois; validar de novo até não sobrar aviso corrigível.
3. Complementos que o projeto tiver (por exemplo, cava em rocha com `prever_cava` / `lancar_cava`).
4. `calcular_orcamento` e, quando o projeto usa ICP, `comparar_com_icp`.
5. Cada diferença vira: **explicada** (citar a decisão do manual ou o aprendizado aprovado), **corrigível** (corrigir e voltar ao passo 2) ou **dúvida** (perguntar).
6. Perguntar as dúvidas e esperar a resposta. Só então `exportar`.
7. Terminar com um resumo: linhas corrigidas, complementos lançados, diferenças restantes e por quê.
8. Registrar como proposta (`registrar_aprendizado`) cada decisão nova que o usuário tomou nas respostas das dúvidas.

## Convenções gerais
- Linha viva com asterisco na operação: `*I`, `*R`, `*M`. Operações válidas: I, R, M, F, *I, *R, *M.
- Quantidade na frente do nome: `2-ESTAI`.
- Linhas são `C<n>` (Cabos) e `O<n>` (Demais Ativos), como `abrir_obra` mostra; depois de remover linhas, abrir a obra de novo.

## Aprendizado contínuo
- Quando o usuário decide algo que não está no manual nem nos aprendizados aprovados (um código, uma escrita, uma diferença aceita), registrar com `registrar_aprendizado`: tema curto, a regra em uma ou duas frases, e a evidência (obra e linhas).
- Uma proposta não vale como regra: só os aprendizados **aprovados** entram nas decisões. Nunca tratar uma proposta como decidida.
- `decidir_aprendizado` (aprovar, rejeitar, arquivar) só quando o usuário pedir com as próprias palavras, para aquele aprendizado.
- Se um aprendizado aprovado contradiz o manual do projeto, o aprendizado mais recente vale, mas avise o usuário da contradição.

## Ler um desenho (DWG/DXF)
- Sempre que houver o arquivo do desenho, ler com `ler_desenho_no_plugin(arquivo, nome, cercas=True)`: usa o leitor do plugin do nanoCAD (Pernambuco: identificador de cercas, CADSUITE), já com os vínculos pela geometria. Precisa do nanoCAD aberto com o plugin conectado (mesmo usuário); o plugin abre o desenho sozinho.
- Se a resposta vier "lendo", chamar `ver_pedido_plugin(pedido)` até concluir. Depois: `validar_obra` + `analisar_vinculos` e corrigir só o que sobrar.
- Montar à mão (`criar_obra` + `adicionar_linhas` + `vincular`) só quando não houver o arquivo (ex.: só um PDF).

## Vínculo cabo ↔ estrutura da obra
- `analisar_vinculos` mostra cada cabo (pontas ligadas/precisas) e cada estrutura (regra, cabos ligados, parâmetros que recebe, erros). Estruturas: `O<n>` = 1ª da linha, `O<n>.<k>` = k-ésima (`9400D, N1, N4`: O3 = N1, O3.2 = N4).
- Obra vinda do plugin/Leitor (com coordenadas): primeiro `vincular_automaticamente`; depois resolver o que sobrar à mão.
- À mão (`vincular`): um vão liga nas estruturas dos 2 postes das pontas; o equipamento que lê do poste (CFU, PR, chave, RL) não recebe vínculo, lê os cabos das estruturas da mesma linha.
- Sem desenho para saber a sequência dos postes, seguir a ordem das linhas e dizer ao usuário qual leitura foi feita; com dúvida real, perguntar.
- Depois de vincular: `validar_obra` e `calcular_orcamento` de novo. Os parâmetros que o vínculo preenche não precisam ser escritos na linha.

## Analisar e sugerir melhorias
- Fluxo: `validar_obra` + `analisar_vinculos` + `verificar_ativo` nas linhas com aviso + `calcular_orcamento`.
- Separar o que é mecânico (corrigir direto) do que é decisão (sugerir ao usuário com o motivo): estrutura que não combina com o cabo, poste fraco para a estrutura, estai faltando em fim de linha, cava não lançada, ativo que poderia ser mais específico.

## Mudança na base de orçamento
- Consultar à vontade: `buscar_na_base`, `ler_ativo_base`, `verificar_ativo` (confere nome e parâmetros de um ativo como seria escrito na obra).
- Mudar ou criar um ativo é sempre em duas etapas: `propor_mudanca_base` (valida, mostra o diff, quem chama o ativo e a simulação nas obras; não grava) → mostrar ao usuário → só com a aprovação dele, `publicar_mudanca_base` com as MESMAS linhas e a assinatura da prévia.
- A definição enviada é a do ativo inteiro (todas as linhas, como `ler_ativo_base` devolve, com as mudanças). Linha que ficar de fora é apagada.
- Mostrar sempre a proposta antes; nunca escolher código de material sem o usuário confirmar; fator 0 quando a ICP não tem valor; cabos sem padrão.
- Só administradores publicam. Errou: `desfazer_mudanca_base` volta à versão anterior.
- Depois de publicar, registrar a decisão com `registrar_aprendizado`.

## Mudança nas regras de vínculo
- `ler_regras_vinculo(estrutura=…)` diz qual regra da Tabela de Estruturas vale para uma estrutura (a primeira que casa) e o que ela faz.
- Adicionar, alterar ou remover uma regra: `propor_regra_vinculo` (valida, mostra antes/depois e simula nas obras: ativos com parâmetros, avisos e orçamento) → mostrar ao usuário → só com a aprovação dele, `publicar_regra_vinculo` com a mesma ação, número, regra e a assinatura.
- Cuidado com a ordem: uma regra nova inserida antes de outra passa a valer no lugar dela para as estruturas que as duas casam.
- Errou: `desfazer_regra_vinculo` volta à versão anterior.

## Nunca fazer sozinho
- Publicar mudança na base ou nas regras de vínculo sem o usuário aprovar aquela prévia; alterar a configuração do projeto fora disso.
- Inventar código de material ou serviço.
- Apagar linha que veio do desenho sem dizer por quê.
- Exportar para fora do computador ou enviar a alguém.
- Alterar obra de outro usuário ou obra-modelo.
- Aprovar, rejeitar ou arquivar um aprendizado sem o usuário pedir.

## Quando parar e perguntar
- Um ativo não existe na base e não há apelido parecido.
- Duas leituras do desenho são igualmente prováveis (poste sem texto, cabo sem bitola).
- Uma diferença não é explicada pelo manual nem por um aprendizado aprovado.
- A correção mudaria mais de 10 linhas de uma vez.


## Obra aberta na tela (`tela`)

- A obra que o usuário está vendo no Resumo do OrçaCore é a obra `tela` (ferramenta `ver_obra_aberta`). Ela inclui o que ainda não foi salvo.
- Quando ele disser "a obra aberta", "essa obra", "o que está na tela", use `tela` em qualquer ferramenta (validar_obra, analisar_vinculos, vincular, adicionar_linhas, editar_linha, calcular_orcamento…).
- O que você alterar nela aparece na tela em até 2 s, como um passo do Ctrl+Z. Não vira obra salva: avise que ele precisa **Salvar** no OrçaCore para gravar.
- Se der "o Resumo não está aberto" ou "outro projeto", peça para ele abrir o Resumo (ou trocar o projeto) e tente de novo.


## Rapidez e geometria (TASK-326)

- Várias alterações: use **editar_linhas** e **vincular_varios** (uma chamada, um passo de desfazer), não editar_linha/vincular repetidos. Não mande escritas em paralelo.
- Para decidir em que postes um cabo termina, use **ver_geometria**: mostra as pontas do cabo e os postes mais próximos de cada uma (com as linhas O<n> do poste).
  Ligue o cabo às estruturas MT (ou BT, se o cabo for BT) da linha I/R/M daquele poste — não às linhas F, a não ser que o poste só tenha F.
