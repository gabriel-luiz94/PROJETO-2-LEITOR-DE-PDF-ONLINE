# ESTADO DO PROJETO

> Retrato do estado atual, levantado por leitura do código. Itens listados como problema foram
> **verificados no código**, não inferidos. Nenhuma tarefa futura foi inventada: a seção
> "Próximas tarefas conhecidas" contém apenas o que está marcado como pendente no próprio projeto.

---

## Revisão dirigida do orçamento · TASK-299

O Resumo oferece revisão dos parâmetros de rede com valores compatíveis do ponto e grava tudo em um único passo do histórico. Com filtros ativos, Cabos e Demais Ativos oferecem seleção só das linhas visíveis. A grade da Base de Orçamento reaproveita as linhas idênticas depois de publicar ou desfazer, com recarga completa quando há edições pendentes ou mudança de escopo. No Resultado integrado ao Resumo, a conferência da ICP permite localizar a origem no mapa ou na tabela e apresenta as ocorrências quando há mais de uma. [TASK-299](tasks/TASK-299-06-12-2026.md).

## Edição de ativos em bases grandes · TASK-298

A edição de ativos preserva as vírgulas das chamadas a outros ativos e distingue a vírgula decimal do apelido. A revisão usa uma única avaliação. Simular o cálculo é uma ação opcional. A publicação compara a versão com o Supabase e consulta uma vez o índice do projeto. O recarregamento após publicar usa o banco local atualizado. [TASK-298](tasks/TASK-298-05-12-2026.md).

## Abertura de obras do nanoCAD · TASK-297

Ao usar **Abrir no OrçaCore** no plugin com o aplicativo na página inicial, a janela abre o Resumo com a obra pendente. Se o Resumo já estiver aberto, o aplicativo tenta entregar a obra à página sem recarregá-la. O fluxo tem testes automatizados. A validação no WebView2 com o nanoCAD fica pendente.

## Relatório ODI por seções, parâmetros e nomes · TASK-257

O Relatório ODI sai em seções:
- cabos: MT, BT e reaplicados;
- demais ativos: postes, estruturas MT e BT, equipamentos, aterramento, para-raios e demais.

Dentro de cada seção, LM vem antes de LV. Os parâmetros (entre parênteses) saem do nome e só aparecem numa coluna própria se a opção da janela de exportação estiver marcada. Os nomes podem ser trocados pela tabela ATIVO → NOME do projeto, no Painel Admin. Falta validar as telas no navegador e no desktop.

**Problema conhecido:** `static/vinculacao_regras.js` `normalizarConfig` não preserva `exportacao` (o Python preserva). Salvar a Vinculação pode descartar o perfil de exportação do projeto. [TASK-257](tasks/TASK-257-30-11-2026.md).

## Sugestões de parâmetros pelo poste · TASK-296

A opção global **Usar dados do poste** no Resumo mostra primeiro os valores compatíveis do ponto, inclusive cabos fictícios, e depois as opções da base. Funciona no balão e na dica ao digitar. [TASK-296](tasks/TASK-296-04-12-2026.md).

Os cabeçalhos `@P…` do Resumo usam azul e operação `F`. O botão no primeiro cabeçalho de cada grade seleciona todas as suas linhas, incluindo as ocultas.

Em 2026-12-05, a confirmação com **Enter** passou a devolver o foco ao avançar no balão de parâmetros. As setas e a digitação ficam disponíveis no próximo parâmetro, como ao navegar com **Tab**.

## Nomes dos arquivos exportados no Resultado · TASK-295

O PDF do SAP usa `NOTA_<número>_ORÇAMENTO.pdf`. A exportação da ICP baixa a planilha preenchida e o relatório detalhado separadamente, com o número da nota em ambos. [TASK-295](tasks/TASK-295-04-12-2026.md).

## Exportar Excel com relatório completo e preenchimento da ICP · TASK-256

O Exportar Excel do Resultado tem dois formatos. O Simples gera só ODI e ODD. O Detalhado gera Título (só o cabeçalho), ODI e ODD (SAP), Relatório ODI (total das tabelas Cabos e Demais Ativos como digitadas, LM/LV, reaplicados marcados), Relatório ODD (DESAT2) e Relatório unificado. O servidor refaz o cálculo do pedido da tela para saber de qual ativo veio cada código e diz onde cada ativo entra na ICP V1.62: bloco, célula, fatores da coluna G e lista da DESAT2. Conferido aplicando o relatório na ICP pelo LibreOffice. Falta validar a tela no navegador e o arquivo no Excel do Windows. A ICP ainda soma sozinha alguns itens fora dos blocos (cartucho, transporte). [TASK-256](tasks/TASK-256-30-11-2026.md).

## Conversão visual CADSuite · TASK-255

O OrçaCore empacotado oferece um modo local para converter gráficos de proxies em uma cópia DXF. O plugin 0.18.0 detecta esse recurso no registro do OrçaCore. A validação do executável Windows e do fluxo no nanoCAD está pendente. [TASK-255](tasks/TASK-255-27-11-2026.md).

## Edição pelos cartões do mapa · TASK-223

Os cartões editam as linhas de Cabos e Demais Ativos no Resumo. Cada gravação entra no histórico. Uma alteração que deslocaria uma estrutura vinculada ou criaria incompatibilidade mostra o erro no cartão. [TASK-223](tasks/TASK-223-22-11-2026.md).

## Arraste, seleção e âncoras no mapa · TASK-222

Todos os pontos podem ser arrastados, inclusive os que vieram do CAD. O mapa destaca o cabo na lista, oferece filtros por operação e mostra as âncoras fictícias. Pontos avulsos seguem a numeração dos postes e o painel ficou mais compacto. [TASK-222](tasks/TASK-222-22-11-2026.md).

## Conexão dos vãos no mapa · TASK-221

O clique no mapa conecta o cabo ao ponto. O painel do ponto valida a ligação com a estrutura. Os formulários do mapa consultam as sugestões de ativos e apelidos da base do projeto. [TASK-221](tasks/TASK-221-22-11-2026.md).

## Montagem da obra no mapa · TASK-220

A Vinculação exibe pontos avulsos e cada ponta livre dos cabos. O mapa cria linhas nas tabelas do Resumo e registra cabos fictícios na estrutura. A obra guarda associações explícitas entre a linha avulsa e o poste. [TASK-220](tasks/TASK-220-22-11-2026.md).

## Mapa editável da rede · TASK-219

O mapa inclui postes sem coordenadas e oferece as pontas livres na lateral. As ligações feitas no mapa ou no detalhe do poste escrevem no mesmo vínculo cabo–estrutura. As sugestões em lote exigem referência de poste e passam pelas regras do projeto. A obra guarda a disposição esquemática de postes e cabos. [TASK-219](tasks/TASK-219-22-11-2026.md).

## Montagem manual e entrega incremental do nanoCAD · TASK-218

O plugin 0.14.0 tem leitura por região e editor de anotações. A entrega acrescenta linhas em um passo de histórico do Resumo. A rota e a lógica de adição foram testadas em Linux. A validação no nanoCAD em Windows está pendente. [TASK-218](tasks/TASK-218-22-11-2026.md).

O plugin 0.19.3 acrescenta **Selecionar nota completa** à montagem manual. O comando reaproveita a pré-seleção e reconhece as marcas gráficas da nota. [TASK-051 do plugin](../plugin_nanocad/.ai/tasks/TASK-051-04-12-2026.md).

O plugin 0.19.5 inclui três motores para Pernambuco (081) e edição das anotações lidas por ponto no painel. O modo combinado usa a topologia CADSUITE e confere os materiais no desenho com o Leitor DXF. [TASK-053 do plugin](../plugin_nanocad/.ai/tasks/TASK-053-04-12-2026.md).

O plugin 0.19.4 oferece leitura CADSUITE com fallback pelo perfil, prioriza o desenho quando há divergência e destaca os pontos e cabos lidos. [TASK-052 do plugin](../plugin_nanocad/.ai/tasks/TASK-052-04-12-2026.md).

## Segurança e prazo do Assistente de IA · TASK-217

As chaves OpenAI são limitadas ao destino correspondente, e o JWT do desktop usa segredo persistente por perfil. Servidores exigem segredo próprio. O teste do reserva verifica a ida e a volta da ferramenta, com o DeepSeek usando `deepseek-flash`. O prazo encerra o chat com erro e interrompe o trabalho nos pontos de checagem dos cálculos. A validação com uma chave real do DeepSeek segue pendente. [TASK-217](tasks/TASK-217-21-11-2026.md).

## Pendência na verificação de cache dos scripts

Em `main` (2.7.4), `test_todo_js_da_pasta_static_e_servido_sem_cache` falha porque `/static/comparar_obras.js` responde sem o cabeçalho de cache esperado.

## Pendência na autenticação do servidor

A criação do administrador inicial em `database.py:init_db` ainda pode usar a senha de fábrica, e o login do servidor aceita usuários do SQLite. Instalações expostas precisam de `ADMIN_PASSWORD` próprio no primeiro uso e de uma senha atualizada nas contas já criadas com a configuração padrão.

## Arraste nativo e abertura mais leve · TASK-216

As janelas destacadas usam a barra de título do sistema. PDF, DXF e Excel carregam suas bibliotecas ao primeiro uso. Em Linux, a mediana de três importações isoladas de `app`, sem servidor ou interface, caiu de 146 MiB para 63 MiB. A validação de arraste com dois monitores e a medição de memória da sessão completa seguem pendentes no Windows. [TASK-216](tasks/TASK-216-21-11-2026.md).

## Janelas nativas de Resultado e Base · TASK-215

Resultado e Base abrem em tela inteira e podem ser minimizados, destacados e reencaixados. A nova janela usa o processo e o servidor do OrçaCore já aberto. O Resumo continua com a fila de gravação da obra e envia o novo cálculo à visualização ativa. O protocolo foi exercitado em duas janelas Chromium com ponte simulada. A validação do movimento entre monitores no WebView2 segue pendente. [TASK-215](tasks/TASK-215-21-11-2026.md).

## Largura de Demais Ativos · TASK-214

As linhas ainda fora da área visível ocupam as mesmas colunas do cabeçalho. A grade de Demais Ativos e a de Cabos permanecem alinhadas quando se restaura uma obra grande, se maximiza a janela ou se alternam colunas opcionais. [TASK-214](tasks/TASK-214-21-11-2026.md).

## Área de trabalho do Resumo · TASK-213

A abertura de uma obra pelo nanoCAD revela Cabos e Outros. Localizar uma linha mantém a comparação carregada. A Vinculação pode ficar em uma janela flutuante da mesma sessão. Fluxo validado no Chromium com a abertura local do plugin simulada. Validação no WebView2 do Windows pendente.

## Mapa de vinculação · TASK-202

Grafo implementado no Resumo. O teste em Chromium cobre edição dentro do nó e preservação do zoom. A topologia usa a geometria ou as atribuições do projeto.

## Auditoria visual do nanoCAD

TASK-200 e TASK-028 entregam a fila e os detalhes de conferência. O projeto pode definir a tolerância de metragem na configuração da leitura. A validação visual no CAD está pendente.

## Abertura pelo nanoCAD · TASK-199

A NOTA 9101578729 abre no Resumo em Chromium com 71 linhas de Cabos e 52 de Outros. A confirmação em Windows/WebView2 continua pendente.

## Validação pendente em 19/11/2026

TASK-197 e TASK-198: entrega do .obra à janela desktop, regras do 081 para N3 removido e extração de chamadas MULTILEADER no DXF. Testar com a nota real nas duas versões do nanoCAD.

## Versão

`2.0.0` — `config.py:APP_VERSION`

Branch de trabalho: `claude/beautiful-pasteur-2tdk18`
Último commit analisado: `530d5cc`

---

## Implementado

- [x] [TASK-259](tasks/TASK-259-01-12-2026.md) — OrçaView (CADSuite Web renomeado) dentro do OrçaCore: /orcaview, «Baixar OrçaView», «Visualizador» (Leitor/Resumo), ponte com as regras e o leitor do projeto, enviar a obra ao Resumo. Validação no Windows/celular pendente.
- [x] [TASK-260](tasks/TASK-260-01-12-2026.md) — OrçaView: leitura de PDF mais fiel (largura/cor dos textos, áreas preenchidas como HATCH).
- [x] [TASK-261](tasks/TASK-261-01-12-2026.md) — OrçaView: «Montar projeto» (pontos/cabos, I/R/M e linha viva, do zero ou pela leitura Leitor/RN, cores AuditaLayers, saída .obra). Validação no uso real pendente.
- [x] [TASK-262](tasks/TASK-262-01-12-2026.md) — OrçaView: Montar projeto estilo plugin (só texto; texto + poste/cabo com Enter; cores na hora). Validação no uso real pendente.
- [x] [TASK-263](tasks/TASK-263-01-12-2026.md) — OrçaView: PDF do Visualizador abre perguntando a página; «Ir para o OrçaCore» enche o Resumo com a montagem.
- [x] [TASK-265](tasks/TASK-265-01-12-2026.md) — Cava em rocha: arredondamento para cima (⌈F × índice⌉, máx. F). Desfeito pela TASK-311.
- [x] [TASK-311](tasks/TASK-311-11-12-2026.md) — Cava em rocha igual à ICP (0,1 e trunca); localidade = município dos dados do projeto; Montar Orçamento avisa cava não calculada.
- [x] [TASK-312](tasks/TASK-312-12-12-2026.md) — Agente via MCP, etapas 0 e 1: `orcacore_mcp.py` (stdio) com 9 ferramentas de leitura e o manual do agente. Teste com obras reais pendente.
- [x] [TASK-313](tasks/TASK-313-12-12-2026.md) — Agente via MCP, etapa 2: 6 ferramentas de escrita (com `ORCACORE_MCP_ESCRITA=1`), lotes de até 10 linhas, desfazer.
- [ ] [TASK-314](tasks/TASK-314-12-12-2026.md) — Agente via MCP, etapa 3: prompt `orcar_obra` pronto; servidor remoto e .exe pendentes.
- [x] [TASK-315](tasks/TASK-315-12-12-2026.md) — Agente via MCP: manual por projeto (`data/mcp/projetos/<código>.md`) e aprendizado contínuo por projeto (propostas que só valem depois de aprovadas).
- [x] [TASK-316](tasks/TASK-316-14-12-2026.md) — Agente via MCP: modo HTTP de teste (`--http`, chave no caminho, JSON sem SSE, escrita ligada) para o conector do claude.ai pelo túnel da Cloudflare. Teste real com o claude.ai pendente.
- [x] [TASK-317](tasks/TASK-317-14-12-2026.md) — Botão «Conectar IA» no OrçaCore desktop: liga MCP + túnel da Cloudflare (baixa o cloudflared com SHA-256) e mostra a URL do conector. Testar no .exe real pendente.
- [x] [TASK-318](tasks/TASK-318-14-12-2026.md) — Agente MCP e a base: buscar, ler, verificar ativo, propor (prévia + simulação nas obras) e publicar/desfazer (admin, com assinatura da prévia).
- [x] [TASK-319](tasks/TASK-319-14-12-2026.md) — Agente MCP e as regras de vínculo: ler (qual regra vale para uma estrutura), propor (validação + simulação nas obras), publicar/desfazer (admin).
- [x] [TASK-320](tasks/TASK-320-14-12-2026.md) — Agente MCP: `criar_obra` (vazia ou cópia, linhas iniciais, município).
- [x] [TASK-322](tasks/TASK-322-14-12-2026.md) — Agente MCP: analisar e fazer o vínculo cabo ↔ estrutura (manual e automático).
- [x] [TASK-323](tasks/TASK-323-14-12-2026.md) — Agente MCP lê DWG/DXF com o leitor do plugin do nanoCAD (identificador de cercas) por uma fila de pedidos; plugin 0.19.18. Testar com nanoCAD real pendente.
- [x] [TASK-324](tasks/TASK-324-14-12-2026.md) — Agente MCP vê e altera a obra aberta no Resumo (obra `tela`, sem salvar); as alterações aparecem na tela em até 2 s com Ctrl+Z. Testar no instalado pendente.
- [x] [TASK-326](tasks/TASK-326-14-12-2026.md) — Agente: ver_geometria, editar_linhas/vincular_varios em lote, escritas serializadas, tela sem recálculo (mais rápido).
- [x] [TASK-327](tasks/TASK-327-14-12-2026.md) — Manual do agente robusto: regras de ouro (comum) e manual 081 detalhado (cabos, vínculo, parâmetros, metragem, linha viva).
- [x] [TASK-272](tasks/TASK-272-01-12-2026.md) — OrçaView: aba Suspeitos no Layers (AL) (4 motivos, aceitar/ignorar/todas, aviso antes de enviar). Validação em desenho real do 081 pendente.
- [x] [TASK-273](tasks/TASK-273-01-12-2026.md) — Conferir com a ICP: diferenças estruturadas com os ativos de origem, `POST /conferir-icp`, ICP guardada por projeto (IndexedDB), tabela/CSV no Resultado do orçamento. Medir com a ICP real pendente.
- [x] [TASK-274](tasks/TASK-274-02-12-2026.md) — OrçaView: Ler com o OrçaCore lê a tela (PDF/DXF/DWG) e pergunta Ir para o OrçaCore / Criar .obra; PDF com todas as folhas lado a lado.
- [x] [TASK-275](tasks/TASK-275-02-12-2026.md) — OrçaView: notas de correção, fase 1 (balão com seta, linha, polilinha, retângulo, mão livre; exporta DXF com as notas na layer OC_CORRECAO).
- [x] [TASK-276](tasks/TASK-276-02-12-2026.md) — OrçaView: notas de correção, fase 2 (exporta o PDF original com as notas como anotações; pdf-lib MIT). IMPLEMENTADA.
- [x] [TASK-277](tasks/TASK-277-02-12-2026.md) — OrçaView: Ler com o OrçaCore num PDF (da tela) lê igual ao PDF original: layers de rede pela cor + tabela de folhas no DXF; servidor lê como PDF.
- [x] [TASK-279](tasks/TASK-279-02-12-2026.md) — Conferir com a ICP no modo comparação do Resultado: botão «Comparar no Resultado», referência ICP (ODI=I, ODD=R) com a tolerância da conferência e ativos de origem no tooltip.
- [x] [TASK-258](tasks/TASK-258-01-12-2026.md) — Fase 1 do OrçaView: DWG→DXF no navegador (LibreDWG/WASM em Worker), CloudConvert como reserva. Falta validar com um DWG real do usuário.
- [x] [TASK-254](tasks/TASK-254-27-11-2026.md) — Exibição: mostrar/ocultar grupos, fictícios e comentários na tabela Demais ativos.
- [x] [TASK-255](tasks/TASK-255-27-11-2026.md) — Conversor local para gráficos de proxies CADSuite. Validação no Windows pendente.
- [x] [TASK-253](tasks/TASK-253-26-11-2026.md) — Removendo: verde (ok), laranja (falta parâmetro que decide material/mão de obra), vermelho (ativo fora da base); substitui o azul da TASK-252.
- [x] [TASK-252](tasks/TASK-252-26-11-2026.md) — Removendo (R, *R): azul quando o ativo tem parâmetro determinante e vermelho quando não existe na base.
- [x] [TASK-251](tasks/TASK-251-26-11-2026.md) — Cabos: `3xA1/0(1/0)+1/0` aceito (neutro e condutor extra AWG na mesma família do cabo).
- [x] [TASK-250](tasks/TASK-250-26-11-2026.md) — Montar Orçamento rápido (preparação da base em cache; ≈0,2 s) e avisos só de erro, ativo não encontrado e parâmetro (sem vinculação).
- [x] Plugin 0.16.5/0.16.6 — nanoCAD 5: Salvar/Abrir no OrçaCore sem o «API Logger» (`get_CommandInProgress`); nanoCAD 26: Abrir no OrçaCore em segundo plano, chamadas locais sem proxy ([TASK-039 do plugin](../plugin_nanocad/.ai/tasks/TASK-039-25-11-2026.md)). Aguardando teste nos dois nanoCAD.
- [x] [TASK-249](tasks/TASK-249-24-11-2026.md) — Mapa: parâmetros dos ativos/estruturas das linhas do ponto pelo balão das tabelas (Ctrl+Enter, duplo clique, mouse parado).
- [x] [TASK-248](tasks/TASK-248-24-11-2026.md) — Cava em rocha: parte `cava_rocha` do pacote, botão CAVA EM ROCHA ao lado do MAPA, conta igual à aba CAVA_ROCHA da ICP e lançamento em Outros.
- [x] [TASK-247](tasks/TASK-247-24-11-2026.md) — Validação: R/*R sem aviso de vínculo/parâmetros e fora das cores; F sem aviso de vínculo; cor dos parâmetros na hora.
- [x] [TASK-245](tasks/TASK-245-24-11-2026.md) — Resumo: modal «Transporte de material» (TRANSP/TRANSP_KM igual à aba TRANSPORT da ICP), parte `transporte` do pacote.
- [x] [TASK-246](tasks/TASK-246-24-11-2026.md) — Plugin 0.16.4: Selecionar cabo pelo trecho clicado da polilinha, comprimento usado = medido arredondado, metragem por linha do cabo.
- [x] [TASK-244](tasks/TASK-244-24-11-2026.md) — Mapa/vínculo: estrutura com quantidade inteira vira uma unidade por estrutura («2 FLABIT» = duas).
- [x] [TASK-243](tasks/TASK-243-24-11-2026.md) — Mapa: pré-preenchimento do ativo do cabo (3 → 3x, A35P( → 7,94)-13,8kV, - → 13,8kV).
- [x] [TASK-242](tasks/TASK-242-24-11-2026.md) — Mapa: «Editar» do cabo = formulário do + Cabo; «Editar» da estrutura = linha em «Linhas do ponto».
- [x] [TASK-241](tasks/TASK-241-24-11-2026.md) — Mapa (antigo Vincular cabos) como visualização igual ao Resultado/Base e em outra janela do Windows, sincronizado; Esc só deseleciona.
- [x] Plugin 0.16.3 — modo mapa: tipo do cabo pela cor; coletados marcados na tela com o painel aberto; clique no item = zoom + destaque; Editar, Excluir, Definir poste/cabo ([TASK-038 do plugin](../plugin_nanocad/.ai/tasks/TASK-038-23-11-2026.md)).
- [x] [TASK-240](tasks/TASK-240-24-11-2026.md) — Mapa: cabos do mesmo par de pontos lado a lado, sem sobreposição, espaço mínimo de 9 px em qualquer zoom.
- [x] Plugin 0.16.2 — Selecionar poste/cabo: parágrafo de continuação do mesmo MTEXT junta ao campo de cima; metragem já juntada pela regra não vira campo ([TASK-038 do plugin](../plugin_nanocad/.ai/tasks/TASK-038-23-11-2026.md)).
- [x] [TASK-239](tasks/TASK-239-24-11-2026.md) — DXF: guia pela moldura da anotação, cabo só na rede do seu tipo, marcas de X fora da rede, pacote 081 com ANOTACOES como MT; cartão do cabo com o nome do ponto.
- [x] Plugin 0.16.1 — pontos e cabos do modo mapa listados nas abas do painel do nanoCAD, com ajustar/excluir ([TASK-038 do plugin](../plugin_nanocad/.ai/tasks/TASK-038-23-11-2026.md)).
- [x] [TASK-238](tasks/TASK-238-24-11-2026.md) — Mapa: um ponto só por grupo «@nome» (linhas sem coordenada entram no ponto do grupo); painel lista todas as estruturas, instalando/mantendo em destaque e removendo apagadas.
- [x] [TASK-237](tasks/TASK-237-23-11-2026.md) — Plugin 0.16.0: montagem manual no formato do mapa (Selecionar poste/cabo → campos com operação F/I/\*I/M/\*M/R/\*R; regras de um projeto ou sem regras; cabo inteiro ou trecho).
- [x] [TASK-236](tasks/TASK-236-23-11-2026.md) — PDF vetorial no mapa: rede pela cor, postes nas pontas, escala 1:500/1:1000 estimada pelas metragens dos cabos, tudo em metros.

- [x] [TASK-235](tasks/TASK-235-23-11-2026.md) — Ponto do mapa = «@nome - comentário» + linhas com operação (F fictícia, congelada mas estrutura no vínculo); POSTE vindo da linha F; edição no painel mantendo vínculos; vínculo por clique; conversão do formato antigo. PDF com coordenadas na 2ª etapa.

- [x] [TASK-234](tasks/TASK-234-23-11-2026.md) — Cabo M: o automático liga 1 ponta e a 2ª é sempre manual (`pontasMax`, coluna «Máx. à mão» na Tabela de Cabos); no painel do poste aparece como «Opcional».

- [x] [TASK-233](tasks/TASK-233-23-11-2026.md) — Montagem rápida no mapa: posição aproximada do poste sem bloco, fundo do CAD, pendências com correção a um clique, ímã nas pontas, «Traçar vão», seleção/atalhos. Plugin 0.15.0: bloco livre 1:1 e `_posteAprox` (DLLs geradas; validar no nanoCAD).

- [x] [TASK-232](tasks/TASK-232-23-11-2026.md) — Compilação de um Setup privado com `.env` e banco local. O acesso ao Supabase usa o fluxo desktop. Validação da compilação e instalação em Windows pendente.

- [x] [TASK-231](tasks/TASK-231-23-11-2026.md) — Painel do ponto em duas colunas, edição do poste pelo cadastro e vinculação automática segura durante a montagem.

- [x] [TASK-230](tasks/TASK-230-23-11-2026.md) — Mapa: comentário opcional nos grupos de pontos. Limpar o campo e salvar remove a linha de comentário.

- [x] [TASK-230](tasks/TASK-230-23-11-2026.md) — Script do pacote de entrega: instalador + banco higienizado + .env limpo + Instalar.bat, com conferência (login, base) antes de concluir.

- [x] [TASK-229](tasks/TASK-229-23-11-2026.md) — Mapa: botão «Posições do CAD» e avisos de posição ajustada / 1:500 maior que a janela (verificado: desenho inicial idêntico ao da 2.7.8).

- [x] [TASK-228](tasks/TASK-228-23-11-2026.md) — Mapa: pontas de cabo sem poste seguem o ponto mais perto; «Rearranjar» não deixa mais os pontos longe dos cabos.

- [x] [TASK-227](tasks/TASK-227-22-11-2026.md) — Mapa: nível MT/BT igual ao da lista (o rótulo manda) e diagnóstico de cabos com nível divergente ou sem geometria (filtro «A conferir»).

- [x] [TASK-226](tasks/TASK-226-22-11-2026.md) — Mapa: ponto novo/copiado pede posicionamento com o mouse; copiar ponto e copiar cabo.

- [x] [TASK-225](tasks/TASK-225-22-11-2026.md) — Mapa: pontos estáveis ao adicionar, todo ponto é grupo `@` em Demais Ativos (nome/automático, comentário, congelar/bloquear), «Agrupar pontos» e «Rearranjar» (grade uniforme).

- [x] [TASK-224](tasks/TASK-224-22-11-2026.md) — Mapa de vinculação: escala 1:500 (com indicador e barra de escala), recorte por janela, pan/zoom por quadro; arrastar/mover/zoom ~5–9× mais leve em redes grandes.

- [x] [TASK-207](tasks/TASK-207-20-11-2026.md) — Pernambuco classifica estrutura solta (N3, B2…) como ESTRUTURA (regra ordem 30 no seed; atualiza sozinho se as regras estão intocadas).

- [x] [TASK-206](tasks/TASK-206-20-11-2026.md) — Instalador Windows por usuário, empacotado com o portátil e sincronizado com o autoatualizador.

- [x] [TASK-204](tasks/TASK-204-20-11-2026.md) — Assistente preserva operações e vínculos no Resumo, exige confirmação inclusive nos atalhos e simula o orçamento com a Totalizadora da tela.
- [x] [TASK-205](tasks/TASK-205-20-11-2026.md) — Consulta pelo poste ou vão, paginação das tabelas, skills com revisão por código e teste de ferramenta no provedor reserva. Validação com base de produção e provedor externo pendente.

- [x] **TASK-168** — O programa sempre abre no projeto default (o usuário abre o projeto): `SESSAO_ID`/cookie `gridr_sessao` + `GridRProjeto.reiniciarNoDefault`

- [x] **TASK-167** — Balão dos parâmetros (preenchidos × que faltam) no ativo e cores opcionais (Configurações › Aparência › Avançado), `static/ativo_status.js`

- [x] **TASK-166** — Vinculação por poste (`vincular_por_poste`, Python + JS): obra do plugin abre já vinculada; botão no modal Vinculação; `/api/plugin/conferir` usa o mesmo vínculo. Teste no nanoCAD real: 🟡

- [x] **TASK-165** — Parâmetros de obra `OBRA.*` (`services/obra_params.py`, `data/regionais_pernambuco.json`, `resolver_pedido(..., obra)`), payload `obra` no cálculo, `.obra` guarda `projeto_trabalho.contexto`

- [x] **TASK-164** — Resultado › SAP estilo Excel: seleção por clique/arraste, edição com 2 cliques/F2, coluna `#` não copiável, contador selecionadas/faltam, cópia em blocos de N (padrão 10) com progresso, cópia no formato Excel (CRLF + HTML) com colunas/formato escolhíveis (`orcamento_sap.js`, `resultado_orcamento.html`)

### Extração
- [x] Extração de PDF com texto, página, fonte, tamanho, **cor** e flags (`pdf_service.py`)
- [x] Extração de DXF com TEXT/MTEXT/ATTRIB e entidades dentro de blocos INSERT (`dxf_service.py`)
- [x] Resolução de cor do DXF por hierarquia (true_color → ACI → layer `TXT_RRGGBB` → layer → preto)
- [x] Quebra de MTEXT por parágrafo com herança de cor entre parágrafos e cor local em `{ }`
- [x] Ordenação espacial da saída do DXF (Y decrescente, depois X)
- [x] Importação de REC a partir de PDFs de Orçamento + Lista (`POST /api/importar-rec-pdf`)
- [x] Leitura de arquivo local por caminho, travada para executável (`/extract-local`)
- [x] Trigger de arquivo via WebSocket (`/trigger-file` + `trigger.py`)

### Classificação e regras
- [x] Classificação automática de entidade/operação/ativo por cor, layer e texto, via **motor de
      regras do leitor** orientado a dados (`static/regras_leitor_engine.js`,
      `RegrasLeitorEngine.processarEClassificar`) — substituiu a lógica antes fixa em
      `computeRowLogic`/`updateRowLogic`/`processAtivoFormula`/`autoClassifyEntidade`
      (TASK-006, 2026-09-25). Duas tabelas por projeto (Processamento, Classificação), persistidas
      via Supabase/SQLite. Botão "Regras do Leitor" visualiza as regras do projeto selecionado.
      Ver `.ai/tasks/TASK-006-25-09-2026.md`.
- [x] Edição das regras do leitor pela UI, restrita a usuários `admin` (TASK-007, 2026-09-29):
      formulário estruturado por regra (campos condicionais por modo/fase), reordenação por
      drag-and-drop (reescreve o campo `ordem`, que é o que o motor de fato usa para ordenar — não
      a posição no array/JSON), painel de teste que roda o motor no navegador contra o conjunto de
      regras em edição (ainda não salvas), validação de schema no backend antes de salvar (regex
      compila, campos obrigatórios por modo), histórico de versões com reversão. Rotas de escrita
      (`POST`) exigem role `admin`; leitura continua aberta a qualquer usuário autenticado. Ver
      `.ai/tasks/TASK-007-29-09-2026.md`.
- [x] Reclassificação automática ao sair do campo Ativo quando a entidade está em `0`
- [x] Cálculo de `qtdAtivos` com herança de fase para linhas standalone
- [x] Camada unificada com `baseId` e `origem` (`syncTotalizadora`)
- [x] Motor de regras de conversão (ADIÇÃO/SUBST, fator, arredondamento, val_min/val_max)
- [x] Regras de conversão por projeto, com persistência em nuvem + `localStorage`
- [x] Import/export das regras em CSV

### Cálculo
- [x] Cascata de resolução de ativo em 5 passos com filtro de origem
- [x] Expansão ativo → componente → todos os códigos
- [x] Prioridade de projeto (exato > genérico > fallback), com suporte a `PROJETO_A/PROJETO_B`
- [x] Soma `I`/`R` por `(codigo, mdo)` e ordenação MDO → operação → descrição
- [x] Lista de ativos não encontrados devolvida ao frontend e destacada na UI

### Dados e sincronização
- [x] SQLite com criação idempotente de tabelas e migrações por `ALTER TABLE`
- [x] Seed automático da base técnica a partir de `data/tabela_seed.csv` (2.328 linhas)
- [x] Precedência da base: edições do usuário > master do Supabase > seed
- [x] Download paginado da tabela master do Supabase (`sync_tabela_master`)
- [x] Fallback silencioso para SQLite em obras, RECs e projetos quando o Supabase falha
- [x] Preservação de REC de outro usuário via cópia nomeada
- [x] Obras, RECs e regras de IA (aprendizado do chat) isolados por projeto (coluna/campo
      `projeto`/`projeto_codigo`) — TASK-005, 2026-09-25; regras de IA passaram a sincronizar com
      o Supabase pela primeira vez (antes só existiam no SQLite local de cada instância)
- [x] Backup em JSON (`/api/backup/export`) e diagnóstico (`/api/health`), incluindo desde
      2026-09-18 checagem de configuração e alcançabilidade do Supabase (`supabase_configured`,
      `supabase_reachable`, `usuarios_nuvem_has_rows`) — ver TASK-001

### Autenticação e administração
- [x] Login com JWT (24 h) + refresh token (30 d), bcrypt e fallback offline
- [x] Migração automática de senhas SHA-256 legadas para bcrypt
- [x] Middleware global protegendo `/api/*` com whitelist de rotas públicas
- [x] Painel admin: CRUD de usuários, troca de role, redefinição de senha
- [x] Gestão da tabela master: linha avulsa, upload de CSV, sobrescrita completa
- [x] Audit log das ações administrativas

### IA
- [x] Chat com Gemini e OpenAI/compatíveis, com seleção de modelo
- [x] Prompt de domínio de redes elétricas (`prompt_rede_eletrica.txt`)
- [x] Interpretação da resposta como tabela `COMANDO/ID/AÇÃO/ATIVOS` aplicada às tabelas
- [x] Ações de UI por JSON (`ordenar`, `filtrar`, `limpar_filtros`)
- [x] Regras de aprendizado persistidas (`tabela regras`)
- [x] Validação de contrato das planilhas Cabos e Outros (TASK-011, 2026-09-30): `POST
      /api/validacao/planilhas` (formato, operação, quantidade, duplicidade e, sobre o payload de
      cálculo, ativo ausente da base). Só backend — sem botão/painel ainda (TASK-014). Catálogo em
      `.ai/VALIDACOES.md`.
- [x] Correção assistida por IA (TASK-015, 2026-09-30): propostas antes → depois com aceite por linha, aplicar
      como um passo de histórico; a IA nunca aplica nem altera a operação; proposta que ainda reprova na
      camada 1 é descartada com o motivo.
- [x] Validação na tela e revisão por IA (TASK-014, 2026-09-30): botão **Validar**, opção **Validar ao montar
      orçamento** (radio local, padrão Não), painel de achados (contrato, domínio, base técnica e IA) e diálogo
      "continuar mesmo assim?" quando há erro/aviso. IA opcional, com o prompt salvo do projeto; sua falha nunca
      esconde os achados determinísticos. Falta a correção assistida (TASK-015).
- [x] Regras de domínio da validação (TASK-013, 2026-09-30): 11 regras (CFU/SUPL, CFU-CFUR/EF, trafo/PR15,
      trafo/PR220 com dobro por duas descidas, trafo sem chave não leva elo, P50 total, poste de 10 m em MT,
      estrutura isolada, formato do poste, estrutura SI exige RA2), por projeto com fallback `DEFAULT`, **todas desligadas até o admin ligar**. Editor, histórico e
      teste do rascunho no painel admin; a rota `/api/validacao/planilhas` já as aplica. Sem botão/painel na tela
      de trabalho ainda (TASK-014). Regras novas da semente chegam a quem já tem regras salvas pelo botão "Adicionar regras novas da semente".
- [x] Prompts de validação editáveis pelo admin (TASK-012, 2026-09-30): dois prompts semeados
      (`validar-planilhas`, `corrigir-planilhas`), versão por projeto com fallback `DEFAULT`, histórico e
      reversão, editor no painel admin. Ainda **não são usados** por nenhuma chamada de IA (TASK-014).
- [x] Chave de IA padrão do sistema (TASK-009, 2026-09-30): sem chave digitada, o chat usa
      `GEMINI_API_KEY`/`GOOGLE_API_KEY` (servidor: variável de ambiente; desktop: `.env` ao lado do
      `.exe`). Precedência usuário > salva > padrão; rate-limit por usuário só com a chave padrão;
      `/api/health` expõe `ai_key_source`. Corrigido o bug em que o sentinela `SAVED_IN_BACKEND`
      impedia o uso da variável de ambiente.

### Interface
- [x] Tabelas Cabos e Outros com undo/redo (80 níveis), autocomplete e filtros estilo Excel
- [x] Seleção de células, cópia e colagem em bloco
- [x] Modais geradores: Cabos, Postes e Estruturas, Ramais, Conexões
- [x] Tabela Totalizadora editável com destaque de ativo não encontrado
- [x] Tela de resultado com consolidação, edição manual, salvamento de REC e exportação
- [x] Painel "Resumo da rede" (TASK-008) — 4 contagens em tempo real (postes, rede de média, rede
      de baixa e equipamentos instalando) calculadas a partir das tabelas Cabos/Outros já
      carregadas na tela, sem persistência em banco (`static/resumo.js:calcularResumoRede`)
- [x] Vínculo cabo↔estrutura/poste (TASK-032, 2026-10-03): modal "VINCULAR CABOS" organizado por
      cabo (1 estrutura se operação M/`*M`, 2 se instalando), regras de vinculação por projeto
      (`regras_vinculacao`: tipo de estrutura pelo primeiro dígito do ativo, qtd. de cabos exigida,
      compatibilidade LIVRE/MESMO_TIPO_FASE_OPERACAO — mesmo padrão aberto de `regras_conversao`,
      sem histórico/admin-gate), algoritmo opcional de vinculação automática por proximidade de
      coordenadas (`_x`/`_y`, já existentes no DXF e agora também extraídas do PDF em
      `pdf_service.py`), que nunca sobrescreve vínculo manual. Persiste junto da obra/REC (vínculos
      viajam dentro de `tableStates.cabos.data`/`outros.data`, preservados por `deepClone()` —
      correção necessária, pois havia duas funções `deepClone` com o mesmo nome no arquivo e a
      última sobrescrevia a primeira silenciosamente para todo o escopo). Ver
      `.ai/tasks/TASK-032-02-10-2026.md`.
- [x] Validação de vínculo ausente/incompatível (TASK-033, 2026-10-03): reaproveita o motor de
      validação já existente (`executarValidacao()`/modal `#modal-validacao`) em vez de um painel
      próprio — aviso não bloqueante quando uma estrutura não tem os cabos exigidos por
      `regras_vinculacao`, com uma exceção: vínculo zero é perdoado se existir, em qualquer lugar do
      projeto (não necessariamente vinculado àquela estrutura), algum cabo `M`/`*M` ou ativo
      `RETCA`. Ver `.ai/tasks/TASK-033-02-10-2026.md`.
- [x] Ativo composto de vínculo + Regras de Conversão (TASK-034, 2026-10-03): cada vínculo
      cabo↔estrutura gera um ativo composto `<prefixo_cabo>_<ativo_estrutura>` (ex.: `CAA2_N4`),
      existente só dentro do cálculo da Totalizadora — nunca grava nas tabelas Cabos/Outros.
      Consumível pelas Regras de Conversão (TASK-003) através de uma nova origem `VINCULO` (além de
      `CABOS`/`OUTROS`), com uma diferença de comportamento: composto sem regra correspondente nunca
      aparece na Totalizadora (diferente de `CABOS`/`OUTROS`, que sempre mantêm o item original).
      Ver `.ai/tasks/TASK-034-02-10-2026.md`.

- [x] Barra de pesquisa fixa na Base de Orçamento (TASK-162, 2026-11-13): Ctrl+K foca a barra do topo; saíram o pop-up e a Consulta Rápida. Ver `.ai/tasks/TASK-162-13-11-2026.md`.
- [x] Relatório SAP no formato do ICP (TASK-161, 2026-11-13): PDF único com ODI e ODD, continuação sem cabeçalho, 48 linhas na 1ª página. Ver `.ai/tasks/TASK-161-13-11-2026.md`.
- [x] Etiqueta com estado do automático + fim do alarme falso + leitor de PDF com ODI e ODD juntos (TASK-160, 2026-11-13). O formato de saída no padrão do ICP saiu na TASK-161. Ver `.ai/tasks/TASK-160-13-11-2026.md`.
- [x] Atualização automática com progresso e Cancelar (TASK-159, 2026-11-13): download em segundo plano, `/api/update/status` e `/api/update/cancel`, barra com MB/percentual na tela inicial. Ver `.ai/tasks/TASK-159-13-11-2026.md`.
- [x] Salvar / Salvar como / automático ligado-desligado + rascunho do default (TASK-158, 2026-11-13): botão "Salvar ▾" + chave + etiqueta de estado; projeto aberto vem desligado, novo ligado, default grava rascunho em `rascunhos/`. Ver `.ai/tasks/TASK-158-13-11-2026.md`.
- [x] Comparar por formato + Importar PDFs SAP (TASK-157, 2026-11-13): Comparar com REC/.obra/PDFs PB/PDF SAP; Importar PDFs PB|SAP; leitura do PDF SAP em `services/importar_sap_pdf.py`. Ver `.ai/tasks/TASK-157-13-11-2026.md`.
- [x] Novo nome OrçaCore (TASK-156, 2026-11-13): GridR → OrçaCore (logo mantido); arquivos `OrcaCore.exe`/`%APPDATA%\OrcaCore`; Release com cópias `GridR.exe` e `Leitor_Projetos.exe`. Ver `.ai/tasks/TASK-156-13-11-2026.md`.
- [x] Colar SAP (TASK-155, 2026-11-13): botão que preenche nome/número do projeto e o cabeçalho do SAP com o JSON do Atlas (projeto, caixinha do SAP e relatório PDF). Ver `.ai/tasks/TASK-155-13-11-2026.md`.
- [x] Projeto de trabalho (TASK-154, 2026-11-13): menu 📁 Projeto no aplicativo desktop (Novo/Abrir/Propriedades/Voltar ao default); `.obra` numa pasta com gravação automática (nome, número de obra, SAP, Resumo, Resultado); Abrir/Mesclar/Sobrescrever; REC confirma o número; relatórios na pasta do projeto. Ver `.ai/tasks/TASK-154-13-11-2026.md`.
- [x] Usabilidade e design (TASK-153, 2026-11-12): telas abrem com estilo sem internet (`tailwind_local.css`,
      `static/fontes/`, `tema.css`); hierarquia de botões na Base de Orçamento e no Resultado; menus "Mais ▾" e
      "Exibição ▾" no Resumo; foco do teclado visível; rodapé fora do conteúdo. Ver `.ai/tasks/TASK-153-12-11-2026.md`.

### Empacotamento e deploy
- [x] Modo desktop com janela nativa (pywebview) e fallback para navegador
- [x] Modo servidor headless
- [x] Build PyInstaller (`build.bat`)
- [x] Serviço de auto-update para desktop (`auto_updater.py` + `/api/update/*`)
- [x] Workflows do GitHub Actions para Fly.io e Cloudflare Pages

---

### Plugin nanoCAD (subproduto `plugin_nanocad/`, TASK-103)
- [x] Subproduto com `.ai` próprio (`plugin_nanocad/.ai/`: requisitos, estado, arquitetura, regras, decisões, tarefas)
- [x] Plugin C# para o nanoCAD 26 (DLL pronta em `plugin_nanocad/appload/nanoCAD26/`) e `build_nanocad5.bat` para o nanoCAD 5:
      lê o desenho (layer + cor, mesmas regras de `data/`), numera postes/vãos, vincula cabo ⇄ estrutura e grava
      `<desenho>.obra.json` — **aguardando teste no nanoCAD** pelo usuário (`plugin_nanocad/.ai/STATE.md`)
- [x] Importar/exportar obra (`services/obras_arquivo.py`) mantém o vínculo e a geometria das linhas (`CAMPOS_VINCULO`:
      `vinculoEstruturas`, `textoOriginal`, `_x/_y/_geo/_geoTipo/_poste`, fictícios, fases/tensão/nível) — antes eram descartados
- [x] Teste de contrato `tests/test_plugin_nanocad_contrato.py` (exemplo gerado pelo plugin → API → vínculo igual ao da aplicação)
- [x] API do plugin (TASK-104, `routers/plugin_cad.py`): `/api/plugin/versao`, `/api/plugin/regras`, `/api/plugin/conferir` — regras e base de orçamento
      ao vivo no plugin; ativos fora da base apontados por linha (mesmo caminho do modo autônomo)
- [x] "Abrir na aplicação" (TASK-106): `POST /api/plugin/obra` + Resumo abre `/resumo?obra=…` + login volta ao link (`?next=`)
- [x] Atualização automática do plugin (TASK-130): `/api/plugin/atualizacao` (+ `/arquivo`), públicas, DLL do repositório conferida pelo SHA-256
- [x] O programa traz o plugin (TASK-131): instala nanoCAD 26 e 5 em `%APPDATA%\OrcamentoNanoCAD\plugin`, botão "Plugin nanoCAD"; projetos e configuração de leitura do plugin guardados na aplicação (`plugin_leitura_config`)
- [x] Plugin integrado ao projeto de trabalho (TASK-163): o plugin grava `<desenho>.obra`, o OrçaCore abre/preserva a `cad`; sem gravação no banco
- [x] TASK-210: a análise local de equipamentos com geometria usa o índice espacial. Se uma aba falha, o modal mantém os controles para voltar ao Resumo.
- [x] TASK-209: entrega de obras grandes pela API local e busca indexada de postes. Validado em Chromium com uma obra sintética de 28 MB. Aceite no WebView2 e nanoCAD aguarda validação no Windows.
- [ ] Modo autônomo achar o `.obra.json` e gravar o resultado na pasta do desenho (plugin RQ-40/41)

---

## Em desenvolvimento / escrito mas não conectado

- [ ] **Fila de operações offline** — `services/offline_queue.py` está completo (tabela `sync_log`,
      replay a cada 30 s, tratamento de chave duplicada), mas `start_offline_queue_worker()` e
      `enqueue_operation()` **não são chamados em lugar nenhum**. A tabela `sync_log` nunca é
      alimentada.
- [ ] **Sincronização em tempo real** — `services/realtime_sync.py` está escrito
      (listener do Supabase Realtime → SQLite → WebSocket), mas `start_realtime_sync()`
      **nunca é chamado**.
- [ ] **Embeddings das regras de aprendizado** — a coluna `regras.embedding` existe e é criada por
      migração, mas é sempre gravada como `NULL` (`regras.py:28`). Não há busca semântica.
- [ ] **Botão "LINHA VIVA"** — presente em `resumo.html:592` com `title="Função futura"`,
      sem handler.
- [ ] **`scripts/release.py`** — o `push_to_cloud()` está com o corpo comentado; só imprime
      mensagens. A publicação da versão na nuvem não acontece de fato.

---

## Próximas tarefas conhecidas

Apenas o que está explicitamente marcado como pendente no próprio projeto:

- [x] **TASK-170** (pedido de 2026-11-15): vinculação — nível do cabo fictício, `lados: DERIVACAO` (SDBIT/SDBIM), `cabos_vaos` (IBIT/IBIM) e `define` (PARA_RAIO `tipo=RL` e variante do ATRINT_EQ pelo cabo do poste quando a linha tem RL). Em PLANEJAMENTO. Ver `.ai/tasks/TASK-170-15-11-2026.md`. — **concluída em 15/11/2026**
- [x] **TASK-171** (pedido de 2026-11-15): estrutura fictícia do cabo sugere os componentes avulsos (alças, conectores) da base, com botão para adicionar à tabela Outros. Em PLANEJAMENTO. Ver `.ai/tasks/TASK-171-15-11-2026.md`. — **concluída em 15/11/2026**
- [x] **TASK-173** (pedido de 2026-11-15, ADR-007): dicionário de cabos por projeto (notação, nível, seção, ordem do "maior"). CONCLUÍDA: novo `services/dicionario_cabos.py` + `static/dicionario_cabos.js` (paridade), `dicionario_cabos` na configuração da vinculação, aba "Dicionário de cabos" com "Testar um texto", dicionário do 081 em `data/pacotes/081/dicionario_cabos.json`. Teste: `tests/test_dicionario_cabos_173.py`. Ver `.ai/tasks/TASK-173-15-11-2026.md`.
- [x] **TASK-174** (pedido de 2026-11-15, ADR-007): convenção de postes por projeto (tipos, formatos, compacto). CONCLUÍDA: novo `services/convencao_postes.py` + `static/convencao_postes.js` (paridade), tabela `postes` na configuração da vinculação (`ctx.convencao_postes` em `anotacao_outros`), aba "Postes" com "Testar um nome", padrão de Pernambuco em `data/pacotes/081/postes.json`. Teste: `tests/test_convencao_postes_174.py`. Ver `.ai/tasks/TASK-174-15-11-2026.md`.
- [x] **TASK-175** (pedido de 2026-11-15, ADR-007): leitura do DXF configurável por projeto (layers e cores de rede, mesmos campos do plugin). CONCLUÍDA: novo `services/leitura_desenho.py`; `dxf_geometria`/`extract_dxf_content`/`/upload` (`?projeto=`) usam a configuração de leitura do projeto; campos novos `cor_mt`, `cor_bt`, `regra` em `/api/plugin/leitura` (+ `POST /api/plugin/leitura/testar`); aba "Desenho" com "Testar". Padrão de Pernambuco em `data/pacotes/081/leitura_desenho.json`. Teste: `tests/test_leitura_desenho_175.py`. Ver `.ai/tasks/TASK-175-15-11-2026.md`.
- [x] **TASK-176** (pedido de 2026-11-15, ADR-007): perfil de exportação por projeto (cabeçalho, centros, layout PDF/XLSX, .rec). CONCLUÍDA: novo `services/perfil_exportacao.py` + `static/perfil_exportacao.js` (paridade), `exportacao` na configuração da vinculação; PDF, XLSX, visão SAP, diálogo do relatório, `.obra` (chaves do cabeçalho) e `OBRA.*` seguem o perfil; aba "Exportação" com pré-visualização. Padrão de Neoenergia em `data/pacotes/081/exportacao.json`. Teste: `tests/test_perfil_exportacao_176.py` (compara com a saída gravada antes da mudança). Ver `.ai/tasks/TASK-176-15-11-2026.md`.
- [x] **TASK-177** (pedido de 2026-11-15, ADR-007): pacote de projeto: exportar/importar tudo num arquivo; fim dos casos especiais "081"/"PERNAMBUCO". CONCLUÍDA: novo `services/pacote_projeto.py` (formato `.zip` com `manifest.json`, prévia por parte e aplicação), `routers/pacote.py` (`/api/pacote/…`), aba "Pacote" no modal Vinculação, pacotes de partida em `data/pacotes/<id>/manifest.json` (081 e rondônia); fim dos `if "081"`/`PERNAMBUCO` em `services`/`routers`. Teste: `tests/test_pacote_projeto_177.py`. Ver `.ai/tasks/TASK-177-15-11-2026.md`.
- [x] **TASK-178** (pedido de 2026-11-15, ADR-007): casos de referência por projeto: conferência automática da base na importação. CONCLUÍDA: novo `services/casos_referencia.py` + `routers/casos.py` (`/api/casos`), tabela `casos_referencia` (SQLite; Supabase em `scripts/schema_supabase.sql`), parte `casos` no pacote de projeto, botão "Guardar como caso de referência" no Resultado e aba "Casos" (conferir base/CSV, mudança esperada). Teste: `tests/test_casos_referencia_178.py`. Ver `.ai/tasks/TASK-178-15-11-2026.md`.
- [x] **TASK-179** (pedido de 2026-11-15, ADR-007): guia e pacote de exemplo para quem cria base nova; ficha em português; aviso de item de equipamento no grupo geral. CONCLUÍDA: novo `docs/base_guia.md` (guia curto, do simples ao avançado, com armadilhas e a tabela de códigos B-001…B-013), pacote de exemplo `data/pacotes/exemplo/` (base de 20 linhas, vinculação e 5 casos; entra pela aba Pacote → "Começar de um pacote pronto"), frase em português por linha na ficha da base (`static/base_explica.js`), códigos do validador (`com_codigo`) e aviso B-013 (equipamento no grupo geral). Teste: `tests/test_guia_base_179.py`. Ver `.ai/tasks/TASK-179-15-11-2026.md`.
- [x] **TASK-180** (pedido de 2026-11-15): "Montar Orçamento" sempre recalcula com a base atual (hoje restaura o resultado gravado no projeto quando o payload é igual, mesmo com base nova); o resultado gravado só volta ao abrir um `.obra` na tela do Resultado. CONCLUÍDA: `projeto.js` (`resultadoEditado`, `aoAbrirProjeto`, `pararAcompanharResultado`, notificação só no modo Abrir) e `resultado_orcamento.html` (`mostrarResultadoDoProjeto`; log avisa quando recalcular substitui edições manuais; formato do `.obra` igual). Teste: `tests/test_resultado_recalcula_180.py`. Ver `.ai/tasks/TASK-180-15-11-2026.md`.
- [x] **TASK-196** (pedido de 2026-11-19): congelar/bloquear a linha do grupo age em todas as linhas dele. CONCLUÍDA — ver `.ai/CHANGELOG.md` (TASK-196).
- [x] **TASK-195** (pedido de 2026-11-19): grupos de linhas `@P1` em Outros e Cabos (Enter = membro no fim, Shift+Enter = solta abaixo, menu Grupo ▸, recolher +/−, mover Alt+↑/↓) e menu de contexto que não corta mais nas linhas de baixo. CONCLUÍDA — ver `.ai/tasks/TASK-195-19-11-2026.md`.
- [x] **TASK-194** (pedido de 2026-11-19): balão de parâmetros grava também com quantidade no ativo («6 CON»); vírgula decimal não separa itens. CONCLUÍDA — ver `.ai/CHANGELOG.md` (TASK-194).
- [x] **TASK-193** (pedido de 2026-11-19): desktop abre direto com «Lembrar de mim» (a abertura não apaga mais a sessão) e escolher arquivo mostra «Abrindo…» na hora e traz os bytes por HTTP local, sem base64 pela ponte. CONCLUÍDA — ver `.ai/CHANGELOG.md` (TASK-193).
- [x] **TASK-192** (pedido de 2026-11-19): Resumo da rede (postes, média, baixa, equipamentos) correto em Pernambuco — poste compacto reconhecido pela convenção do projeto e linha viva (`*I`) contada. CONCLUÍDA — ver `.ai/CHANGELOG.md` (TASK-192).
- [x] **TASK-191** (pedido de 2026-11-19): assistente de IA com ferramentas (buscar ativo, ler tabela, propor alterações com plano e confirmação, totalizar, calcular orçamento, obras) e skills editáveis por projeto (`data/skills`), com gerador do catálogo de ativos a partir da Base de Orçamento. CONCLUÍDA — ver `.ai/tasks/TASK-191-19-11-2026.md`.
- [x] **TASK-188** (pedido de 2026-11-19): Leitor — vizinhança por posição no desenho (`geometrica`/`raio`/`posicao`) para o comprimento dos cabos, `+N` no rótulo e JSON de regras ajustado para o projeto Pernambuco (081). CONCLUÍDA — ver `.ai/tasks/TASK-188-19-11-2026.md`.
- [x] **TASK-186** (pedido de 2026-11-18): «Ocultar parâmetros» com campo só de nomes (parâmetros presos a cada item), balão interativo dos ativos/parâmetros (Ctrl+Enter, duplo clique, mouse parado, `(`) e Tab Operação → Ativo → Operação da linha de baixo. CONCLUÍDA — ver `.ai/tasks/TASK-186-18-11-2026.md`.
- [x] **TASK-185** (pedido de 2026-11-18): modal de vinculação e tabelas do Resumo fluidos com 400+ linhas (lista virtualizada, análise memoizada, hidratação das linhas, sem `backdrop-filter`), uma linha por poste/cabo no modal e nova aba «Cabos ⇄ Postes» (`vinculoPostes` + algoritmo por poste). CONCLUÍDA — ver `.ai/tasks/TASK-185-18-11-2026.md`.
- [ ] **TASK-181** (pedido de 2026-11-18): seletor de parâmetros em Outros — ↑↓ escolhem o parâmetro, ←→ o valor, valor entra pelo nome (`PR(cabo2=S04)`), Esc desfaz, `(` já escreve `()` (corrige o bug que come a vírgula em `RL, PR, ATRINT`), mostra de onde vem cada valor. Em PLANEJAMENTO. Ver `.ai/tasks/TASK-181-18-11-2026.md`.
- [ ] **TASK-182** (pedido de 2026-11-18): Resumo — congelar/bloquear/comentário passam a marcar o projeto como alterado (hoje somem ao reabrir com salvamento automático), ativo começando com `#` vira comentário, operação digitada com validação (I, *I, R, *R, M, *M). Em PLANEJAMENTO. Ver `.ai/tasks/TASK-182-18-11-2026.md`.
- [x] **TASK-172** (pedido de 2026-11-15): validador da base — padrões `%X%` × `%Y%` só "podem valer juntos" se um texto contém o outro; avisos de sobreposição agrupados por ativo na tela (2064 → 128 avisos, 5 resumos). Em PLANEJAMENTO. Ver `.ai/tasks/TASK-172-15-11-2026.md`. — **concluída em 15/11/2026**
- [x] **TASK-169** (pedido de 2026-11-15): equipamentos (RL, RL_REAP, CFU, PARA_RAIO, CHAVE_FACA, LACO_BT) herdam `cabo`/`cabo2` dos cabos do poste sem ocupar pontas (`ocupa: false`, `herda: POSTE`) e opção `distintos` para derivações. Em PLANEJAMENTO. Regras do projeto 081 em `data/vinculacao_cabos_081.json` e `data/vinculacao_estruturas_081.json`. Ver `.ai/tasks/TASK-169-15-11-2026.md`. — **concluída em 15/11/2026** (núcleo Python/JS, validação, modal Vinculação; regras 081 ligadas)
- [ ] **TASK-165** (pedido de 2026-11-14): parâmetros de obra `OBRA.*` preenchidos pelo cabeçalho/contexto (região derivada por `data/regionais_pernambuco.json`) e `.obra` guardando o contexto. Em PLANEJAMENTO. Ver `.ai/tasks/TASK-165-14-11-2026.md`.
- [ ] Conectar os dois workers de background restantes acima (fila offline, sync em tempo real) ou decidir removê-los
- [ ] Implementar o botão "LINHA VIVA" (marcado como "Função futura" na UI)
- [ ] Completar `scripts/release.py:push_to_cloud` (código de referência já está comentado no arquivo)
- [ ] Adicionar `Dockerfile` e `fly.toml`, exigidos pelo workflow de deploy do backend
- [ ] Atualizar `.ai/CONTEXT.md` §7 (RN-01 a RN-05) e `.ai/ARCHITECTURE.md` para descrever o motor
      de regras do leitor (TASK-006) em vez da lógica fixa em código, agora obsoleta nesses
      documentos
- [x] Sistema de validação das planilhas Cabos/Outros em camadas (ADR-004): TASK-009 a TASK-015 concluídas.
      Todas as regras do catálogo estão implementadas (desligadas na semente). Catálogo em `.ai/VALIDACOES.md`.
- [x] Melhorias das regras de domínio pedidas pelo usuário (2026-09-30): **TASK-016** (motor v2: condição por
      quantidade, grupos, E/OU/NÃO, explicação), **TASK-018** (regras em camadas por projeto: padrão + ajustes, selos,
      −/+) e **TASK-017** (editor visual legível, grupos, assistente, teste explicativo) — concluídas.
- [x] **Validação + Ajuste** (pedido de 2026-10-01; TASK-019 a 025 concluídas), propostas em PLANEJAMENTO aguardando decisões do usuário, ordem sugerida:
      ~~TASK-021 (undo/redo)~~ ✔ → ~~TASK-020 (modos)~~ ✔ (modos determinística/IA) → TASK-019 (painel de regras no Resumo) →
      ~~TASK-022 (motor de ajustes)~~ ✔ → ~~TASK-023 (cadastro de ajustes)~~ ✔ → ~~TASK-024 (fluxo Validar+Ajustar)~~ ✔ → ~~TASK-025 (IA estruturada)~~ ✔.
- [x] **TASK-026** (pedido de 2026-10-01; concluída): embutir na gaveta lateral os controles de modo e "Validar ao montar", deixando na
      barra só `Regras de validação`, `Validar` e `Ajustar ▾`. Em PLANEJAMENTO, com decisões a confirmar.
- [x] **TASK-027** (pedido de 2026-10-01; concluída no navegador, falta a verificação humana no app de desktop): botão de microfone no chat de IA do Resumo (ditado por voz do navegador, conferir antes
      de enviar; leitura da resposta em voz alta opcional e desligada). Em PLANEJAMENTO, com 3 confirmações pendentes; risco
      principal: suporte à Web Speech API na janela desktop (pywebview).
- [x] **TASK-028** (pedido de 2026-10-01; concluída): IA do chat consulta as obras salvas e executa "adicione a obra 2 ao projeto" etc. (contexto
      sob demanda, ação `acao_ui: obra` com popup de confirmação, sem regressão e sem lentidão). CONCLUÍDA (`data/manual_regras_e_ajustes.md`, `/manual`, `GET /api/manual`).
- [x] **TASK-029** (pedido de 2026-10-02): o botão `Ajustar` roda todos os ajustes habilitados e lista cada correção com **Executar correção**,
      com **Executar todas as correções** acima. CONCLUÍDA (preview-lote + modal de cartões).
- [x] **TASK-030** (pedido de 2026-10-02): manual de uso para cadastrar regras de validação e ajustes. CONCLUÍDA (`data/manual_regras_e_ajustes.md`, `/manual`, `GET /api/manual`).
- [x] **TASK-031** (pedido de 2026-10-02): modo autônomo (ler → processar → ajustar → orçamento → salvar em pasta e banco, sem IA). Em PLANEJAMENTO, decisões confirmadas; **Fases A, B, C e D concluídas** (leitor via QuickJS, montagem, aplicador de diff, Totalizadora, pipeline com confirmação de exclusões, pasta monitorada + API de controle admin); tela `/autonomo` entregue; falta verificar no .exe/Windows e com arquivos reais; 4 fases (A leitor via QuickJS + montagem em Python, B pipeline, C pasta monitorada, D tela).
- [x] **TASK-035** (pedido de 2026-10-03): filtro por projeto no histórico da tela `/autonomo`, combinável com o
      filtro de status já existente (`GET /api/autonomo/execucoes?status=&projeto=`) — viabiliza conferir em lote
      vários projetos rodados pelo modo autônomo de uma vez. CONCLUÍDA.
- [x] **TASK-036** (pedido de 2026-10-03): incorpora o vínculo cabo↔estrutura/poste (TASK-032/033/034) ao modo
      autônomo — nova etapa `vincular` no pipeline, módulo `services/autonomo/vinculacao.py` (porte fiel do bloco
      de `static/resumo.js`), `montar_totalizadora()` reconhecendo a origem `VINCULO`. Decisão do usuário:
      auto-link sem combinação válida só gera achado de aviso, nunca bloqueia. **Achou e corrigiu 3 bugs
      pré-existentes** (confirmados com o leitor real): `_tipoEstruturaVinculo` e o ativo composto pegavam o
      dígito/prefixo de quantidade do ativo de Outros em vez do código da estrutura; `services/dxf_service.py`
      descartava `_x`/`_y` antes de devolver (nenhum DXF tinha coordenada disponível para o vínculo, só PDF).
      CONCLUÍDA. Ver `.ai/tasks/TASK-036-03-10-2026.md`.
- [x] **TASK-037** (pedido de 2026-10-03): `static/script.js` (botão "Processar" da tela Leitor) agora repassa
      `_x`/`_y` para `localStorage['processar_dados']` — fecha o último dos 4 bugs que impediam o vínculo
      automático por coordenada (TASK-032) de funcionar na tela manual. Confirmado fim a fim com DXF real, sem
      atalho sintético. CONCLUÍDA. Ver `.ai/tasks/TASK-037-03-10-2026.md`.
- [x] **TASK-038** (pedido de 2026-10-05): `adicionar_ativo` (motor de ajustes, TASK-022) aceita `qtd` negativo,
      gerando o prefixo `*` (ex.: `*1-PR`) em vez de rejeitar ou produzir um `-` literal que o cálculo de Outros
      não lê como sinal. `_num`/`_juntar`/`_fmt_qtd` são privados de `services/ajustes_planilhas.py`, sem efeito
      em outro módulo. CONCLUÍDA. Ver `.ai/tasks/TASK-038-05-10-2026.md`.
- [x] **TASK-039/040/041** (pedido de 2026-10-05): usuário relatou "a conexão com o Supabase está se perdendo
      após um tempo" e pediu garantia de disponibilidade de dados. Causa raiz confirmada: `services/supabase_client.py`
      era um singleton nunca recriado (`reset_supabase_client()` existia mas não era chamado em lugar nenhum), e
      toda falha de rede era engolida (`except Exception: pass`, sem log) em
      `obras.py`/`recs.py`/`projetos.py`/`admin.py` — uma vez que o socket caía (comportamento normal do
      Supabase/PostgREST após ociosidade), o processo nunca mais reconectava sozinho até reiniciar.
      **TASK-039** (reconexão reativa): `get_supabase()` ganhou TTL proativo de 180s + reset reativo via
      `registrar_falha()` quando a exceção é classificada como erro de rede. **TASK-040** (monitor de
      conectividade): `services/connectivity_monitor.py` corrigido (asyncio via `run_coroutine_threadsafe`) e
      ligado no startup de `app.py`, em desktop **e** servidor; transição offline→online força reset do
      cliente; novo indicador visual em `static/resumo.html`/`resumo.js`. **TASK-041** (visibilidade de falha):
      os 16 pontos silenciosos agora chamam `registrar_falha()` — decisão tomada de manter "sempre grava local,
      sempre responde sucesso", só adicionando o log (opção que não muda a experiência do usuário). CONCLUÍDAS.
      Ver `.ai/tasks/TASK-039-05-10-2026.md`, `TASK-040-05-10-2026.md`, `TASK-041-05-10-2026.md`.
- [x] **TASK-042** (pedido de 2026-10-06): usuário pediu para tornar as `regras_vinculacao`
      editáveis numa UI dentro do modal de vinculação, e para acessar o ativo composto
      (cabo+estrutura vinculados, ex. `CAA2_U4`) a partir de regras com formato amigável, também
      dentro do modal. Decisão: não estender o motor de Ajustes (roda antes do vínculo existir) —
      em vez disso, duas seções accordion novas dentro de `#modal-vinculacao`: (1) editor de
      `regras_vinculacao` sobre o endpoint já existente; (2) formulário amigável (tipo de cabo +
      tipo de estrutura → ativo) sobre a MESMA tabela de Regras de Conversão da Totalizadora
      (`origem: VINCULO`, já existente desde TASK-011/032/034), traduzindo `ativo_de` automático.
      Nenhum endpoint/tabela novo. CONCLUÍDA. Ver `.ai/tasks/TASK-042-06-10-2026.md`.
- [x] **TASK-043** (pedido de 2026-10-06): usuário perguntou se o programa lia `.dwg` — não
      diretamente (`ezdxf` só lê `.dxf`) — e pediu para o próprio programa converter internamente
      usando uma ferramenta online. Decisões do usuário: serviço **CloudConvert** (API v2, chave
      simples) e credencial no mesmo padrão da chave do Gemini (env padrão + chave do usuário,
      salva no servidor só após uso com sucesso). Novo `services/cloudconvert_service.py`
      (`converter_dwg_para_dxf`, sempre com I/O real — mockado em todos os testes); `.dwg` agora
      aceito em `POST /upload`, `GET /extract-local` e na pasta monitorada do modo autônomo,
      convertido para `.dxf` antes de seguir pelo mesmo caminho de extração. `.dxf`/`.pdf`
      continuam 100% offline. Primeira funcionalidade de LEITURA de arquivo do projeto a depender
      de internet (só para `.dwg`) — aceito como exceção pontual, mesmo padrão já aplicado à IA e
      ao Supabase. CONCLUÍDA. Ver `.ai/tasks/TASK-043-06-10-2026.md`.
- [x] **TASK-044** (pedido de 2026-10-06): usuário pediu para cadastrar "contextos" dentro de um
      mesmo projeto (ex.: "obras de 34,5kV"), cada um com seu próprio conjunto de ajustes ligados/
      desligados/sobrescritos, selecionáveis por um seletor na linha de totais (postes/cabos/
      equipamentos). Desenho: terceira camada de overlay (`padrão → projeto → contexto`),
      reaproveitando `services/ajustes_camadas.py::efetivo()` em CADEIA (chamada 2x), sem alterar a
      função. Tabelas novas `contextos` (metadados, pensada para um dia servir Regras de Domínio
      também) e `ajustes_contextos`/histórico (overlay por contexto). Toda rota de Ajustes ganhou
      `contexto` opcional — sem ele, comportamento idêntico a antes (testado). Escopo desta rodada:
      só Ajustes; modo autônomo e Regras de Domínio não usam contexto ainda. Histórico/reverter por
      contexto ficaram fora desta rodada (botões desabilitados na gaveta enquanto editando um
      contexto, para não arriscar reverter a camada errada). CONCLUÍDA. Ver
      `.ai/tasks/TASK-044-06-10-2026.md`.
- [x] **TASK-045** (pedido de 2026-10-06): dentro de um contexto (TASK-044), usuário pediu uma regra
      de ajuste "se tem U3 adicione em mesma quantidade 90277 negativo" — confirmado que U3 varia
      de quantidade (não é sempre 1), então um `qtd` fixo não resolvia. `adicionar_ativo.qtd` passou
      a aceitar `{"soma": SELETOR, "fator"?: número}` — soma dinâmica das quantidades de outro(s)
      ativo(s) da MESMA linha, reaproveitando `_contexto()`/`_casa()` já existentes (nenhuma mudança
      em `regras_dominio.py`). `fator: -1` gera o prefixo `"*"` automaticamente. UI da gaveta
      ganhou o seletor "quantidade: fixa/dinâmica". Achado colateral não corrigido: guard de
      contrato pré-existente trata mal código hifenado + token negativo (item 31 acima). CONCLUÍDA.
      Ver `.ai/tasks/TASK-045-06-10-2026.md`.
- [x] **TASK-046** (pedido de 2026-10-06): logo após a TASK-045, usuário pediu "caso tenha um trafo
      mono TR1* adicione com a mesma quantidade negativa o texto TR1* acrescido com VP no fim desse
      texto" — o nome do ativo adicionado precisa ser o código especificamente encontrado na linha
      (ex.: `TR110`), não um literal fixo. `adicionar_ativo.ativo` passou a aceitar também
      `{"igual_a": SELETOR, "prefixo"?: texto, "sufixo"?: texto}` — um token novo por item da
      própria linha que casa com o seletor, nomeado `<prefixo><código><sufixo>`, com quantidade =
      quantidade daquele item × `qtd` (fator). Reaproveita `_contexto()`/`_casa()` da TASK-045,
      nenhuma mudança em `regras_dominio.py`. Guard de idempotência adicionado: item cujo nome já
      carrega o prefixo/sufixo configurado é excluído dos candidatos (evita `"TR110VPVPVP..."` ao
      reaplicar sobre um curinga amplo como `"TR1*"`). UI da gaveta ganhou o seletor "ativo:
      fixo/dinâmico". CONCLUÍDA. Ver `.ai/tasks/TASK-046-06-10-2026.md`.
- [x] **TASK-047** (pedido de 2026-10-06): logo após a TASK-046, usuário perguntou se dava pra
      adicionar uma lista de ativos fixos (ex.: `90525, 90542, 92540`) numa única regra — já era
      possível com várias ações `adicionar_ativo` no mesmo ajuste, mas o usuário queria algo mais
      compacto. Confirmado "quantidade igual pra todos" antes de implementar. `adicionar_ativo.ativo`
      passou a aceitar também uma LISTA de códigos fixos — um token por código, todos com a mesma
      `qtd` (fixa ou dinâmica via `{"soma": ...}` da TASK-045, resolvida uma única vez). Extraída
      `_validar_qtd_adicionar()` pra eliminar duplicação entre o caso de ativo único e o de lista. UI
      da gaveta ganhou a opção "ativo: lista de códigos". CONCLUÍDA. Ver
      `.ai/tasks/TASK-047-06-10-2026.md`.
- [x] **TASK-048** (pedido de 2026-10-06): logo após a TASK-047, usuário perguntou se a lista aceita
      mais de um fator — confirmado o pedido real: "quantidades diferentes por código pra diminuir o
      número de regras". Um item da lista de `ativo` passou a aceitar `{"ativo": código, "qtd"?:
      número}` — quantidade PRÓPRIA, substituindo a `qtd` compartilhada só para aquele código; itens
      string continuam usando a compartilhada, os dois formatos podem ser misturados na mesma lista.
      UI: campo "códigos" ganhou a sintaxe `código:qtd` por item, sem seletor de modo novo.
      CONCLUÍDA. Ver `.ai/tasks/TASK-048-06-10-2026.md`.
- [x] **TASK-049** (pedido de 2026-10-06): usuário tentou combinar `código:qtd` (TASK-048) com
      "mesma quantidade de outro ativo" esperando "duas vezes a quantidade de U4, um código negativo
      e outro positivo" — não funcionou, pois `qtd` própria substitui a compartilhada por um valor
      fixo. Confirmado "não podemos adicionar a lógica do fator?". Um item da lista passou a aceitar
      também `{"ativo": código, "fator"?: número}` — MULTIPLICA a mesma base da `qtd` compartilhada
      (a soma, se dinâmica) em vez de substituí-la; `"qtd"` e `"fator"` no mesmo item são mutuamente
      exclusivos. Nova `_qtd_base()` extrai a magnitude não escalada, reaproveitada por
      `_qtd_dinamica()` (TASK-045, refatorada, comportamento idêntico). UI: sintaxe `código:xN` no
      mesmo campo "códigos". CONCLUÍDA. Ver `.ai/tasks/TASK-049-06-10-2026.md`.
- [x] **TASK-050** (pedido de 2026-10-07): usuário relatou que quantidade decimal com vírgula em
      Outros (ex.: `"0,7-M335"`) não funciona. Investigado e confirmado: dos quatro parsers
      independentes de Outros no projeto, só o da Totalizadora (`syncTotalizadora` em
      `static/resumo.js` e seu porte fiel `services/autonomo/totalizadora.py`) não aceitava vírgula
      — regex só reconhecia `.`, e `parseFloat`/`js_parse_float` também não leem vírgula sem
      `.replace(',', '.')`. Corrigido nos dois lugares em paralelo, mantendo a paridade testada
      contra o JS real. CONCLUÍDA. Ver `.ai/tasks/TASK-050-07-10-2026.md`.
- [x] **TASK-051** (pedido de 2026-10-07/08): usuário pediu que erros na tabela Outros fossem
      sinalizados pra evitar erros em grandes obras; depois pediu que a sinalização disparasse ao
      clicar em Ajustar, Validar ou Montar Orçamento, bloqueando mas permitindo "continuar mesmo
      assim", sempre ativa e automática. Achado: **Validar** já cobria os dois sinais (contrato +
      ativo não encontrado) por padrão, sem mudança; faltava ligar a mesma checagem em **Ajustar**
      (não validava nada) e tornar obrigatória em **Montar Orçamento** (só validava com a
      preferência opcional ligada). `executarValidacao` ganhou o parâmetro `somenteContrato`, que
      força Camada 1 + ativo não encontrado ignorando a preferência salva, sem duplicar nenhuma
      lógica; nova `checarInconsistenciasBasicas()` reaproveita o mesmo `cicloValidacao(res, true)`
      que o Montar Orçamento opcional já usava. CONCLUÍDA. Ver `.ai/tasks/TASK-051-07-10-2026.md`.
- [x] **TASK-052** (pedido de 2026-10-08): usuário pediu análise e estratégia (depois autorizou
      implementar) pra editar a base técnica (`tabela_orcamento_master`) escopada por projeto —
      hoje uma tabela única com todos os projetos misturados, campo Projeto como texto livre.
      Análise sobre o CSV real de produção (2.646 linhas, sem acesso de rede ao Supabase neste
      sandbox) revelou que `projeto` já suporta mais de um valor por linha via `/` (ex.
      `"PARAIBA/PARAIBANOVO"`, 108 linhas reais), lido por `processar_calculo`. Pedido final do
      usuário: "projetos totalmente manipuláveis de forma separada... editando inclusive as linhas
      compartilhadas". Resolvido com migração única (dado, sem alteração de schema): toda linha
      com `/` vira uma cópia exclusiva por projeto, valores idênticos no momento da migração, local
      e Supabase. `GET /api/orcamento/dados` ganhou `projeto`/`genericas`/`nao_reconhecido`
      opcionais; `upload-master`/`sync-master-all`/`salvar` (achado durante a implementação: o
      mesmo risco de DELETE sem filtro de projeto também existia na cópia pessoal do usuário, não
      só na master) ganharam escopo por projeto no DELETE, com validação das linhas enviadas.
      `static/orcamento.html` ganhou seletor de projeto + abas (Projeto selecionado/Comuns/Não
      reconhecido), campo Projeto travado. CONCLUÍDA. Ver `.ai/tasks/TASK-052-08-10-2026.md`.
- [x] **TASK-053** (pedido de 2026-10-08): usuário pediu pra ajustar a regra "AJUSTE DO (2)" (Cabos:
      "(2)" depois da bitola = "tem neutro, bitola 2") pra, quando a bitola da linha for diferente
      da do neutro, criar uma linha nova com o neutro usando o MESMO comprimento capturado na linha
      original. Investigação: juntar N na fase e limpar o "(2)" sem criar linha já eram possíveis
      com `substituir` + regex/backreferences existentes; criar linha com conteúdo dinâmico não
      era — a única ação que insere linha (`adicionar_linha`) usa texto fixo, sem regex, sem
      condição. Nova ação `criar_linha_derivada` (motor de ajustes): pra cada linha que casa com um
      regex, insere uma linha nova logo depois/antes dela, com o texto resolvido via
      `match.expand()` — backreferences do match DAQUELA linha. Reaproveita `_novo_erro_c1`/
      `_alvos`/`_quando` já existentes; itera um snapshot pra nunca reavaliar a linha recém-criada
      na mesma execução. Editor da gaveta e manual atualizados. CONCLUÍDA. Ver
      `.ai/tasks/TASK-053-08-10-2026.md`.
- [x] **TASK-054** (pedido de 2026-10-08): usuário recebeu `[ERRO] 400 INVALID_ARGUMENT ...
      'Multiturn chat is not enabled for this model'` no chat. Causa raiz: `routers/ai_chat.py`
      usava a API de sessão do Gemini (`chats.create`/`send_message_stream`), que alguns modelos
      recusam, e o fallback não reconhecia esse erro. Corrigido trocando para
      `client.aio.models.generate_content_stream` (chamada única em streaming, histórico embutido
      em `contents`, sem API de sessão) — elimina a causa raiz. Fallback ampliado com
      `invalid_argument`/`multiturn` (defesa em profundidade). Listas de modelo limpas
      (`gemini-1.5-flash`/`gemini-1.5-pro`/`gemini-2.5-flash` removidas das duas listas,
      `gemini-3.1-flash-lite` mantido como padrão). CONCLUÍDA. Ver
      `.ai/tasks/TASK-054-08-10-2026.md`.
- [x] **TASK-055** (pedido de 2026-10-08, logo após a TASK-054): usuário pediu suporte real a
      OpenAI e Claude como provedores de IA (hoje só Gemini funcionava), com o Claude Haiku
      (`claude-haiku-5-5`) como modelo padrão rápido/barato. `services/validacao_ia.py` ganhou
      `chamar_openai`/`chamar_claude` (mesmo contrato de `chamar_gemini`);
      `routers/validacao.py:_preparar_ia` ficou provider-aware (lê `ai_provider` salvo, chave/header
      próprios por provedor); `routers/ai_chat.py:gemini_chat` ganhou branches reais de streaming
      para os dois provedores novos. UI: seletor de provedor no modal único de config de IA
      (`static/resumo.html`/`resumo.js`), com o bug já identificado corrigido de passagem — o botão
      Salvar gravava `ai_provider: 'gemini'` fixo, agora grava o provedor escolhido. `anthropic`
      adicionado ao `requirements.txt`; `OPENAI_API_KEY`/`ANTHROPIC_API_KEY` documentadas no
      `.env.example`. Sem chave de teste real de OpenAI/Anthropic disponível na implementação —
      validado com fakes de SDK; usuário precisa confirmar com a própria chave. CONCLUÍDA. Ver
      `.ai/tasks/TASK-055-08-10-2026.md`.
- [x] **TASK-056** (pedido de 2026-10-08): exportar obra para arquivo `.obra.json` e importar por qualquer
      usuário (vira cópia particular de quem importa, só do projeto selecionado). CONCLUÍDA. Ver
      `.ai/tasks/TASK-056-08-10-2026.md`.
- [x] **TASK-057** (pedido de 2026-10-08): obras **públicas** (só visíveis no mesmo projeto, para leitura e
      cópia) ou **particulares** (padrão), com filtros Visibilidade/Origem e selos; a IA enxerga as do usuário e
      as públicas do projeto; obras do modo autônomo sempre particulares; obras antigas sem dono só para
      administradores (ação "Assumir"). **Ação do usuário:** rodar o SQL novo de `scripts/schema_supabase.sql`
      (colunas `publica`, `dono_nome`) no Supabase — até lá o programa funciona como antes. CONCLUÍDA. Ver
      `.ai/tasks/TASK-057-08-10-2026.md`.
- [x] **TASK-058** (pedido de 2026-10-08): **modelos** de obra (públicos no projeto, editáveis só pelo
      criador, filtráveis) com quantidades `V` (variável); carregar/adicionar/subtrair (e o comando da IA) abre
      a janela de parâmetros e gera uma obra padrão (não salva). **Ação do usuário:** rodar o SQL novo
      (`obras.tipo`) de `scripts/schema_supabase.sql`. CONCLUÍDA. Ver `.ai/tasks/TASK-058-08-10-2026.md`.
- [x] **TASK-059** (pedido de 2026-10-08): aprendizado supervisionado. **Concluída (etapas 1, 2 e 3):** registra as correções
      (autônomo **e trabalho manual**: botão Processar do Leitor + obras salvas), propõe **ajustes** (estatística + IA opcional
      após 10 obras) e **regras do leitor** (simuladas no motor real, sem regressões), aprovação sempre manual, só do próprio
      usuário; **nível de confiança** do autônomo por tipo de arquivo, com confirmação automática de exclusões opcional (desligada por padrão). Ver `.ai/tasks/TASK-059-08-10-2026.md`.
- [x] **TASK-060** (pedido de 2026-10-09): modelos de obra com **ativo variável** (`V(quantidade)-X(ativo1,ativo2,ativo3)`,
      dropdown na janela de parâmetros; campos nomeados, grupos `@GRUPO`, aviso de opção fora da base). CONCLUÍDA. Ver
      `.ai/tasks/TASK-060-09-10-2026.md`.
- [x] **TASK-061** (pedido de 2026-10-09): regras do leitor e ajustes em **JSON** — modo avançado por regra (leitor),
      exportar e importar arquivo `.json` com resumo antes de aplicar, gravação só pelo Salvar existente. CONCLUÍDA. Ver `.ai/tasks/TASK-061-09-10-2026.md`.
- [x] TASK-211: comparação de Cabos e Outros em Ler Projeto, Carregar Obra e Importar JSON. Validada no Chromium e no motor JavaScript. [TASK-211](tasks/TASK-211-20-11-2026.md).
- [x] **TASK-062** (pedido de 2026-10-13): botão **"Ler projeto"** no Resumo — ler, extrair e processar o arquivo
      direto nas tabelas, na mesma aba (Substituir padrão / Adicionar, `processar_dados`, arrastar-e-soltar). CONCLUÍDA. Ver
      `.ai/tasks/TASK-062-13-10-2026.md`.
- [x] **TASK-063** (pedido de 2026-10-13): seletor de projetos com fundo cinza. CONCLUÍDA. `.ai/tasks/TASK-063-13-10-2026.md`.
- [x] **TASK-064**: remover coluna Entidade da tabela Cabos (só visualização). CONCLUÍDA. `.ai/tasks/TASK-064-13-10-2026.md`.
- [x] **TASK-065**: classificação por Entidade em Outros (automática + trava manual, sem coluna). CONCLUÍDA. `.ai/tasks/TASK-065-13-10-2026.md`.
- [x] **TASK-066**: modal RAMAIS com colar/copiar várias linhas e recálculo automático. CONCLUÍDA. `.ai/tasks/TASK-066-13-10-2026.md`.
- [x] **TASK-067**: Cabos e Outros como grade contínua estilo Excel (selecionar/copiar/colar). CONCLUÍDA. `.ai/tasks/TASK-067-13-10-2026.md`.
- [x] **TASK-068** (pedido de 2026-10-13): modais de Cabos e Postes refatorados (grade Excel, atalhos com "Novo" no computador/projeto, favoritos, copiar/colar). CONCLUÍDA. Ver `.ai/tasks/TASK-068-13-10-2026.md`.
- [x] **TASK-069** (pedido de 2026-10-13): Entidade de volta em Outros (seletor, trava manual) + classificar/agrupar por coluna em Outros e Cabos (vínculos remapeados; Qtd Ativos não recalculada em Cabos). CONCLUÍDA. Ver `.ai/tasks/TASK-069-13-10-2026.md`.
- [x] **TASK-070** (pedido de 2026-10-15): Resultado do Orçamento com visão **SAP** (ODI/ODD lado a lado, M/N) alternável com o REC + exportar Excel (ODI/ODD). CONCLUÍDA. Ver `.ai/tasks/TASK-070-15-10-2026.md`.
- [x] **TASK-071** (pedido de 2026-10-16): modo **comparação** com um REC de referência (coluna REFERÊNCIA, cores igual/diferente/faltando, fantasmas intercalados, REC e SAP). CONCLUÍDA. Ver `.ai/tasks/TASK-071-16-10-2026.md`.
- [x] **TASK-085** (pedido de 2026-10-27): Resultado do Orçamento (SAP): minimizar/reordenar ODI e ODD e ajustar coluna ao conteúdo. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-085-27-10-2026.md`.
- [x] **TASK-086** (pedido de 2026-10-27): Modo comparação: `NOVO_COD` indo parar no REC (causa provável achada; falta saber qual botão foi clicado). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-086-27-10-2026.md`.
- [x] **TASK-087** (pedido de 2026-10-27): Tabela Outros: Enter + Delete apaga a linha errada (causa reproduzida). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-087-27-10-2026.md`.
- [x] **TASK-088** (pedido de 2026-10-27): Tabela Outros: ocultar a coluna Entidade (classificação continua). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-088-27-10-2026.md`.
- [x] **TASK-089** (pedido de 2026-10-27): Leitor: mostrar a coluna Layer na tabela de extração. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-089-27-10-2026.md`.
- [x] **TASK-090** (pedido de 2026-10-27): Base de orçamento: grade Excel, ajustar coluna e inserir linha junto da selecionada. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-090-27-10-2026.md`.
- [x] **TASK-084** (pedido de 2026-10-27): modal de vinculação em abas (Vínculo, Tabela de Cabos, Tabela de Estruturas, Script, Mapa), cabo fictício e parâmetro `cabo` das estruturas preenchido pelo vínculo. CONCLUÍDA (entregas 1 e 2). Rodar `scripts/schema_supabase.sql`. Ver `.ai/tasks/TASK-084-27-10-2026.md`.
- [x] **TASK-083** (pedido de 2026-10-27): tabela Cabos aceita a notação do LABEL (`3xA35P(7,94)-13,8kV 45 m`) com neutro à parte. CONCLUÍDA. Ver `.ai/tasks/TASK-083-27-10-2026.md`.
- [x] **TASK-082** (pedido de 2026-10-27): regras do Leitor do projeto PERNAMBUCO (081) — postes e cabos (1ª entrega); cor exata e vizinhança "DEPOIS" no motor. CONCLUÍDA (estruturas ficam para a próxima). Ver `.ai/tasks/TASK-082-27-10-2026.md`.
- [x] **TASK-081** (pedido de 2026-10-27): notação compacta em Outros (`11600D, 2 N3, T3`), apelidos de ativo na base (`DT11/300, 11300D`), parâmetro `poste` automático e nova leitura da operação M/*M. CONCLUÍDA. Ver `.ai/tasks/TASK-081-27-10-2026.md`.
- [x] **TASK-080** (pedido de 2026-10-26): operadores nos grupos de ativos com parâmetros (`%`, `|`, `!=`) + COMPONENTE gerado automaticamente. CONCLUÍDA. Ver `.ai/tasks/TASK-080-26-10-2026.md`.
- [x] **TASK-079** (pedido de 2026-10-26): ativos com parâmetros por categoria na base de orçamento (`N1=N1(cabo=XLPE, poste=DT)`, pedido `N1(XLPE,DT)`) — 1ª entrega CONCLUÍDA; preenchimento automático pelo vínculo e fórmulas numéricas ficam para a 2ª. Ver `.ai/tasks/TASK-079-26-10-2026.md`.
- [x] **TASK-078** (pedido de 2026-10-25): coluna LV (LV/LM/A) na base de orçamento + filtro linha viva (`*`) x morta no cálculo. CONCLUÍDA. Rodar `scripts/schema_supabase.sql`. Ver `.ai/tasks/TASK-078-25-10-2026.md`.
- [x] **TASK-077** (pedido de 2026-10-24): Modais montáveis por JSON/blocos (por projeto, só admin cria): motor, API, ＋ na barra, editor visual, condicionais, colagem/processamento, expressões estilo planilha, histórico e importar/exportar. CONCLUÍDA (E1–E6). Ver `.ai/tasks/TASK-077-24-10-2026.md`.
- [x] **TASK-076** (pedido de 2026-10-20): 401 redireciona ao login (sessão expirada). CONCLUÍDA. Ver `.ai/tasks/TASK-076-20-10-2026.md`.
- [x] **TASK-074/075** (pedido de 2026-10-20): admin online (is_admin pelo role) + regras do leitor sincronizadas com a nuvem. CONCLUÍDAS. Ver `.ai/tasks/TASK-074-20-10-2026.md`, `TASK-075-20-10-2026.md`.
- [x] **TASK-073** (pedido de 2026-10-20): Regras do Leitor online vazias para 027 — seed por projeto + aviso de admin p/ importar. CONCLUÍDA. Ver `.ai/tasks/TASK-073-20-10-2026.md`.
- [x] **TASK-072** (pedido de 2026-10-16): SAP — Copiar sem descrição + seleção/cópia de várias células + marcação (✓ teal) do que já foi copiado. CONCLUÍDA. Ver `.ai/tasks/TASK-072-16-10-2026.md`.
Nenhuma outra tarefa futura foi inferida. O que o usuário quiser fazer além disso deve virar um
arquivo em `.ai/tasks/`.

---

## Problemas conhecidos

> Verificados no código. **Nenhum foi corrigido** — a inicialização IA-First não alterou código.

### Deploy
1. **O workflow de backend não pode funcionar como está.**
   `.github/workflows/deploy-backend.yml` roda `flyctl deploy --remote-only`, mas **não existem
   `Dockerfile` nem `fly.toml`** no repositório. O workflow é disparado por mudanças em `app.py`,
   `requirements.txt`, `Dockerfile`, `fly.toml` e `static/`.
2. **`static/**` dispara os dois workflows** (backend e frontend) simultaneamente.
3. `build.bat` tem o caminho absoluto do PyInstaller da máquina de um desenvolvedor específico
   (`C:\Users\gabriel.sales\...`) — não funciona em outra máquina.
4. `scripts/release.py` invoca `pyinstaller --clean Leitor_PDF_Pro_v35.spec`, um arquivo `.spec`
   que não existe no repositório (`*.spec` está no `.gitignore`), e que também não corresponde ao
   nome usado no `build.bat` (`Leitor_Projetos`).

### Divergências de schema (SQLite ↔ Supabase)
5. `tabela_orcamento_master` **não tem a coluna `origem`** em `scripts/schema_supabase.sql`, mas
   `admin.py` (`add-row`, `upload-master`) a envia e `sync_service.py:57` a lê. Em um Supabase criado
   a partir do schema versionado, essas escritas falham ou perdem o campo.
   ✅ **Corrigido — TASK-002 (2026-09-18):** confirmado num caso real (mesmo padrão da TASK-001):
   o `INSERT` do Supabase em `upload_master_csv` falhava com o erro engolido em silêncio
   (`except Exception: logger.warning(...)`, resposta continuava "ok"), e a próxima chamada a
   `GET /api/orcamento/dados` sobrescrevia o local com a master antiga da nuvem, apagando o
   `origem` que tinha acabado de ser importado. `scripts/schema_supabase.sql` ganhou a coluna na
   `CREATE TABLE` e uma migração idempotente para instalações existentes. Além disso,
   `admin.py:sync_master_all` (o botão "Sincronizar Tudo com a Nuvem") **nunca lia nem gravava
   `origem`** — bug de código independente do schema, também corrigido (agora segue o mesmo
   padrão de `upload_master_csv`/`add_master_row`). E `upload_master_csv` passou a repassar ao
   admin, via `HTTPException` 500, quando a sincronização com o Supabase falha, em vez de mascarar
   como sucesso — mudança espelhada no frontend (`orcamento.html`) para mostrar a mensagem real.
   Achados relacionados, fora do escopo desta tarefa: o botão "Importar CSV Local" chama
   `/api/upload/csv-orcamento`, endpoint que **não existe** no backend (404); e a tabela pessoal
   do usuário (`routers/orcamento.py` `/upload` e `/salvar`) também não trata `origem`, mas nunca
   sincroniza com a nuvem.
   ✅ **Segunda causa raiz encontrada e corrigida (2026-09-18):** usuário rodou a migração no
   Supabase real e reimportou a base, mas `origem` continuava `null`, sem nenhum erro. Achado um
   commit anterior a esta tarefa (`08cd044`, feito manualmente pelo usuário em 17/09, quando a
   coluna `origem` de fato ainda não existia no Supabase) que **filtrava `origem` para fora do
   payload** antes de todo `INSERT` no Supabase, em `upload_master_csv` e `sync_master_all`
   (`rows_supabase = [{k: v for k, v in r.items() if k != 'origem'} for r in rows_to_insert]`).
   Esse trecho sobreviveu a um merge de `main` para a branch de trabalho e continuou removendo
   `origem` mesmo depois do schema já ter a coluna — por isso o insert nunca falhava (sem erro
   visível) e `origem` nunca chegava na nuvem. Removido nos dois handlers, mesclado em `main`
   (PR #3, commit `36de3aa`) e **confirmado funcionando pelo usuário em produção** após reimportar
   a base. Problema encerrado. Ver `.ai/tasks/TASK-002-18-09-2026.md` (status: CONCLUÍDA).
6. `usuarios_nuvem` **não tem a coluna `is_admin`** no schema versionado, mas `auth.py:57` e
   `admin.py:102,106` leem e escrevem `is_admin`.
   ✅ **Confirmado e corrigido — TASK-001 (2026-09-18):** o inverso também ocorre e foi verificado
   num caso real: o Supabase de um usuário tinha `is_admin` mas **não tinha `role`**, quebrando
   `POST /api/admin/users` (insere `role`) e fazendo `PUT /api/admin/users/{id}/role` falhar em
   silêncio — e, por consequência, o login também falhava para credenciais válidas.
   `scripts/schema_supabase.sql` ganhou uma migração idempotente
   (`ALTER TABLE ... ADD COLUMN IF NOT EXISTS role`). O usuário rodou a migração no Supabase real
   e confirmou: `GET /api/health` retornou `supabase_configured: true`, `supabase_reachable: true`,
   `usuarios_nuvem_has_rows: true`, e o **login voltou a funcionar**. Cadastro de novo usuário
   ainda não testado na prática — ver `.ai/tasks/TASK-001-18-09-2026.md`.
7. `admin.py:sync_master_all` grava a master **sem** a coluna `origem`, enquanto `upload_master_csv`
   grava **com**. Os dois caminhos produzem resultados diferentes.

### Papéis (roles) inconsistentes
8. Há **três conjuntos divergentes** de roles no código:
   - `database.py` cria colunas com `DEFAULT 'viewer'`;
   - `admin.py:20` define `VALID_ROLES = {"admin", "operador"}` e o docstring do módulo diz
     "três roles: admin, editor, viewer";
   - `auth_middleware.py` usa `"operador"` como fallback e `auth.py:58` usa
     `"admin" if is_admin else "operador"`.
   Um usuário criado pela migração com role `viewer` não casa com nenhuma verificação de permissão.
   ⚠️ **Manifestação real observada — TASK-001 (2026-09-18):** a migração que adicionou a coluna
   `role` a `usuarios_nuvem` (problema 6) fez o Postgres preencher **todas** as linhas existentes
   com o default `'operador'`, inclusive contas com `is_admin = true`. Como `auth.py:58` prioriza
   `role` sobre `is_admin`, isso derrubou o acesso admin de uma conta real até uma correção manual
   via SQL (`UPDATE ... SET role = 'admin' WHERE is_admin = true AND role <> 'admin'`). Qualquer
   `ALTER TABLE ... ADD COLUMN ... DEFAULT` futuro que crie uma coluna já lida em conjunto com
   outra (aqui, `role` vs. `is_admin`) tem esse mesmo risco de backfill — differenciar "coluna
   nova, valor desconhecido" de "coluna nova, valor default real" não é possível só com `DEFAULT`.
   Ver `.ai/tasks/TASK-001-18-09-2026.md`.
9. `admin.py:toggle_admin` (endpoint de compatibilidade `PUT /api/admin/users/{id}/admin`)
   **ignora o corpo da requisição e sempre define `role="admin"`**, mesmo quando a intenção seria
   remover o privilégio. Também executa uma consulta cujo resultado é descartado.

### Autenticação
10. `JWT_SECRET` é lido **duas vezes de forma independente**: `config.py:87` e
    `auth_middleware.py:16`. Ambos usam o mesmo default inseguro
    (`"dev-secret-change-in-production"`), mas a duplicação permite divergência futura.
    `config.JWT_SECRET` não é usado por ninguém.
11. `POST /api/auth/refresh` **não está** em `PUBLIC_ROUTES`. Como o middleware exige um JWT válido
    para todo `/api/*` não listado, o endpoint de renovação parece exigir o token que ele deveria
    renovar. Comportamento efetivo **precisa de verificação**.
12. `POST /upload` é público (`PUBLIC_PREFIXES` inclui `/upload`) e não tem limite de tamanho de
    arquivo — o conteúdo é lido inteiro em memória (`await file.read()`).
13. `GET /api/orcamento/dados` é público **e dispara `sync_tabela_master()`**, que faz uma
    sincronização completa com o Supabase. Qualquer chamada anônima aciona esse trabalho.
14. `GET /api/recs` lista os RECs de **todos** os usuários quando o Supabase responde
    (`recs.py:23` — sem filtro por `user_id`), enquanto o fallback SQLite também lista todos.
    Só a **exclusão** valida o dono.

### Configuração
15. `config.py:84` — `APP_MODE = os.environ.get("APP_MODE", "desktop" if IS_FROZEN else "desktop")`:
    os dois ramos do ternário são idênticos. O default é sempre `"desktop"`, inclusive no servidor,
    a menos que `APP_MODE=server` seja definido no ambiente.
16. `app.py:43` — em modo servidor, se `CORS_ORIGINS` não estiver definido, o CORS cai para `["*"]`
    **com `allow_credentials=True`**. O comentário no código chama isso de "fallback temporário".
17. `database.py:224-225` — sem `ADMIN_EMAIL`/`ADMIN_PASSWORD` no ambiente, o admin inicial é criado
    como `admin@local.com` / `admin123`.

### IA (achados na TASK-009, não corrigidos)
26. A chave digitada pelo usuário é salva em `configuracoes` (global, sem `user_id`, texto puro): no
    servidor, a chave de um usuário passa a valer para os demais.
27. ~~`POST /api/gemini/chat` só implementa `provider="gemini"`; `openai` responde "não suportado"
    embora `GET /api/gemini/models` liste modelos da OpenAI.~~ **Resolvido na TASK-055
    (2026-10-08):** branches reais de streaming para `openai` e `claude`/`anthropic` (SDKs próprios,
    histórico e `system_instruction` aplicados do mesmo jeito que no Gemini); `_preparar_ia`
    (Camada 3) também ficou provider-aware. Sem chave de teste real de OpenAI/Anthropic disponível
    na implementação — validado com fakes de SDK; usuário precisa confirmar com a própria chave.
28. O rate-limit do chat é em memória e por processo.

29. ~~**Desfazer/refazer com desvio de uma posição**~~ **Resolvido na TASK-021 (2026-10-01):** `undo()` grava o estado
    ao vivo se ele estiver à frente do ponteiro antes de voltar, e `pushHistory()` ignora estado repetido; cada
    edição/lote é exatamente um passo (verificado no navegador, incluindo Limpar Tudo).

### Qualidade de código
18. **Lógica de negócio duplicada** entre `static/script.js` e `static/resumo.js`
    (`isGray`, `processAtivoFormula`, cascata de classificação). Alterar só um lado faz as duas abas
    divergirem. Ver RULES.md, Regra 4.
19. `resumo.js:225` — `entAuto = '0'` é reatribuído logo após o bloco dos elos fusíveis, descartando
    a entidade `CHAVE` definida em `:209`. O ativo montado (`<qtd>-EF…`) é preservado, mas a
    classificação como `CHAVE` só volta a acontecer mais adiante, pela regra genérica de `-EF`
    (`:287`), que exige `opAuto !== 'M'`. **Comportamento precisa de confirmação:** é intencional ou
    resíduo de refatoração?
20. `orcamento_calc.py:187` — no passo 4 (busca parcial em `DESC_ATIVO`), quando há vários matches o
    código usa `matches[0]`, cuja ordem depende da iteração do dicionário. Resultado potencialmente
    não determinístico entre execuções com bases diferentes.
21. ~~Capturas de exceção silenciosas (`except Exception: pass`) em todos os fallbacks de Supabase
    (`obras.py`, `recs.py`, `projetos.py`, `admin.py`). Falhas de nuvem são invisíveis em log.~~
    **Corrigido — TASK-041 (2026-10-05):** os 16 pontos silenciosos agora chamam
    `services/supabase_client.registrar_falha(contexto, exc)`, que loga em `warning` sempre.
22. `orcamento.py:18` reimporta `APIRouter, UploadFile, File, Request` já importados na linha 7;
    `projetos.py:57,61` importa `HTTPException` duas vezes.
23. ~~`connectivity_monitor.py:39-56` manipula event loop do asyncio a partir de uma thread
    (`get_event_loop` / `new_event_loop` / `run_until_complete` / `loop.close()`) — padrão frágil.
    Sem efeito prático hoje, já que o worker nunca é iniciado.~~ **Corrigido — TASK-040
    (2026-10-05):** o loop principal é capturado uma vez no startup e usado com
    `asyncio.run_coroutine_threadsafe`; o monitor agora roda de fato (desktop e servidor).

33. **Não corrigido.** Achado na TASK-153 (2026-11-12): a interface ainda usa ~100 `alert()` e ~50 `confirm()`
    nativos e mais de 100 cores diferentes escritas direto nos elementos (só os botões foram padronizados).
    Ao criar tela ou botão novo: usar as classes já existentes (`.btn-primary`, `.btn-secondary`, `.btn-danger`;
    nas telas Base/Resultado, `.btn-action` + `.btn-save`/`.btn-destaque`/`.btn-danger`) e **não** linkar CDN
    nem fonte de fora (`tests/test_usabilidade_153.py` barra).

### Dados
24. O repositório continha PDFs, DXFs e o `banco_resumo.db` com dados reais de obra, versionados
    antes das regras do `.gitignore`. **Removidos no commit `530d5cc`**; o histórico do Git ainda os
    contém. Mencionado aqui para que ninguém os re-adicione.
    De novo em 2026-09-30: `banco_resumo.db-shm` e `banco_resumo.db-wal` (SQLite em modo WAL, ~4 MB, dados
    recentes do banco do usuário) foram versionados por engano na `main` (commit `625cb13`, `.gitignore` só cobria
    `*.db` e `*.db-journal`). **Removidos do repositório e `*.db-shm`/`*.db-wal` adicionados ao `.gitignore`**; o
    histórico do Git ainda os contém.
25. `routers/regras.py` (regras de conversão CABOS/OUTROS → totalizadora, botão "Salvar na Nuvem"
    em `resumo.html`) gravava e lia **somente no SQLite local**, apesar do rótulo "nuvem" —
    desktop e Render tinham cada um sua própria cópia, sem nenhum compartilhamento, e o dado se
    perdia ao trocar de ambiente ou reiniciar o servidor.
    ✅ **Corrigido — TASK-003 (2026-09-18):** criada a tabela `regras_conversao` no Supabase
    (`scripts/schema_supabase.sql`); `GET/POST /api/regras/conversao` passaram a ler da nuvem
    primeiro (fallback local se o Supabase não estiver configurado/alcançável) e a gravar em
    ambos, no mesmo padrão de `obras.py`. Diferente de `obras.py` (item 21 acima), a falha de
    sincronização aqui **não é engolida em silêncio** — vira `HTTPException` 500 visível ao
    usuário. Mesclado em `main` (PR #5, commit `cac4b85`) e **confirmado funcionando pelo usuário
    em produção** (desktop e online compartilhando as mesmas regras). Ver
    `.ai/tasks/TASK-003-18-09-2026.md` (status: CONCLUÍDA).
30. `static/script.js` (botão "Processar" da tela Leitor) não repassava `_x`/`_y` do item extraído para
    `localStorage['processar_dados']` (achado na TASK-036, 2026-10-03) — o vínculo automático por coordenada
    (TASK-032) ficava não funcional na tela manual, mesmo com os outros bugs já corrigidos naquela tarefa.
    ✅ **Corrigido — TASK-037 (2026-10-03):** `_x`/`_y` incluídos condicionalmente no objeto exportado.
    Confirmado fim a fim com DXF real (servidor + Playwright, sem leitor falso nem dado sintético): extração →
    Processar → Resumo → vínculo automático funcionando. Ver `.ai/tasks/TASK-037-03-10-2026.md`.
31. **Não corrigido.** Achado na TASK-045 (2026-10-06): o guard de contrato `C1-OUT-NUM`
    (`services/validacao_planilhas.py`, usado pela camada 1 de `services/ajustes_planilhas.py`
    como guarda) trata mal uma linha de Outros que tem um código de ativo **hifenado** (ex.:
    `SUP-L`) junto de um token com prefixo negativo `"*"` (ex.: resultado de `adicionar_ativo` com
    `qtd` negativo) — descarta a mudança com um erro de "quantidade não numérica" que não reflete
    o problema real. Reproduz com `qtd` fixo negativo, não é algo introduzido pela TASK-045 (só
    descoberto ao testar quantidade dinâmica com `@GRUPO` contendo `SUP-L`). Sem correção ainda —
    fora do escopo do pedido que o achou.
32. ~~Quantidade decimal com vírgula em Outros não aparece certa na Totalizadora.~~
    ✅ **Corrigido — TASK-050 (2026-10-07):** dos quatro parsers independentes de Outros no
    projeto, três (`orcamento_calc.py`, `resumo.js::extrairParesQtdAtivoOutros`,
    `ajustes_planilhas.py`) já aceitavam vírgula; só o da Totalizadora não —
    `static/resumo.js:4601` (`syncTotalizadora`) e seu porte fiel
    `services/autonomo/totalizadora.py:19` (`_RE_OUTROS`) só reconheciam `.` como decimal, e
    `parseFloat`/`js_parse_float` também não liam vírgula sem `.replace(',', '.')` antes. Corrigido
    nos dois lugares em paralelo (regex `[.,]` + troca de vírgula por ponto antes de converter pra
    número), mantendo a paridade testada contra o JS real. Ver `.ai/tasks/TASK-050-07-10-2026.md`.

---

## Limitações atuais

- **Testes automatizados mínimos.** Só `tests/` (pytest): validação das planilhas e não-regressão do parser de `orcamento_calc.py`. Sem CI de teste e sem testes de frontend.
- **Validação das regras técnicas do domínio só sob demanda e só com regra ligada.** As regras de engenharia do
  `prompt_rede_eletrica.txt` (poste de 10 m em MT, CFU/SUPL, trafo/PR15/PR220, P50, estruturas isoladas, elo,
  SI/RA2) agora são verificáveis (ADR-004, TASK-013), mas vêm **desligadas** na semente e só rodam pelo botão
  Validar ou com "Validar ao montar" = Sim. Cada regra precisa ser ligada pelo admin depois de testada com dados
  reais; enquanto estiver desligada, o sistema **não** a aplica. O `prompt_rede_eletrica.txt` continua sendo
  apenas instrução ao modelo do chat.
- **Estado entre telas depende de `localStorage`.** Limpar o armazenamento do navegador perde o
  trabalho não salvo; não há recuperação.
- **Frontend sem build e sem modularização.** `resumo.js` tem 3.481 linhas e `resultado_orcamento.html`
  1.700 linhas com JS embutido.
- **Sincronização apenas sob demanda.** Sem os workers conectados, a nuvem só é consultada nas
  chamadas de rota; não há replay de operações feitas offline.
- **Sem paginação** em `/api/orcamento/dados`: a base técnica inteira é serializada a cada chamada.
- **Auto-update só no Windows** (script `.bat`, `subprocess.CREATE_NEW_CONSOLE`).
- **Operação `M` soma com `fator_r`** — no backend só `I`/`*I` contam como instalação; todo o
  resto cai no ramo de remoção. Ver GLOSSARY.md › OPERAÇÃO.

---

## Decisões recentes

Registradas como ADRs retroativos (reconstruídos a partir do código, não de registro histórico):

- **ADR-001** — Arquitetura offline-first com SQLite local e Supabase como nuvem
- **ADR-002** — Modo único de código para desktop e servidor, chaveado por `APP_MODE`
- **ADR-003** — Motor de regras de conversão no frontend, entre a classificação e o cálculo

Ver `.ai/decisions/`.

---

## Testes

**Status: focado na validação das planilhas (TASK-011 a TASK-013, 2026-09-30).**

- Suíte `pytest` em `tests/` (234 testes): `test_validacao_planilhas.py` e `test_rota_validacao.py` (camada 1,
  `C1-BASE`, paridade de tokenização, não-regressão de `processar_calculo`), `test_prompts_validacao.py`
  (TASK-012) `test_regras_dominio.py` (TASK-013) e `test_validacao_ia.py` (TASK-014) e `test_correcao_ia.py` (TASK-015), IA sempre simulada. Testes de rota usam banco temporário, nunca o de desenvolvimento.
- Dependências só de desenvolvimento: `requirements-dev.txt` (`pytest`, `httpx`); `pytest.ini` na raiz.
- CI de testes: nenhum (os dois workflows só fazem deploy). Frontend: nenhum teste.

Próximo passo natural, se o usuário quiser mais cobertura: as regras RN-03 a RN-10 de
`services/orcamento_calc.py` além do que a TASK-011 já toca.

---

## Última atualização

**Data:** 2026-12-06

**Motivo:** Revisão em lote, seleção filtrada e navegação da ICP (TASK-299).

**Motivo:** Edição e publicação de ativos em bases grandes e abertura de obras pela janela inicial.

**Data:** 2026-11-24

**Motivo:** [TASK-247](tasks/TASK-247-24-11-2026.md) tirou removendo/fictícia dos avisos e deixou a cor dos parâmetros imediata.

**Motivo:** [TASK-245](tasks/TASK-245-24-11-2026.md) adicionou o modal Transporte de material e a parte `transporte` do pacote.

**Motivo:** [TASK-232](tasks/TASK-232-23-11-2026.md) adicionou o instalador privado com dados locais.

**Motivo:** [TASK-231](tasks/TASK-231-23-11-2026.md) reuniu a revisão e a edição no painel do ponto e automatizou os vínculos inequívocos.

**Motivo:** [TASK-230](tasks/TASK-230-23-11-2026.md) tornou opcional a linha de comentário dos pontos agrupados.

**Motivo:** [TASK-223](tasks/TASK-223-22-11-2026.md) conectou os editores dos cartões às tabelas do Resumo.

**Motivo:** [TASK-222](tasks/TASK-222-22-11-2026.md) liberou o arraste CAD, os filtros e as âncoras fictícias.

**Motivo:** [TASK-221](tasks/TASK-221-22-11-2026.md) separou o traçado do vínculo interno e ativou as sugestões de ativos no mapa.

**Motivo:** [TASK-220](tasks/TASK-220-22-11-2026.md) permitiu montar os ativos e os vínculos pelo mapa.

**Motivo:** [TASK-219](tasks/TASK-219-22-11-2026.md) adicionou edição e disposição persistente ao mapa da rede.

**Motivo:** [TASK-216](tasks/TASK-216-21-11-2026.md) usa a barra nativa do sistema e adia o carregamento das bibliotecas de arquivos.

**Motivo:** [TASK-215](tasks/TASK-215-21-11-2026.md) adicionou os estados integrado, minimizado e nativo para Resultado e Base de Orçamento.

**Motivo:** [TASK-214](tasks/TASK-214-21-11-2026.md) corrigiu a largura da grade em obras com renderização sob demanda.

**Motivo:** [TASK-213](tasks/TASK-213-20-11-2026.md) corrigiu a exibição das tabelas na abertura pelo nanoCAD e integrou as janelas auxiliares e a comparação no Resumo.

**Motivo:** [TASK-212](tasks/TASK-212-20-11-2026.md) integrou o motor do Leitor DXF à leitura automática do nanoCAD.

**Motivo:** [TASK-211](tasks/TASK-211-20-11-2026.md) adicionou a comparação de duas obras no Resumo.

**Motivo:** [TASK-210](tasks/TASK-210-20-11-2026.md) corrige a tela preta no modal de vinculação.

**Motivo:** [TASK-209](tasks/TASK-209-20-11-2026.md) reduziu o custo de abrir obras grandes do nanoCAD no Resumo.

**Motivo:** [TASK-206](tasks/TASK-206-20-11-2026.md) integrou o instalador Windows por usuário às releases.

**Motivo:** [TASK-204](tasks/TASK-204-20-11-2026.md) e [TASK-205](tasks/TASK-205-20-11-2026.md) atualizaram os planos, o orçamento e o contexto de projeto do assistente.

**Anterior — Data:** 2026-11-12
**Motivo:** TASK-153 — usabilidade e design (telas sem internet, hierarquia de botões, menus no Resumo). As tarefas
TASK-107 a TASK-152 estão no `CHANGELOG.md` e em `.ai/tasks/` (esta seção não foi atualizada nelas).

**Anterior — Data:** 2026-11-02
**Motivo:** TASK-106 — "Abrir na aplicação" para o plugin do nanoCAD (e plugin 0.3.0: TASK-004 a 010). Suíte: 1220 passed, 11 skipped.

**Anterior — Data:** 2026-10-31
**Motivo:** TASK-104 — API do plugin nanoCAD (regras e base de orçamento ao vivo). Suíte: 1212 passed, 11 skipped.

**Anterior — Data:** 2026-10-31
**Motivo:** TASK-103 — subproduto plugin nanoCAD (`plugin_nanocad/`, com `.ai` próprio) e contrato do `.obra.json`:
a importação de obra passou a manter os campos de vínculo/geometria das linhas. Suíte: 1207 passed, 11 skipped
(sem `quickjs`/`pywebview`, que não compilam no Python 3.13 do ambiente).

**Anterior — Data:** 2026-10-08
**Motivo:** TASK-054/TASK-055 — usuário mandou `"substitua o texto S3 por S3T na tabela outros"` no
chat e recebeu `[ERRO] 400 INVALID_ARGUMENT ... 'Multiturn chat is not enabled for this model'`.
Investigado: o chat usava a API de sessão do Gemini (`chats.create`/`send_message_stream`), que
alguns modelos recusam, e o fallback não reconhecia esse erro pra tentar o próximo modelo. No mesmo
pedido, o usuário apontou modelos mortos na lista de fallback (`gemini-1.5-flash`/`gemini-1.5-pro`
desligados desde 2025; `gemini-2.5-flash` com desligamento anunciado para 16/10/2026) e, depois de
uma investigação de custo/arquitetura, pediu suporte real a OpenAI e Claude como provedores de IA
(hoje só Gemini funcionava), com o Claude Haiku (`claude-haiku-5-5`) como modelo padrão rápido/barato.
**TASK-054 — Alterações de código:** `routers/ai_chat.py` (`_stream_gemini` reescrita: troca de
`client.aio.chats.create`/`chat.send_message_stream` para `client.aio.models.generate_content_stream`
— chamada única em streaming com o histórico embutido manualmente em `contents`, eliminando a
dependência da API de sessão; gatilhos de fallback ampliados com `invalid_argument`/`multiturn`;
listas de modelo limpas — `gemini-1.5-flash`/`gemini-1.5-pro`/`gemini-2.5-flash` removidas, ficando
`["gemini-3.1-flash-lite", "gemini-3.6-flash", "gemini-3.5-flash"]`), `services/validacao_ia.py`
(`MODELOS_RESERVA` e `_ERROS_DE_FALLBACK` com a mesma limpeza/ampliação — `chamar_gemini` já usava
chamada única, sem o bug do multiturn, só tinha os modelos mortos na lista).
**TASK-055 — Alterações de código:** `services/validacao_ia.py` (`chamar_openai`/`chamar_claude`,
mesmo contrato de `chamar_gemini`; `MODELOS_RESERVA_OPENAI`/`MODELOS_RESERVA_CLAUDE`, Claude com
Haiku primeiro e Sonnet como reserva de qualidade); `routers/validacao.py` (`_preparar_ia` ganhou
dispatch por provedor — lê `ai_provider` salvo, resolve a chave certa por header/config próprios
`X-OpenAI-Key`/`openai_api_key` e `X-Anthropic-Key`/`anthropic_api_key`, e escolhe a função de
chamada pelo NOME via `globals()` pra preservar a testabilidade existente — "modelo" do cabeçalho do
prompt salvo só é usado pro Gemini, nunca pra OpenAI/Claude); `routers/ai_chat.py` (`resolver_credencial`
e `_chave_padrao` ganharam o parâmetro `provider`; `gemini_chat` ganhou branches reais de streaming
pra `openai` e `claude`/`anthropic`, com histórico e `system_instruction` aplicados do mesmo jeito
que no Gemini; `GET /models` ganhou listagem fixa para Claude e passou a usar `X-OpenAI-Key` próprio
em vez de reaproveitar a chave do Gemini); `models.py` (comentário do `ChatRequest.provider`
documentando o terceiro valor); `requirements.txt` (`anthropic` adicionado); `.env.example`
(`OPENAI_API_KEY`/`ANTHROPIC_API_KEY` documentadas); `static/resumo.html` (seletor de provedor com
3 botões, seções `#section-openai`/`#section-claude` novas, modelo padrão do Claude pré-selecionado);
`static/resumo.js` (`PROVIDER_CAMPOS`, troca de seção ao clicar no provedor, `sendToGemini` provider-
aware — chave/modelo/headers conforme o provedor salvo — e **bug corrigido**: o botão Salvar gravava
`ai_provider: 'gemini'` fixo, agora grava o provedor realmente escolhido).
Testes: `tests/test_ai_chat.py` (23, novo — chat completo: Gemini sem sessão, histórico no `contents`,
fallback em erro de multiturn/cota, listas sem modelos mortos, branches OpenAI/Claude, `/models` da
Claude, precedência de chave, UI estática do seletor e do bug corrigido) e 14 testes novos em
`tests/test_validacao_ia.py` (`chamar_openai`/`chamar_claude` unitários com fake de SDK, dispatch de
provedor em `_preparar_ia`, listas sem modelos mortos). Nenhum teste faz chamada de rede real —
SDKs (`google.genai`, `openai`, `anthropic`) sempre mockados. Suíte completa (843 testes) sem
regressão. Smoke test real-server + Playwright (uvicorn real numa thread, SDKs de IA mockados em
processo, banco SQLite temporário, Chromium via `executable_path` explícito — o download da revisão
esperada pelo Playwright foi bloqueado pelo proxy deste sandbox, usada uma revisão já presente no
ambiente): login real pela UI, chat respondendo à mensagem simples e à mensagem exata do bug
reportado COM histórico prévio (confirmado sem "[ERRO]"/"multiturn"), troca de provedor no modal
mostrando a seção certa a cada clique, modelo padrão do Claude pré-selecionado, `ai_provider` salvo
corretamente como "claude" (bug confirmado corrigido pelo navegador, não só por teste estático) e
provedor salvo restaurado ao reabrir o modal.
**Pendências explícitas para o usuário** (sem chave de API real de Gemini/OpenAI/Anthropic
disponível neste ambiente de implementação): (1) confirmar os IDs de modelo Gemini
(`gemini-3.1-flash-lite`/`gemini-3.6-flash`/`gemini-3.5-flash`) contra `GET /api/gemini/models` com
uma chave real; (2) confirmar que `claude-haiku-5-5`/`claude-sonnet-5-5` existem e respondem na
conta Anthropic do usuário (uma fonte de terceiros consultada nesta implementação dava o Haiku 5.5
como ainda não lançado em 08/10/2026 — tratado como ruído de pesquisa, não como motivo para desviar
do ID pedido explicitamente, mas vale confirmar); (3) os modelos padrão/reserva da OpenAI
(`gpt-4o-mini`/`gpt-4o`) foram uma escolha razoável desta implementação, não um pedido explícito do
usuário — vale confirmar ou trocar. Ver `.ai/tasks/TASK-054-08-10-2026.md`,
`.ai/tasks/TASK-055-08-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-053 — usuário trouxe o ajuste existente "AJUSTE DO (2)" (um `substituir` simples que
removia "(2)" do Cabos) e pediu pra ele passar a: quando a bitola do cabo bate com a bitola do
neutro "(2)", juntar o N na fase da mesma linha; quando a bitola diverge, tirar o "(2)" da linha
original e criar uma linha nova separada só com o neutro, reusando o comprimento capturado; quando a
fase já tem "N", só tirar o "(2)" sem duplicar. Investigação: 2 das 3 transformações já eram
alcançáveis com `substituir` + backreferences de regex; criar a linha nova dinâmica não era possível
com nada existente (`adicionar_linha` só aceita texto fixo, sem regex, insere uma vez só por
execução, sem suporte a `quando`) — gap explicado ao usuário, que autorizou implementar e mesclar.
**Alterações de código:** `services/ajustes_planilhas.py` — nova ação `criar_linha_derivada`
(`{"de": {"regex"}, "ativo_novo", "operacao_nova"?, "entidade_nova"?, "posicao"?, "quando"?,
"apenas_se_nao_existir"?}`): pra cada linha que casar com `de`, insere uma linha NOVA logo
depois/antes dela com `ativo_novo` resolvido via backreferences do match daquela linha (nunca de
outra); reusa `_novo_erro_c1` (mesmo guarda de contrato Camada 1 do `adicionar_linha` — linha
inválida é descartada, não inserida) e `_ops_filtro`/`_alvos`/`_quando` já existentes; itera um
snapshot pra nunca reavaliar a linha recém-criada na mesma execução (sem risco de crescimento em
cadeia). Campo `operacao_nova` reaproveitado de propósito (mesmo nome usado por outras ações) pra
ganhar validação genérica já existente sem código duplicado. Editor da gaveta
(`static/painel_ajustes.js`) e manual (`data/manual_regras_e_ajustes.md`) atualizados com a nova
ação, usando o exemplo real do "(2)" do usuário. Decisão: NÃO adicionada ao vocabulário do prompt de
correção por IA (`data/validacoes/ajustar-planilhas.md`) — fora do escopo deliberadamente limitado
desse prompt (máx. 5 ações, correções simples).
Testes: 18 novos em `tests/test_ajustes_planilhas.py` (ação isolada, `posicao`, filtro por `quando`,
`apenas_se_nao_existir`, descarte de linha inválida, não-reprocessamento da linha recém-criada,
`operacao_nova`/`entidade_nova`, validação de schema, `descrever_acao`, e um teste de integração com
a regra completa de 4 ações reproduzindo os três exemplos exatos do pedido). Suíte completa (806
testes) sem regressão. Smoke test real-server (uvicorn em processo, DB SQLite temporário via
`database.DB_PATH` patcheado, nunca `banco_resumo.db`) + Playwright: 3 linhas de Cabos com os
exemplos do usuário, editor da gaveta renderizado com os campos da nova ação, pré-visualização
confirmando os três resultados exatos ("CA 2 ABCN 35 m", "CA 1/0 ABC 35 m" + linha nova "CA 2 N 35
m", "CA 2 AN 35 m"). Ver `.ai/tasks/TASK-053-08-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-052 — usuário pediu análise e estratégia (depois autorizou implementar) pra editar
a base técnica (`tabela_orcamento_master`) escopada por projeto — hoje misturada numa tabela única,
campo Projeto como texto livre. Análise sobre o CSV real de produção (2.646 linhas) revelou que
`projeto` já suporta mais de um valor por linha via `/` (108 linhas reais `"PARAIBA/PARAIBANOVO"`).
Pedido final: "projetos totalmente manipuláveis de forma separada... editando inclusive as linhas
compartilhadas".
**Alterações de código:** `services/sync_service.py` — `migrar_projetos_compartilhados()` (divide
toda linha com `/` em cópias exclusivas por projeto, local e Supabase, cada um a partir da própria
consulta); `normalizar_projeto`/`validar_linhas_do_projeto`/`filtrar_linhas_por_categoria` (regra de
comparação de projeto extraída uma única vez). `routers/orcamento.py` — `GET /dados` ganhou
`projeto`/`genericas`/`nao_reconhecido` opcionais; `POST /salvar` ganhou `projeto` opcional que
escopa o DELETE (achado durante a implementação: tinha o mesmo risco sem filtro de projeto da
master, só que na cópia pessoal do usuário). `routers/admin.py` — `upload-master`/`sync-master-all`
ganharam `projeto` opcional (DELETE escopado por igualdade exata, local e Supabase, valida que toda
linha pertence ao projeto); novo `POST /admin/migrar-projetos-compartilhados`. `models.py` —
`SalvarOrcamentoRequest.projeto` opcional. `static/orcamento.html` — seletor de projeto + abas
(Projeto selecionado/Comuns a todos/Não reconhecido), campo Projeto travado (`disabled`) exceto na
aba de corrigir typo, botão de migração. `scripts/schema_supabase.sql` — índice opcional em
`projeto` (não obrigatório, sem mudança de schema).
Testes: 18 novos em `tests/test_orcamento_projeto.py` (migração, idempotência, filtro por
categoria, DELETE escopado em upload-master/sync-master-all/salvar, Supabase simulado). Suíte
completa (788 testes) sem regressão. Smoke test real-server + Playwright: populou as 3 categorias
+ uma linha compartilhada, confirmou a visão por projeto e o campo travado, rodou a migração ao
vivo (linha compartilhada virou duas cópias, cada uma só na visão do seu projeto) e confirmou que
importar um CSV escopado em PARAIBA não afeta RONDONIA nem a cópia de PARAIBANOVO. Ver
`.ai/tasks/TASK-052-08-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-051 — usuário pediu que erros na tabela Outros fossem sinalizados pra evitar erros
em grandes obras; depois refinou para disparar ao clicar em Ajustar, Validar ou Montar Orçamento,
bloqueando mas permitindo "continuar mesmo assim", sempre ativo e automático. Achado: Validar já
cobria os dois sinais (Camada 1 de contrato + ativo não encontrado) por padrão; faltava ligar a
mesma checagem em Ajustar (não validava nada) e tornar obrigatória em Montar Orçamento (só validava
com a preferência opcional ligada).
**Alterações de código:** `static/resumo.js` — `executarValidacao` ganhou o parâmetro opcional
`somenteContrato` (quando `true`, força `{det:true, dominio:false, ia:false, pularIa:true}` em vez
de `lerModos()`, resto da função inalterado); nova `checarInconsistenciasBasicas()` (chama
`executarValidacao(true)`, mostra o painel via `cicloValidacao(res, true)` só se houver achado de
erro/aviso, devolve se o usuário confirmou "continuar mesmo assim"); `btnAjustar` passou a chamar
essa checagem antes de abrir a gaveta; `btnMontarOrcamento` passou a chamá-la sempre, antes da
checagem opcional mais completa já existente (inalterada). `btnValidar` sem mudança.
Testes: suíte completa (770 testes) sem regressão — nenhuma mudança de backend. Smoke test
real-server (uvicorn em processo, DB SQLite temporário, nunca `banco_resumo.db`) + Playwright:
linha de Outros com quantidade não numérica bloqueou Ajustar e Montar Orçamento (mesmo com a
preferência desligada) mostrando a mensagem certa no painel; "continuar mesmo assim" seguiu
normalmente; linha com ativo não encontrado na base técnica também bloqueou; linha sem
inconsistência (ativo real da base técnica, sem pendência de vínculo) abriu a gaveta/montou o
orçamento direto, sem painel. Ver `.ai/tasks/TASK-051-07-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-050 — usuário relatou que quantidade decimal com
vírgula em Outros (ex.: `"0,7-M335"`) não funciona. Investigado: dos quatro parsers independentes
de Outros no projeto, só o da Totalizadora não aceitava vírgula.
**Alterações de código:** `static/resumo.js:4601,4609` (`syncTotalizadora`: regex `[.,]` em vez de
só `\.`, `.replace(',', '.')` antes do `parseFloat`); `services/autonomo/totalizadora.py:19,181`
(`_RE_OUTROS` com `[.,]`; `.replace(",", ".")` antes de `js_parse_float`, porte fiel — os dois
precisam mudar juntos pra manter a paridade testada contra o JS real).
Testes: 2 novos em `tests/test_autonomo_totalizadora.py` (decimal com vírgula, determinístico e
comparado contra o JS real via oráculo Node), mais um caso decimal adicionado ao conjunto de dados
do teste de fuzz existente. Suíte completa (770 testes) sem regressão. Smoke test real-server
(uvicorn em processo, DB SQLite temporário, nunca `banco_resumo.db`) + Playwright na tela de
verdade: digitou `"0,7-M335 *0,5-TR3 2-U4"` na célula Ativo da tabela Outros, confirmou via DOM que
a Totalizadora mostra `M335` qtd `0.7`, `TR3` qtd `-0.5`, `U4` qtd `2`. Ver
`.ai/tasks/TASK-050-07-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-049 — usuário tentou combinar `código:qtd` (TASK-048) com "mesma quantidade de
outro ativo" esperando "duas vezes a quantidade de U4, um código negativo e outro positivo"; não
funcionou, pois `qtd` própria substitui a compartilhada por um valor fixo. Confirmado "não podemos
adicionar a lógica do fator?".
**Alterações de código:** `services/ajustes_planilhas.py` (item da lista aceita também `{"ativo":
código, "fator"?: número}` — MULTIPLICA a mesma base da `qtd` compartilhada em vez de substituí-la;
`"qtd"` e `"fator"` no mesmo item são mutuamente exclusivos; nova `_qtd_base()` extrai a magnitude
não escalada, reaproveitada por `_qtd_dinamica()` [TASK-045, refatorada, comportamento idêntico];
`descrever_acao()` com frase para item com fator próprio); `static/painel_ajustes.js` (sintaxe
`código:xN` no mesmo campo "códigos", prefixo `x` distingue fator de quantidade fixa).
Testes: 6 novos em `tests/test_ajustes_planilhas.py` (fator próprio com base dinâmica — pedido real
do usuário —, fator com base literal, lista mista, base zero, validação de schema, frase em
português). Suíte completa sem regressão. Smoke test real-server (uvicorn em processo, DB SQLite
temporário via `database.DB_PATH` patcheado, nunca `banco_resumo.db`) + Playwright confirma o fluxo
completo pela UI (sintaxe `código:xN`, modelo em memória e frase ao vivo corretos). Ver
`.ai/tasks/TASK-049-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-048 — logo após a TASK-047, usuário perguntou se a
lista de códigos aceita mais de um fator; confirmado o pedido real: "quantidades diferentes por
código pra diminuir o número de regras".
**Alterações de código:** `services/ajustes_planilhas.py` (um item da lista de `ativo` aceita
`{"ativo": código, "qtd"?: número}` — quantidade PRÓPRIA, substituindo a `qtd` compartilhada só
para aquele código; itens string continuam usando a compartilhada, os dois formatos podem ser
misturados na mesma lista; `descrever_acao()` com frase para lista mista); `static/painel_ajustes.js`
(novos helpers `ajListaAtivoParaTexto`/`ajTextoParaListaAtivo`, sintaxe `código:qtd` no mesmo campo
"códigos", sem seletor de modo novo).
Testes: 7 novos em `tests/test_ajustes_planilhas.py` (quantidade própria por código — pedido real do
usuário —, lista mista com item simples, item dict sem `qtd`, interação com `se_ja_existe`,
validação de schema, frase em português). Suíte completa (762 testes) sem regressão. Smoke test
real-server (uvicorn em processo, DB SQLite temporário via `database.DB_PATH` patcheado, nunca
`banco_resumo.db`) + Playwright confirma o fluxo completo pela UI (sintaxe `código:qtd`, modelo em
memória e frase ao vivo corretos). Ver `.ai/tasks/TASK-048-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-047 — logo após a TASK-046, usuário perguntou se
dava pra adicionar uma lista de ativos fixos (ex.: `90525, 90542, 92540`) numa única regra. Já era
possível com várias ações `adicionar_ativo` no mesmo ajuste (o array `acoes` já suportava isso desde
a TASK-023), mas o usuário queria algo mais compacto. Confirmado "quantidade igual pra todos" antes
de implementar.
**Alterações de código:** `services/ajustes_planilhas.py` (`ativo` aceita também uma LISTA de
códigos fixos — um token por código, todos com a mesma `qtd`, resolvida uma única vez; nova
`_validar_qtd_adicionar()` extraída pra eliminar duplicação de validação entre o caso de ativo único
e o de lista; `_t_adicionar_ativo` com novo ramo para lista; `descrever_acao()` com frase em
português); `static/painel_ajustes.js` (seletor "ativo" ganhou a opção "lista de códigos", campo de
texto separado por vírgula via `ajCsv`; `qtd` reaproveita sem mudança o seletor fixa/dinâmica da
TASK-045).
Testes: 7 novos em `tests/test_ajustes_planilhas.py` (lista com quantidade fixa negativa — pedido
real do usuário —, sem qtd, com qtd dinâmica, soma dinâmica zero, interação com `se_ja_existe`,
validação de schema, frase em português). Suíte completa (755 testes) sem regressão. Smoke test
real-server (uvicorn em processo, DB SQLite temporário via `database.DB_PATH` patcheado, nunca
`banco_resumo.db`) + Playwright confirma o fluxo completo pela UI (alternar "ativo" para "lista de
códigos", preencher códigos separados por vírgula, modelo em memória e frase ao vivo corretos). Ver
`.ai/tasks/TASK-047-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-046 — usuário pediu "caso tenha um trafo mono TR1*
adicione com a mesma quantidade negativa o texto TR1* acrescido com VP no fim desse texto". O nome
do ativo adicionado precisa ser o código especificamente encontrado na linha (ex.: `TR110`), não um
texto fixo `"TR1*VP"` (curinga de busca não é um código válido).
**Alterações de código:** `services/ajustes_planilhas.py` (`ativo` aceita também `{"igual_a":
SELETOR, "prefixo"?: texto, "sufixo"?: texto}`; `_aplicar_um_ativo()` extraída de
`_t_adicionar_ativo` para reaproveitar em loop, um token por item casado; guard de idempotência
excluindo da busca itens que já carregam o prefixo/sufixo configurado; `descrever_acao()` com frase
em português para o caso dinâmico); `static/painel_ajustes.js` (seletor "ativo: fixo/dinâmico" com
campos "igual a"/"prefixo"/"sufixo"; com ativo dinâmico, `qtd` vira só o campo "fator").
Testes: 8 novos em `tests/test_ajustes_planilhas.py` (ativo dinâmico com quantidade negativa —
pedido real do usuário —, sem fator, com prefixo+sufixo, sem match, vários matches na mesma linha,
interação com `se_ja_existe` incluindo idempotência, validação de schema, frase em português).
Suíte completa (748 testes) sem regressão. Smoke test real-server (uvicorn em processo, DB SQLite
temporário via `database.DB_PATH` patcheado, nunca `banco_resumo.db`) + Playwright confirma o fluxo
completo pela UI (alternar "ativo" para dinâmico, preencher seletor/sufixo/fator, modelo em memória
e frase ao vivo corretos). Mesmo achado colateral da TASK-045 reencontrado (guard de contrato
pré-existente trata mal código hifenado + token negativo — item 31 em "Problemas conhecidos"), não
corrigido, fora do escopo. Ver `.ai/tasks/TASK-046-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-045 — dentro de um contexto (TASK-044), usuário
pediu uma regra de ajuste "se tem U3 adicione em mesma quantidade 90277 negativo". Confirmado com o
usuário que U3 varia de quantidade (`1-U3`, `2-U3`, `3-U3`...) antes de implementar, já que
`adicionar_ativo.qtd` só aceitava número fixo.
**Alterações de código:** `services/ajustes_planilhas.py` (`qtd` aceita
`{"soma": SELETOR, "fator"?: número}`; nova `_qtd_dinamica()`, reaproveitando `_contexto()`/`_casa()`
já existentes; `_t_adicionar_ativo` resolve a soma antes de aplicar, no-op se soma=0;
`descrever_acao()` com frase em português para o caso dinâmico); `static/painel_ajustes.js`
(seletor "quantidade: fixa/dinâmica" com campos "soma de"/"fator").
Testes: 8 novos em `tests/test_ajustes_planilhas.py` (quantidade dinâmica negativa — pedido real do
usuário —, sem fator, fator≠1, soma zero, soma de `@GRUPO`, interação com `se_ja_existe`, validação
de schema, frase em português). Suíte completa (740 testes) sem regressão. Smoke test real-server +
Playwright confirma o fluxo completo pela UI (trocar pra quantidade dinâmica, preencher seletor e
fator, modelo em memória correto). Achado colateral não corrigido (fora do escopo): guard de
contrato pré-existente trata mal código hifenado + token negativo — ver item 31 em "Problemas
conhecidos". Ver `.ai/tasks/TASK-045-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-044 — usuário pediu para cadastrar "contextos" dentro de um mesmo projeto (ex.:
"obras de 34,5kV"), cada um com seu próprio conjunto de ajustes ligados/desligados/sobrescritos,
selecionáveis por um seletor na linha de totais. Decisões do usuário: terceira camada de overlay
(poder completo, não só liga/desliga), desenho genérico (pensado para um dia servir Regras de
Domínio também), e trocar de contexto não recalcula nada na hora — só define o que roda na próxima
vez que clicar em "Ajustar".
**Alterações de código:** tabelas novas `contextos`/`ajustes_contextos`/
`ajustes_contextos_historico` (`database.py`, `scripts/schema_supabase.sql`); novo
`services/contextos.py` (CRUD de metadados); `services/repo_json.py` (nova `RepoJsonContexto`,
chave composta, sem alterar `RepoJson`); `routers/validacao_ajustes.py` (`resolver()` em cadeia —
chama `services/ajustes_camadas.py::efetivo()` duas vezes sem alterá-la —, rotas de CRUD de
contexto, campo `contexto` opcional em `obter`/`salvar`/`preview`/`preview-lote`); `static/resumo.html`
(seletor "Contexto" na linha de totais); `static/resumo.js` (`contextoSelecionado()`,
`carregarContextosAjustes`, criar/excluir contexto, persistência por projeto); `static/painel_ajustes.js`
(`ajContexto()`, editor da gaveta context-aware, Histórico/Restaurar desabilitados em modo contexto).
Escopo: só Ajustes; modo autônomo e histórico/reverter por contexto ficaram fora desta rodada.
Testes: `tests/test_ajustes_contextos.py` (11, novo) — CRUD, cadeia, independência entre contextos,
regressão byte a byte sem `contexto`, `preview-lote` respeitando o contexto; 2 mocks ajustados em
`tests/test_ajustes_lote.py` para a nova assinatura opcional. Suíte completa (732 testes) sem
regressão. Smoke test real-server + Playwright confirma o fluxo completo pela UI (criar contexto,
editar na gaveta, salvar, projeto permanece intacto). Ver `.ai/tasks/TASK-044-06-10-2026.md` e
`.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-043 — usuário perguntou se o programa conseguia ler `.dwg`; confirmado que não
diretamente (`ezdxf` só lê `.dxf`, formato é binário proprietário) e pediu para o próprio programa
converter internamente usando uma ferramenta online. Decisões do usuário: serviço CloudConvert
(API v2) e credencial no mesmo padrão da chave do Gemini (env padrão do sistema + chave do usuário,
persistida no servidor só depois de confirmada por um uso com sucesso).
**Alterações de código:** novo `services/cloudconvert_service.py` (`converter_dwg_para_dxf`, I/O
real via `httpx`, sempre mockado em teste); `routers/upload.py` (resolução de credencial —
header `X-CloudConvert-Key` > `configuracoes` > env — e dispatch de `.dwg` em `/upload` e
`/extract-local`); `routers/health.py` (`cloudconvert_key_source`); `services/autonomo/pipeline.py`
(`.dwg` em `EXTENSOES`, convertido antes de `ler_arquivo`); `static/index.html`/`script.js` (`.dwg`
aceito no input, botão "Chave DWG" + modal); `requirements.txt` (`httpx` como dependência direta).
Testes: `tests/test_cloudconvert_service.py` (9, novo), `tests/test_upload_dwg.py` (10, novo),
`tests/test_autonomo_pipeline.py` (+3) — `httpx` sempre mockado, nenhuma chamada de rede real;
`tests/conftest.py` passou a zerar `CLOUDCONVERT_API_KEY` também. Suíte completa (721 testes) sem
regressão. Smoke test real-server + Playwright confirma a UI nova (botão, modal, salvar, `accept`)
sem erros de JS. Ver `.ai/tasks/TASK-043-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-042 — pedido do usuário para tornar as
`regras_vinculacao` editáveis numa UI dentro
do modal de vinculação, e para acessar o ativo composto (cabo+estrutura vinculados, ex. `CAA2_U4`)
a partir de regras com formato amigável, também dentro do modal. Decisão: não estender o motor de
Ajustes (roda antes do vínculo/Totalizadora existirem) — em vez disso, dar UI aos dois mecanismos
já existentes no lugar certo.
**Alterações de código:** `static/resumo.html` (duas seções accordion novas dentro de
`#modal-vinculacao`: `#table-vinc-regras` e `#table-vinc-conectores`), `static/resumo.js`
(`toggleVincRegras`/`renderRegrasVinculacaoTable`/`updateRegraVinculacaoRow`/
`adicionarRegraVinculacao`/`excluirRegraVinculacao`/`salvarRegrasVinculacaoNuvem` sobre o endpoint
já existente `/api/regras-vinculacao`; `toggleVincConectores`/`renderRegrasConectoresTable`/
`updateRegraConectorRow`/`adicionarRegraConector`/`excluirRegraConector`/`_splitAtivoVinculo` sobre
a mesma tabela de Regras de Conversão da Totalizadora, `origem: VINCULO`). Nenhum endpoint/tabela
novo, nenhum arquivo de backend tocado.
Testes: smoke test real-server + Playwright (DB temporário, nunca o `banco_resumo.db`) — adicionar/
editar/salvar nas duas seções persiste corretamente (confirmado via `GET` de volta nos dois
endpoints), e uma linha inválida é rejeitada pelo backend com erro visível via toast, sem poluir o
array salvo. Ver `.ai/tasks/TASK-042-06-10-2026.md` e `.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-039/040/041 — pedido do usuário "garantir que os dados estejam sempre disponíveis.
E em caso de perda de conexão os dados se mantenham com a última versão carregada para trabalho",
motivado pelo relato "a conexão com o Supabase está se perdendo após um tempo". Causa raiz
confirmada: cliente Supabase era um singleton nunca recriado, e toda falha de rede era engolida
sem log em 4 routers.
**Alterações de código:** `services/supabase_client.py` (TTL proativo de 180s em `get_supabase()`,
nova `registrar_falha(contexto, exc)` com reset reativo classificado por tipo de exceção),
`services/connectivity_monitor.py` (asyncio corrigido via `run_coroutine_threadsafe`, reset do
cliente na transição offline→online, sem restrição de `APP_MODE`), `app.py` (novo startup hook
`_iniciar_monitor_conectividade`), `routers/obras.py`/`recs.py`/`projetos.py`/`admin.py` (16 pontos
`except Exception: pass` → `registrar_falha`), `static/resumo.html`/`resumo.js` (novo indicador
visual de conectividade), `tests/test_supabase_client.py` (novo, 14 testes).
Testes: `pytest tests/test_supabase_client.py` (14/14) + `pytest tests/` completo (699 testes, sem
regressão) + smoke test real-server (startup sem crash, `/api/health` normal) + verificação
Playwright do indicador (estado inicial oculto, sem erros de JS). Ver
`.ai/tasks/TASK-039-05-10-2026.md`, `TASK-040-05-10-2026.md`, `TASK-041-05-10-2026.md` e
`.ai/CHANGELOG.md`.

Entrada anterior (mantida para histórico): TASK-038 — pedido do usuário por um ajuste que, achando
TR110 (trafo mono) na linha, adiciona vários ativos, um deles negativo (`*1-PR`, "linha viva"). A
ação `adicionar_ativo` exigia `qtd > 0` e, mesmo aceitando, geraria um `-` literal que o cálculo de
Outros não lê como sinal. Alterações: `services/ajustes_planilhas.py` (`validar_acoes` aceita `qtd`
negativo; `_num` lê um token existente com `*`; nova `_fmt_qtd()` gera o prefixo `*` corretamente),
`data/manual_regras_e_ajustes.md`. Ver `.ai/tasks/TASK-038-05-10-2026.md`.

Entrada anterior (mantida para histórico): TASK-037 — última correção da cadeia de 4 bugs que
impediam o vínculo automático por coordenada (TASK-032) de funcionar de verdade (dígito do tipo,
ativo composto, DXF descartando coordenada, e o `static/script.js` não repassando `_x`/`_y` para
o Resumo). Com os 4 corrigidos, confirmado fim a fim com um DXF real. A funcionalidade de vínculo
(TASK-032/033/034/036/037) está completa e funcional nos dois modos (manual e autônomo). Ver
`.ai/tasks/TASK-037-03-10-2026.md`.

Entrada anterior (mantida para histórico): TASK-036 — incorpora o vínculo cabo↔estrutura/poste ao
modo autônomo; achou e corrigiu 3 dos 4 bugs acima. Alterações: `services/autonomo/montagem.py`,
novo `services/autonomo/vinculacao.py`, `services/autonomo/pipeline.py`,
`services/autonomo/totalizadora.py`, `services/dxf_service.py`, `static/resumo.js`. Ver
`.ai/tasks/TASK-036-03-10-2026.md`.

Entrada anterior (mantida para histórico): TASK-035 — filtro por projeto no histórico do modo
autônomo. Alterações: `services/autonomo/execucoes.py` (`listar()` ganhou o parâmetro `projeto`),
`routers/autonomo.py`, `static/autonomo.html`, `static/autonomo.js`. Ver
`.ai/tasks/TASK-035-03-10-2026.md`.

Entrada anterior (mantida para histórico): TASK-032/033/034 — vínculo cabo↔estrutura/poste, validação
do vínculo e ativo composto consumido pelas Regras de Conversão, a pedido do usuário ("Implemente. E
refine."). Renumeradas de TASK-009/010/011 por colisão com tarefas já mescladas em `main` por outra
sessão. Alterações: `services/pdf_service.py` (coordenadas `_x`/`_y`), `config.py`,
`data/regras_vinculacao_seed.json`, `database.py` (tabela `regras_vinculacao` + seed),
`routers/regras_vinculacao.py`, `app.py`, `scripts/schema_supabase.sql`, `static/resumo.html`,
`static/resumo.js`. Ver `.ai/tasks/TASK-032-02-10-2026.md`, `TASK-033-02-10-2026.md`,
`TASK-034-02-10-2026.md`.
- [x] **TASK-091** (pedido de 2026-10-27): Mapa do vínculo com a geometria real (REDE_MT/BT e postes do DXF). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-091-27-10-2026.md`.
- [x] **TASK-092** (pedido de 2026-10-27): Cabos: Fases/Tensão/Nível a partir do texto original + filtros nas regras. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-092-27-10-2026.md`.
- [x] **TASK-093** (pedido de 2026-10-27): Estruturas com 1 cabo real + 1 fictício opcional (SI3). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-093-27-10-2026.md`.
- [x] **TASK-094** (pedido de 2026-10-27): Estruturas por poste em blocos lado a lado (várias estruturas por linha de Outros). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-094-27-10-2026.md`.
- [x] **TASK-095** (pedido de 2026-10-27): Vínculo só com operação I/M (*I/*M) e estruturas fictícias no cabo. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-095-27-10-2026.md`.
- [x] **TASK-096** (pedido de 2026-10-27): Estrutura com parâmetros repetidos (N4 com dois `cabo`) preenchidos pelos cabos vinculados. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-096-27-10-2026.md`.
- [x] **TASK-097** (pedido de 2026-10-27): Outros: delimitador só ", "; ativo com espaço (CE3 PR) é um item. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-097-27-10-2026.md`.
- [x] **TASK-098** (pedido de 2026-10-27): Leitor: cabo com tensão de ponto decimal (`3XS1/0-13.8KV 35 M`) não era reconhecido. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-098-27-10-2026.md`.
- [x] **TASK-099** (pedido de 2026-10-27): Script de vínculo por coordenadas com reserva por sorteio (modo `aleatorio`, `completar`). CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-099-27-10-2026.md`.
- [x] **TASK-100** (pedido de 2026-10-27): Resultado: cor por TIPO MDO (N mais escuro, M mais claro) no REC e na SAP. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-100-27-10-2026.md`.
- [x] **TASK-101** (pedido de 2026-10-27): Vínculo: `cabo` (descrição completa) × `tipocabo` (VALOR DE CABO); investigação do padrão A. CONCLUÍDA em 2026-10-27. Ver `.ai/tasks/TASK-101-27-10-2026.md`.
- [x] **TASK-102** (pedido de 2026-10-28): Base de Orçamento aceita declaração com condições (`N1=N1(poste=%D,tipocabo=A)`), apelido junto da declaração (`B1-MT`) e `cabo2`. CONCLUÍDA em 2026-10-28. Ver `.ai/tasks/TASK-102-28-10-2026.md`.
- [x] **TASK-105** (pedido de 2026-11-02): O cálculo avisa o que o formato antigo de Outros descarta (`1-U3-TM`: token sem par, quantidade não numérica, `-` no ativo). CONCLUÍDA em 2026-11-02. Ver `.ai/tasks/TASK-105-02-11-2026.md`.
- [x] **TASK-107** (pedido de 2026-11-04): Base de Orçamento ganha a coluna ARRED (NORMAL / INTEIRO / CIMA / BAIXO) — arredonda a quantidade de cada uso da linha (ex.: espaçador 1 a cada 8 m, para cima). CONCLUÍDA em 2026-11-04. Ver `.ai/tasks/TASK-107-04-11-2026.md`.
- [x] **TASK-108** (pedido de 2026-11-04): Ativo cadastrado com colchetes (`[S336,4]`, `[CAZ 7,94]`) é lido como nome literal (vírgula, espaço e qualquer caractere), na Base e nos pedidos. CONCLUÍDA em 2026-11-04. Ver `.ai/tasks/TASK-108-04-11-2026.md`.
- [x] **TASK-109** (pedido de 2026-11-04): FATOR I/R da Base em função de parâmetro (fórmula `=NUM(fios)/8`). CONCLUÍDA em 2026-11-04. Ver `.ai/tasks/TASK-109-04-11-2026.md`.
- [x] **TASK-110** (pedido de 2026-11-05): Ativo composto na Base (`N1C:=N1(C) + 2*N2(C)`) agrupa ativos, com parâmetros e quantidade por item. CONCLUÍDA em 2026-11-05. Ver `.ai/tasks/TASK-110-05-11-2026.md`.
- [x] **TASK-111** (pedido de 2026-11-05): Novo layout da tela Resumo (painéis laterais fixáveis, barra de título/modais, tabelas com linhas vazias estilo Excel, colar várias linhas com operação herdada, exportar JSON da obra). CONCLUÍDA em 2026-11-05. Ver `.ai/tasks/TASK-111-05-11-2026.md`.
- [x] **TASK-112** (pedido de 2026-11-05): Parâmetro usado só na fórmula do FATOR (não declarado no ativo) salva com aviso em vez de recusar. CONCLUÍDA em 2026-11-05. Ver `.ai/tasks/TASK-112-05-11-2026.md`.
- [x] **TASK-113** (pedido de 2026-11-05): Parâmetro usado só na fórmula do FATOR (não declarado) passa a ser aceito no pedido por nome (`CERCA(fios=8F)`). CONCLUÍDA em 2026-11-05. Ver `.ai/tasks/TASK-113-05-11-2026.md`.
- [x] **TASK-114** (pedido de 2026-11-05): Parâmetro declarado com padrão e usado só em fórmula de FATOR não exige grupo e aceita qualquer valor (caso CERCA/tipo). CONCLUÍDA em 2026-11-05. Ver `.ai/tasks/TASK-114-05-11-2026.md`.
- [x] **TASK-115** (pedido de 2026-11-05): Parâmetro usado em fórmula de FATOR aceita qualquer valor mesmo com grupos que citam só alguns (caso ATERINT/tipo). CONCLUÍDA em 2026-11-05. Ver `.ai/tasks/TASK-115-05-11-2026.md`.
- [x] **TASK-116** (pedido de 2026-11-06): Resumo da rede — neutro não entra na Média; cabo sem comprimento usa a linha de baixo. CONCLUÍDA em 2026-11-06. Ver `.ai/tasks/TASK-116-06-11-2026.md`.
- [x] **TASK-117** (pedido de 2026-11-06): Limpar Tudo esvazia também os modais (Ramais, Conexões, geradores) e configuração da barra de modais por projeto (ocultar/ordenar/excluir/copiar). CONCLUÍDA em 2026-11-06. Ver `.ai/tasks/TASK-117-06-11-2026.md`.
- [x] **TASK-118** (pedido de 2026-11-06): Resumo da rede usa o comprimento do cabo da linha de baixo (`P 50` + `CAZ9,5 abc 50 m`) e Importar JSON abre direto o diálogo Carregar/Adicionar/Subtrair. CONCLUÍDA em 2026-11-06. Ver `.ai/tasks/TASK-118-06-11-2026.md`.
- [x] **TASK-120** (pedido de 2026-11-06): Base de orçamento fora de ordem após Importar Tabela Master — sincronização com o Supabase passa a ordenar por id. CONCLUÍDA em 2026-11-06. Ver `.ai/tasks/TASK-120-06-11-2026.md`.
- [x] **TASK-121** (pedido de 2026-11-09): Rede adaptativa (proxy × direto × offline, só desktop) + cópia local do banco (inclui contas) para usar offline. CONCLUÍDA em 2026-11-09. Ver `.ai/tasks/TASK-121-09-11-2026.md`.
- [x] **TASK-122** (pedido de 2026-11-09): Cascata sem descrição (ativo → componente → código), validação C1-BASE só pelo nome + C1-PARAM para parâmetros, dica de parâmetros ao digitar `(` em Outros. CONCLUÍDA em 2026-11-09. Ver `.ai/tasks/TASK-122-09-11-2026.md`.
- [x] **TASK-123** (pedido de 2026-11-10): Totalizadora entende o ativo separado dos parâmetros (vermelho = nome inexistente, âmbar = parâmetros com erro), validação usa a mesma base do cálculo e valida parâmetros de apelidos. CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-123-10-11-2026.md`.
- [x] **TASK-124** (pedido de 2026-11-10): Poste cadastrado com o nome compacto como ativo (`121000R, R12/1000`) também é reconhecido e preenche o parâmetro `poste` (formato antigo, abreviado e compacto). CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-124-10-11-2026.md`.
- [x] **TASK-125** (pedido de 2026-11-10): Modal de vinculação lista também as linhas de Outros ainda sem classificação (entidade 0) que têm ativo. CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-125-10-11-2026.md`.
- [x] **TASK-126** (pedido de 2026-11-10): Modal de vinculação lista as estruturas mesmo sem cabos (cabos fictícios). CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-126-10-11-2026.md`.
- [x] **TASK-127** (pedido de 2026-11-10): Executável com auto atualização pelas Releases do GitHub (Actions compila no Windows; aviso + 1 clique; SHA-256). CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-127-10-11-2026.md`.
- [x] **TASK-128** (pedido de 2026-11-10): Desktop sem "recusou a conectar" na abertura, campos de chave fora das heurísticas de senha, telas abertas dentro do programa (Montar Orçamento etc.) e dica de ativo sem falso "não encontrado". CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-128-10-11-2026.md`.
- [x] **TASK-129** (pedido de 2026-11-10): ")" completado no ativo (Enter/sair) e descrição + filtro da Base de Orçamento ao importar REC / modo comparação. CONCLUÍDA em 2026-11-10. Ver `.ai/tasks/TASK-129-10-11-2026.md`.
- [x] **TASK-134** (pedido de 2026-11-11): Ativo composto com parâmetros (`CF(cabo,cabo2):=…`) e grupo que chama ativos (`CHAVE_FACA(cabo=%S04%):=TERM(cabo)`). CONCLUÍDA em 2026-11-11. Ver `.ai/tasks/TASK-134-11-11-2026.md`.
- [x] **TASK-136** (pedido de 2026-11-11): Sugestão de ativos/apelidos do projeto ao digitar (botão liga/desliga) e ativo de outro projeto deixa de valer no cálculo. CONCLUÍDA em 2026-11-11. Ver `.ai/tasks/TASK-136-11-11-2026.md`.
