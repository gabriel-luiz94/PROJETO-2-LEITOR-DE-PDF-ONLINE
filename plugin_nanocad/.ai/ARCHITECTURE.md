# ARQUITETURA DO PLUGIN

> Arquitetura do subproduto `plugin_nanocad/`. A da aplicação está em `../../.ai/ARCHITECTURE.md`.

## 1. Camadas

```
┌──────────────────────────── nanoCAD (26: .NET 6+ · 5: .NET Framework 4) ────────────────────────────┐
│  src/Plugin  (depende de hostmgd.dll / hostdbmgd.dll e WinForms)                                      │
│   Aplicacao.cs        IExtensionApplication, regras disponíveis, Sessao por documento (doc.UserData)  │
│   Comandos.cs         [CommandMethod] ORCAMENTO, ORC_* — todo acesso ao desenho passa por comandos      │
│   ExtratorDesenho.cs  DWG → Desenho (textos/MTEXT por parágrafo, blocos de poste, linhas), cor resolvida│
│   PersistenciaDwg.cs  NOD "ORCAMENTO_LEITOR" → Xrecord "OBRA" (JSON em pedaços) + <desenho>.obra.json  │
│   Marcas.cs           P1/V1 e vínculos como gráficos TRANSITÓRIOS (TransientManager; fallback DrawVector)│
│   Telas.cs, PainelObra.cs  WinForms sem designer: início, painel (não modal), tabelas, pop-up         │
│   AtualizacaoPlugin.cs  atualização automática: consulta/baixa em 2º plano, troca a DLL, ORC_VOLTAR_VERSAO │
│   Icones.cs             ícones desenhados (estado, MT/BT, operação, poste; botões) — sem emoji         │
├───────────────────────────────────────────────────────────────────────────────────────────────────────┤
│  src/Nucleo  (SEM CAD — C# 5, .NET 4.0+, sem pacotes)                                                  │
│   Modelo.cs        Desenho* (entrada) · Obra, Poste, Vao, Avulso, Vinculo (saída)                       │
│   MotorLeitor.cs   porte de static/regras_leitor_engine.js                                             │
│   Cores.cs         ACI → RGB, layer TXT_RRGGBB, MTEXT por parágrafo (como services/dxf_service.py)       │
│   Anotacoes.cs     LABEL do cabo, poste compacto (11300D = DT11/300), itens "[qtd ]ativo, …"              │
│   RegrasVinculo.cs porte de services/vinculacao_regras.py (casa, info, pode_vincular, parâmetros)       │
│   LeitorProjeto.cs Ler projeto: textos → redes → vãos → associação → numeração                          │
│   Vinculador.cs    vínculo automático + parâmetros + Conferencia (Ok/Conferir/Erro)                     │
│   Construtor.cs    Construir do zero + ajustes (operação/metros/vínculo manual) + reaplicar no Atualizar │
│   Relatorios.cs    tabelas: conferência, vínculos, ativos com parâmetros                                │
│   ObraArquivo.cs   envelope leitor-obra v1 (CONTRATO) + seção "cad"                                     │
│   RegrasProjeto.cs regras de um projeto (JSON) + catálogo (embutidas / pasta "regras")                  │
│   Json.cs          JSON mínimo (sem System.Text.Json — não existe no .NET 4)                             │
└───────────────────────────────────────────────────────────────────────────────────────────────────────┘
          │ .obra.json (pasta do desenho)                                    ▲ data/*.json (regras, embutidas na DLL)
          ▼                                                                  │
   Aplicação: POST /api/obras/importar → Carregar Obra → orçamento      projeto principal
```

Regra de dependência: **Nucleo não referencia nada do CAD nem de WinForms**. Tudo que é decisão (o que é vão, quem
vincula com quem, estado, o que vai para o arquivo) fica no núcleo e é testado no Linux.


A leitura automática em `Comandos.cs` usa `FonteDxfAtiva` para reutilizar o DXF original quando `DBMOD` indica que o documento está sem alterações. Nos demais casos, `DxfDoDesenho` chama a exportação nativa `Database.DxfOut` do documento ativo. O arquivo temporário é enviado por `ClienteAplicacao.LerDxf` para a rota autenticada `/api/plugin/ler-dxf` e removido ao término da chamada. O plugin associa a geometria às linhas retornadas pela aplicação.

## 1b. Do DWG ao desenho (TASK-004/005/006)

```
DWG ──ExtratorDesenho (CAD)──▶ DesenhoBruto ──MontadorDesenho (núcleo)──▶ Desenho ──LeitorProjeto──▶ Obra
       texto original, cor crua,            cor final (como dxf_service.py),         + Ignorados (com motivo)
       MLEADER, contorno, blocos            parágrafos do MTEXT, postes/redes/guias
                                            conforme ConfigLeitura do projeto
```
O mesmo `DesenhoBruto` sai do conversor de DXF (`tests/oraculo/dxf_para_bruto.py`) e do `ORC_DIAGNOSTICO` → desenhos reais viram teste.

## 2. Ler projeto (LeitorProjeto.Ler)

1. **Textos** ordenados como o leitor de DXF (Y decrescente, depois X; ordenação estável → parágrafos do mesmo MTEXT
   ficam juntos, mesma posição/layer = "mesmo MTEXT" para a vizinhança). Cada um passa por `MotorLeitor.ProcessarEClassificar`.
   Blocos entram como `[BLOCO: nome]` (o leitor de DXF da aplicação também lista).
2. **Redes** seguem o perfil do projeto. COR_MANDA exige uma layer de rede e descarta a cor contraditória. LAYER_MANDA classifica pela layer, com a cor como alternativa. SO_LAYER usa a layer. Cores aceitam ACI, hexadecimal, faixas e listas.
3. **Vãos**: cada rede é cortada nos postes que estão sobre ela (distância ≤ 1,5 × altura típica). Pedaço entre dois
   postes = vão; ponta sem poste = vão com ponta solta (**Erro**). Uma polilinha pode virar vários vãos (`Trecho`).
4. **Associação**: anotação de CABO → vão mais próximo; de POSTE/ESTRUTURA → poste mais próximo; raio = 4 × altura do
   texto, seguindo a guia quando houver. Segunda anotação no mesmo elemento vira **avulso** (Conferir). Anotação de poste
   sem bloco por perto vira poste "só anotação" (Conferir). Outras entidades (≠ 0, CABO, RAMAIS, IP) vão para Outros como avulsos.
5. **Numeração** (`Numerar`): DFS a partir do poste mais à esquerda; em cada poste segue primeiro o vão que mais continua
   a direção de chegada. Resultado no desenho dos mockups: V1 P1-P2, V2 P2-P3, V3 P3-P4, V4 P2-P5, … (teste `Numeracao_segue_a_rede_como_no_mockup`).
   A ponta A de cada vão é a do poste de número menor.
6. **Vínculo** reserva as escolhas manuais, agrupa pontas por poste e considera unidades em ordem de regra. Para lados iguais, prefere o grupo que preenche mais vagas. A ordem dos cabos desempata.
7. **Parâmetros** por estrutura = os da aplicação (`_analisar_base`): `tipocabo` (VALOR DE CABO; consolidado C > P > A),
   `cabo`/`cabo2` (descrição completa), na ordem cadastrada.
8. **Conferência**: Erro = vão sem poste na ponta; Conferir = sem anotação, cabo sem regra, vínculo incompleto,
   estrutura com menos cabos que o mínimo, cabos diferentes, anotação extra/sem bloco. R/*R: Ok ("R não vincula").

### 2b. Auditoria e anotações no DWG

`Nucleo/Auditoria.cs` monta as pendências de leitura. `Plugin/PainelObra.cs` apresenta os itens por poste, aplica filtros e aciona as edições. A seção `cad` do projeto registra as conferências e as escolhas de destino. A tolerância de comprimento vem do campo `auditoria_tolerancia_m` da configuração por projeto.

`Plugin/ComandosNotas.cs` cria, edita ou move MTEXT. `GuiasDeNota.cs` associa a guia à nota e ao alvo por referências no DWG. O extrator e o montador tratam essa geometria como guia do MTEXT associado. `TelaAuditoriaLayers.cs` e `AuditoriaLayersCad.cs` usam as layers de operação do projeto. O modo de análise filtra os MTEXT na viewport do 26 e filtra as marcas no 5. [TASK-028](tasks/TASK-028-19-11-2026.md) e [TASK-029](tasks/TASK-029-19-11-2026.md).

## 3. Contrato — `.obra.json` (ADR-002)

```json
{"formato": "leitor-obra", "versao": 1, "exportado_em": "…", "tipo": "obra", "nome": "Projeto_Rua_das_Flores", "projeto": "081",
 "dados": {
   "cabos":  [{"entidade": "CABO", "operacao": "I", "ativo": "3xA35P(7,94)-13,8kV 45 m", "textoOriginal": "…",
               "_x": 215, "_y": -278, "_geo": [[105,-305],[325,-275]], "_geoTipo": "MT", "vinculoEstruturas": [0, 1]}],
   "outros": [{"entidade": "POSTE", "operacao": "I", "ativo": "9400D, N1, N4", "textoOriginal": "…", "_x": …, "_y": …, "_poste": [325, -275]}],
   "totalizadora": []},
 "cad": {"versao": 1, "origem": "plugin-nanocad", "plugin": "0.6.0", "desenho": "…dwg", "regras": "Pernambuco (081) — Leitor",
         "modo": "ler", "salvo_em": "…", "altura_texto": 8,
         "postes": [{"numero": "P1", "handle": "…", "x": …, "y": …, "texto": "<handle>", "operacao": "I", "operacaoLida": "I",
                     "estruturas": [{"nome": "N1", "cabos": 1, "parametros": {"TIPOCABO": ["P"]}}], "estado": "CONFERIR", …}],
         "vaos": [{"numero": "V1", "linha": "<handle>", "trecho": 0, "pontos": […], "posteA": "P1", "posteB": "P2",
                   "metrosLidos": 45, "metros": 45, "vinculoA": {"poste": "P1", "estrutura": "N1", "k": 0}, …}],
         "avulsos": […]}}
```

- Outros: uma linha por poste com anotação, na ordem P1, P2…; depois os avulsos. Cabos: uma por vão com anotação, na ordem V1, V2…
- `vinculoEstruturas` = ids das unidades de estrutura em Outros: `linha` para a 1ª estrutura da linha, `linha + k/100` para as seguintes (igual a `id_unidade` da aplicação). Ausente em vão R/*R.
- `cad` é ignorada pela aplicação (chave desconhecida); serve para **Continuar obra salva** e para conferência (`estruturas[].parametros` é só informativo — recalculado ao abrir).
- O DWG guarda o MESMO texto (`PersistenciaDwg`).

## 4. Persistência e sessão (ADR-003)

- `Sessao` por documento em `doc.UserData`; o painel é um só e mostra a sessão do documento ativo.
- Gravar: `ORC_SALVAR` → NOD `ORCAMENTO_LEITOR`/`OBRA` (Xrecord, pedaços de 250 caracteres, `DxfCode.Text`) + arquivo ao lado do DWG (UTF-8 sem BOM). Desenho sem arquivo: só no DWG, com aviso.
- Abrir: `ORC_CONTINUAR`/tela inicial → DWG primeiro, senão o arquivo → `ObraArquivo.Ler` (recalcula parâmetros e conferência com as regras atuais).
- Marcas (números e vínculos) são transitórias: não vão para o DWG nem para a obra.

## 4b. Ligação com a aplicação (TASK-003, ADR-005)

```
nanoCAD (thread da tela)                         segundo plano (ThreadPool)              aplicação (FastAPI)
Sincronizador.Tique (timer 1 s) ──────────────▶ ClienteAplicacao ──── HTTP + JWT ────▶ /api/plugin/versao   (impressões digitais)
  ▲  aplica o resultado na obra                   (TransporteHttp)                       /api/plugin/regras   (leitor + vínculo)
  └───────────────────────────────────────────── resultado pronto ◀──────────────────── /api/plugin/conferir (Totalizadora → cálculo)
```
- A cada intervalo (padrão 5 s): versão. `regras` mudou e a sessão usa regras da aplicação → baixa, guarda no cache e refaz
  a obra a partir de `Sessao.UltimoDesenho` (sem tocar no DWG) + `ReaplicarAjustes`. `base`/`conversao`/`regras` mudou → reconfere.
- Cada mudança na obra sobe `Sessao.Revisao`; a conferência vale para a revisão enviada (resposta de revisão velha é descartada).
- `ConferenciaBase.Aplicar`: linha `cabos#i`/`outros#i` → elemento pela ordem de `ObraArquivo.ElementosDasLinhas`; ativos não
  encontrados → `ForaDaBase` + `MensagensBase` → `Conferencia.Avaliar` (Conferir).
- Erros: sem conexão → espera crescente (até 60 s) e segue com o que tem; 401 → para até `ORC_CONECTAR`.
- Guardado em `%APPDATA%\OrcamentoNanoCAD`: `conexao.json` (endereço, e-mail, intervalo; tokens cifrados com DPAPI do usuário)
  e `cache\<hash do endereço>\regras_<projeto>.json`.

A montagem manual envia o polígono junto ao DXF ativo. A rota de leitura filtra os textos antes do processamento. MontagemManual seleciona as entidades, mantém as geometrias inteiras, agrupa anotações de poste e incorpora o resultado à sessão do CAD. O envio das linhas revisadas usa a entrega incremental do [ADR-006](decisions/ADR-006-entrega-incremental-de-anotacoes.md).

## 5. Compilação (ADR-004)

| Alvo | Como | Referências do CAD |
|---|---|---|
| nanoCAD 26 | `dotnet build src/OrcamentoNanoCAD.csproj -c Release` (Linux ou Windows) → `appload/nanoCAD26/` | NuGet `ModPlus.nanoCAD.API.26` (só compilação, `ExcludeAssets=runtime`) |
| nanoCAD 5 | `build_nanocad5.bat` no Windows → `appload/nanoCAD5/` | DLLs do nanoCAD 5 instalado; csc do .NET Framework 4 (C# 5); se faltar `TransientManager`, recompila com `SEM_TRANSIENTES` |
| testes | `dotnet test tests/Nucleo.Testes` (net8.0) · `dotnet build tests/Net40` (net40, C# 5) | — |

- `LangVersion` = 5 no plugin e no núcleo: o mesmo código compila no csc do Windows (nanoCAD 5).
- WinForms/WPF entram como **assemblies de referência** do pacote `Microsoft.WindowsDesktop.App.Ref` (dá para compilar no Linux sem o SDK "Windows Desktop").
- Regras embutidas como recurso, direto de `../data/*.json` (LogicalName `regras.<codigo>.<tabela>.json`).

## 6. Paridade com a aplicação

| Porte | Oráculo | Teste |
|---|---|---|
| `MotorLeitor` ⇄ `static/regras_leitor_engine.js` | `tests/oraculo/oraculo_motor.js` (Node) sobre `casos_motor.json` | `ParidadeTests.Motor_do_leitor_igual_ao_JS` |
| `Anotacoes.LerCabo` ⇄ `anotacao_cabos.py` + `vinculacao_regras.derivar_cabo/descricao_cabo` | `tests/oraculo/oraculo_anotacoes.py` | `ParidadeTests.Anotacao_de_cabo_igual_ao_Python` |
| `Vinculador`/`RegrasVinculo` ⇄ `vinculacao_regras.parametros_por_estrutura/analisar` | a própria aplicação, no pytest | `tests/test_plugin_nanocad_contrato.py` |

`ParidadeTests.Esperados_versionados_batem_com_o_codigo_atual_da_aplicacao` roda os oráculos (se houver node/python) e
falha se o esperado versionado ficou velho — sinal de que o código da aplicação mudou e o porte precisa acompanhar.


## Intercâmbio geométrico (TASK-040)

`Nucleo/DesenhoJson.cs` converte tags DXF ASCII e JSON. `DesenhoJsonModelo` filtra os registros de Paper Space e guarda as assinaturas do modelo e das dependências. `Plugin/ComandosDesenho.cs` usa um DXF temporário e uma base lateral para o leitor nativo. Os comandos de importação e substituição clonam as entidades no Model Space, isolando colisões de nomes. Na atualização, somente propriedades geométricas permitidas são gravadas nas entidades existentes. Esse formato é independente de `leitor-obra`.

Na TASK-041, `ProxyNoComputador` inicia o OrçaCore local em modo conversor quando o registro do executável anuncia esse recurso. O conversor lê uma cópia DXF temporária e materializa a representação visual de proxies do Model Space. O JSON registra a quantidade convertida em `visualProxies`. Atualizar e substituir recusam essa representação porque ela altera os handles e perde os dados proprietários das entidades.

Na TASK-042, `TelaInicio` dá acesso a `TelaIntercambio`. A tela seleciona um comando `ORC_` e fecha antes de `Visual.Executar` enfileirar a ação no nanoCAD. O menu e a linha de comando compartilham os mesmos pontos de entrada.


## Sincronização incremental experimental
`Nucleo/DesenhoJsonPatch.cs` planeja operações. `Plugin/ComandosPatch.cs` captura o DWG uma vez e aplica as mudanças em uma transação do CAD, após confirmação.
### Identidade e conflitos do patch v2 (TASK-046)

`DesenhoJsonOrigemPatch.cs` lê o fingerprint de `HEADER` e compara os registros individuais usados na sincronização. Os patches v1 e v2 usam o mesmo fluxo de aplicação. O contrato do exportador externo está documentado na [TASK-046](tasks/TASK-046-27-11-2026.md).
