# CONTEXTO DO PROJETO

> Memória permanente de alto nível. Descreve o sistema **como ele existe hoje no código**,
> não como deveria ser. Informações não determináveis pelo código estão marcadas como
> `[NÃO DETERMINADO PELO CÓDIGO]`.
>
> Estado atual de implementação: ver [STATE.md](STATE.md).
> Detalhamento técnico de módulos e fluxo: ver [ARCHITECTURE.md](ARCHITECTURE.md).
> Termos de domínio: ver [GLOSSARY.md](GLOSSARY.md).

---

## 1. Identificação do projeto

| Item | Valor |
|---|---|
| **Nome (repositório)** | `PROJETO-2-LEITOR-DE-PDF-ONLINE` |
| **Nome (aplicação)** | "Leitor de Projetos Online Pro" (`app.py`), título da UI: "Leitor de Projetos" |
| **Versão** | `2.0.0` (`config.py:APP_VERSION`) |
| **Objetivo** | Ler projetos de rede elétrica de distribuição em PDF/DXF, extrair os ativos desenhados, classificá-los, aplicar regras de conversão e produzir um **orçamento** (lista de códigos com quantidades) para a concessionária |
| **Finalidade prática** | Substituir o trabalho manual de ler a prancha do projeto e montar a planilha de orçamento/REC item a item |
| **Usuário** | Projetistas/orçamentistas de redes de distribuição de energia. Dois papéis no sistema: `admin` e `operador` |
| **Problema que resolve** | Transcrição manual de ativos de projeto (postes, cabos, estruturas, trafos, chaves) para códigos de orçamento da concessionária — trabalho repetitivo e sujeito a erro |

O nome "Leitor de PDF" descreve apenas a porta de entrada. O sistema real é um
**orçamentista de redes de distribuição**: a leitura do PDF/DXF é a primeira das cinco etapas.

### Concessionárias / projetos atendidos

Cadastrados como *projetos* com código (`database.py:init_db`, `scripts/schema_supabase.sql`):

- `PARAIBA` → código `027`
- `RONDONIA` → código `229`

Novos projetos podem ser cadastrados por um admin (`POST /api/projetos`).
O seed `data/tabela_seed.csv` (2.328 linhas) contém a base técnica de `RONDONIA`.

---

## 2. Tecnologias

### Backend
| Tecnologia | Uso |
|---|---|
| **Python 3** | Linguagem |
| **FastAPI** | Framework HTTP + WebSocket |
| **Uvicorn** | Servidor ASGI |
| **PyMuPDF (`pymupdf`)** | Extração de texto, fonte, cor e flags de PDF |
| **ezdxf** | Extração de TEXT/MTEXT/ATTRIB/INSERT de arquivos DXF |
| **SQLite** | Banco local (`banco_resumo.db`), fonte de verdade offline |
| **Supabase** (`supabase-py`) | Banco Postgres na nuvem + sincronização |
| **PyJWT + bcrypt** | Autenticação (JWT HS256, 24 h) e hash de senha |
| **pywebview** | Janela de aplicativo desktop nativo |
| **python-dotenv** | Carga de `.env` |

### IA
| Tecnologia | Uso |
|---|---|
| **google-genai** | Provider `gemini` (padrão) |
| **openai** | Provider `openai` e compatíveis (Ollama, OpenRouter) via `base_url` customizável |
| **anthropic** | Provider `claude` (TASK-055) — `claude-haiku-5-5` padrão (rápido/barato), `claude-sonnet-5-5` de reserva |

### Frontend
HTML/CSS/JavaScript **vanilla** (sem framework, sem build step), servido como estático
pelo próprio FastAPI. Estado de trabalho trafega entre páginas via `localStorage`.

### Empacotamento e deploy
- **PyInstaller** (`build.bat`) → `.exe` desktop Windows (`--onefile --windowed`)
- **GitHub Actions** → backend para **Fly.io**, frontend para **Cloudflare Pages**
  (⚠️ ver STATE.md: `Dockerfile` e `fly.toml` referenciados pelo workflow não existem no repositório)

---

As releases Windows distribuem o executável portátil e o instalador por usuário. A instalação usa uma pasta gravável da conta atual para conservar a atualização pelo próprio aplicativo. [TASK-206](tasks/TASK-206-20-11-2026.md).

O instalador privado pode levar um `.env` e uma cópia do banco local para um destinatário autorizado. O programa abre localmente e consulta o Supabase configurado nesses arquivos. [TASK-232](tasks/TASK-232-23-11-2026.md).

## 3. Fluxo geral

```
ENTRADA                    PDF de projeto  |  DXF de projeto  |  PDFs Orçamento+Lista (REC)
    ↓
EXTRAÇÃO                   pdf_service / dxf_service
                           → linhas {pagina, texto, cor, fonte, tamanho, flags, layer}
    ↓
CLASSIFICAÇÃO (CONTEXTO)   script.js + resumo.js: computeRowLogic()
                           cor + layer + texto → {entidade, operação, ativo}
    ↓
SEPARAÇÃO EM 2 TABELAS     CABOS (entidade = CABO)  |  OUTROS (demais entidades)
    ↓
CAMADA UNIFICADA           syncTotalizadora(): rawItems com {baseId, origem, ativo, qtd, operacao}
    ↓
MOTOR DE REGRAS            Tabela de Regras de Conversão (ADIÇÃO / SUBSTITUIÇÃO, fator,
                           arredondamento, val_min, val_max) → Tabela Totalizadora (editável)
    ↓
CÁLCULO                    POST /api/orcamento/calcular → services/orcamento_calc.processar_calculo()
                           ativo → componente → todos os códigos → soma_i / soma_r por código
    ↓
RESULTADO                  Lista {operacao, mdo, codigo, desc_codigo, filtro, total}
                           + lista de ativos não encontrados na base técnica
    ↓
ARMAZENAMENTO              historico_rec (SQLite + Supabase), exportação .rec / CSV
```

O Assistente de IA consulta a base e as regras do projeto. Em **Vinculação → Mapa**, a ação no poste ou no vão leva a seleção para o chat. Propostas de alteração aparecem em um cartão com as operações, avisos e a opção de simular o orçamento. A confirmação usa a revisão atual da obra e o histórico do Resumo. Orientações permanentes são publicadas pelo administrador em Skills, com revisão por código de projeto. [TASK-204](tasks/TASK-204-20-11-2026.md) · [TASK-205](tasks/TASK-205-20-11-2026.md).

Os cartões de **Vinculação → Mapa** editam a mesma linha das tabelas do Resumo. Quando um poste e suas estruturas compartilham a anotação, o cartão edita a linha completa. Uma troca que tornaria um vínculo incompatível pede a revisão do vínculo no próprio mapa. [TASK-223](tasks/TASK-223-22-11-2026.md).

Na montagem da rede, o ponto agrupado reúne o título `@nome` e as linhas de ativos em Demais Ativos. A linha `# comentário` só entra quando há texto. Limpar o comentário e salvar no painel do ponto remove essa linha. [TASK-230](tasks/TASK-230-23-11-2026.md).

O painel do ponto mostra cabos e estruturas lado a lado, com os vínculos desenhados entre as colunas. **Editar poste** abre o formulário de cadastro preenchido e grava na mesma linha. A montagem registra vínculos internos inequívocos para chegadas confirmadas segundo as regras do projeto. Pendências e disputas aparecem em **Só pendências**. [TASK-231](tasks/TASK-231-23-11-2026.md).

Em **Vinculação → Mapa**, arrastar os pontos também funciona em obras vindas do CAD. Clicar num cabo destaca seu cartão e apresenta as pontas. O filtro alterna entre Tudo, A instalar, A remover, Mantendo e Fictícios. O poste fictício e suas estruturas são âncoras visuais e ficam fora da Totalizadora. [TASK-222](tasks/TASK-222-22-11-2026.md).

Em **Vinculação → Mapa**, é possível montar a obra. Postes e estruturas entram em Demais Ativos, cabos reais entram em Cabos e cabos fictícios ocupam a estrutura escolhida. Uma estrutura avulsa vira ponto próprio e pode ser agrupada com um poste sem criar outro poste no orçamento. [TASK-220](tasks/TASK-220-22-11-2026.md).

Em **Vinculação → Mapa**, uma obra sem CAD abre com os postes em grade e as pontas livres na lateral. A escolha de uma ponta destaca os pontos que ainda podem receber o cabo. O detalhe de cada ponto mostra e valida os vínculos entre cabos e estruturas. **Revisar conexões detectadas** permite confirmar as chegadas registradas ou identificadas pela geometria. Os formulários do mapa sugerem ativos e apelidos da base do projeto. [TASK-219](tasks/TASK-219-22-11-2026.md) · [TASK-221](tasks/TASK-221-22-11-2026.md).

O DeepSeek pode ser configurado como reserva do Assistente. O botão **Testar** consulta a tabela de Cabos vazia e verifica se o provedor responde após receber o resultado da ferramenta. A troca de provedor ou endereço do reserva pede a chave correspondente. [TASK-217](tasks/TASK-217-21-11-2026.md).

A montagem manual do nanoCAD também pode acrescentar anotações revisadas à obra aberta. Cabos e Demais Ativos recebem as novas linhas e preservam os vínculos já existentes. [TASK-218](tasks/TASK-218-22-11-2026.md).

Ao usar **Abrir no OrçaCore** no plugin com o aplicativo na página inicial, a janela abre o Resumo com a obra pendente. Se o Resumo já estiver aberto, o aplicativo tenta entregar a obra à página sem recarregá-la.

O nanoCAD entrega ao OrçaCore o caminho do `.obra` local. A janela autenticada carrega as tabelas e a geometria pela API local e usa as regras do projeto para vincular cabos e estruturas por poste. [TASK-209](tasks/TASK-209-20-11-2026.md).

No Resumo, a ação **Comparar** de Ler Projeto, Carregar Obra e Importar JSON usa a obra aberta como referência e apresenta as diferenças no preenchimento de Cabos e Outros. [TASK-211](tasks/TASK-211-20-11-2026.md).

Ao receber uma obra do nanoCAD, o Resumo mostra Cabos e Outros. Localizar uma linha preserva a comparação. A Vinculação pode flutuar dentro do Resumo. [TASK-213](tasks/TASK-213-20-11-2026.md).

Na Base de Orçamento, **Revisar** valida a edição e, para administradores, mostra o que muda na publicação. **Simular** executa um orçamento com o rascunho. A publicação consulta a versão na nuvem antes de substituir as linhas do ativo.

O Resumo pode confirmar parâmetros compatíveis em lote e selecionar só as linhas que aparecem após filtros. Pela conferência da ICP no Resultado integrado, o usuário pode voltar ao ponto ou vão do ativo de origem.

Resultado e Base de Orçamento abrem em tela inteira e minimizam em abas no rodapé. No desktop, podem ser movidos para uma janela nativa dedicada. Montar Orçamento atualiza a visualização do Resultado na mesma sessão. [TASK-215](tasks/TASK-215-21-11-2026.md).

Para garantir o mesmo preenchimento, **Ler projeto** no nanoCAD envia o mesmo DXF ao OrçaCore conectado. O motor do Leitor determina as linhas. O plugin acrescenta a associação com o desenho e os vínculos. [TASK-212](tasks/TASK-212-20-11-2026.md).

Diagramas por componente e detalhamento de cada etapa: ver [ARCHITECTURE.md](ARCHITECTURE.md).

---

## 4. Principais conceitos

> Definições completas de todos os termos: ver [GLOSSARY.md](GLOSSARY.md).

- **ATIVO** — item físico da rede identificado no projeto (`DT11/300`, `CAA 2 ABC 35 m`, `1-CFU`).
  É a chave de entrada do cálculo.
- **ENTIDADE** — classificação do ativo, usada para separar as tabelas e como observação.
  Valores fixos: `0`, `CABO`, `CHAVE`, `TRAFO`, `ESTRUTURA`, `APOIO`, `IP`, `POSTE`, `RAMAIS`, `CERCA`.
- **OPERAÇÃO** — `I` (instalar), `R` (remover), `M` (manter); prefixo `*` = linha viva/energizado.
- **ORIGEM** — `CABOS` ou `OUTROS`. Define o formato de escrita do ativo, quais linhas da base
  técnica podem ser usadas e a quais itens uma regra de conversão se aplica.
- **COMPONENTE** — agrupador na base técnica. Um ativo aponta para um componente, e o componente
  expande para **todos** os códigos que ele consome (mão de obra + materiais).
- **CÓDIGO** — código de serviço/material da concessionária (saída final do orçamento).
- **FATOR I / FATOR R** — multiplicadores por código para instalação e remoção, respectivamente.
- **MDO** — `MAO-DE-OBRA` ou `MATERIAL`; classifica a linha do orçamento e define a ordenação.
- **REC** — registro da obra orçada, salvo por `numero_obra` em `historico_rec`.

---

## 5. Entradas

| # | Entrada | Onde entra | Processamento |
|---|---|---|---|
| 1 | **PDF de projeto** | `POST /upload` | `pdf_service.extract_pdf_content` — texto por span, com fonte, tamanho, **cor** e flags |
| 2 | **DXF de projeto** | `POST /upload` | `dxf_service.extract_dxf_content` — TEXT/MTEXT/ATTRIB + blocos INSERT, com resolução de cor e **layer** |
| 3 | **Arquivo local por caminho** | `GET /extract-local?path=` | Só permitido quando `IS_FROZEN` (`.exe`); bloqueado em servidor |
| 4 | **PDFs de Orçamento + Lista** | `POST /api/importar-rec-pdf` | Parser dedicado que reconhece códigos de 6 dígitos e reconstrói itens de REC |
| 5 | **CSV da base técnica** | `POST /api/orcamento/upload` (admin), `POST /api/admin/upload-master` (admin) | Substitui a tabela de orçamento do usuário ou a tabela master |
| 6 | **CSV de regras de conversão** | `importarRegrasCSV()` no frontend | Importa regras `ORIGEM;OP_DE;ATIVO_DE;ACAO;OP_PARA;ATIVO_PARA;FATOR;ARREDONDAMENTO;VAL_MIN;VAL_MAX` |
| 7 | **Descrição em linguagem natural / imagem** | Chat de IA (`/api/gemini/*`) | Prompt de domínio (`prompt_rede_eletrica.txt`) instrui o modelo a devolver tabela `COMANDO/ID/AÇÃO/ATIVOS` |
| 8 | **Digitação manual** | Tabelas Cabos/Outros/Totalizadora e modais geradores (Cabos, Postes e Estruturas, Ramais) | Entrada direta do usuário |

**Cor e layer são dados de negócio, não estilo.** A cor do texto no projeto determina a
operação (vermelho = instalar, cinza = remover) e o layer determina linha viva e retensionamento.

---

## 6. Processamento

### 6.1 Extração
- **PDF** (`services/pdf_service.py`): percorre páginas → blocos → linhas → spans. Converte a cor
  para hex (`color_to_hex`) e decompõe as flags de fonte (`flags_decomposer`).
- **DXF** (`services/dxf_service.py`): resolve a cor real por hierarquia
  (true_color da entidade → ACI da entidade → RGB no nome do layer `TXT_RRGGBB` → true_color do
  layer → ACI do layer → preto). MTEXT é quebrado por parágrafo (`\P`) com **herança de cor** entre
  parágrafos; cor dentro de `{ }` é local e não é herdada. Saída ordenada por Y decrescente, depois X.

### 6.2 Classificação (`computeRowLogic`, `static/resumo.js`)
Converte uma linha extraída em `{entidade, operação, ativo}`:
1. Se entidade e ativo já vieram preenchidos da aba principal, **respeita a escolha do usuário** e não re-deriva.
2. `processAtivoFormula()` normaliza o texto livre para a fórmula de ativo (ex.: `"... 35 METROS"` → `35-ROCO`).
3. Operação automática pela cor: `#FF0000` → `I`; cinza → `R`; caso contrário `M`.
4. Entidade automática por uma cascata de padrões de texto, layer e cor.
5. Ajustes finais: `IP/APOIO/CERCA/RAMAIS` forçam `I`; layer `01_LV` prefixa a operação com `*`.

### 6.3 Camada unificada + motor de regras (`syncTotalizadora`, `static/resumo.js`)
As tabelas Cabos e Outros são consolidadas em uma lista única (`rawItems`), cada item com
`baseId` (`TOT-n`, mantém a rastreabilidade da linha de origem) e `origem`. Sobre essa lista roda o
motor de regras; o resultado é a **Tabela Totalizadora**, ainda editável manualmente.

### 6.4 Cálculo (`services/orcamento_calc.py:processar_calculo`)
Backend puro, sem I/O. Recebe `cabos`, `outros`, `projeto` e as linhas da base técnica.
Ver a cascata completa de resolução de ativo e a fórmula de soma em
[ARCHITECTURE.md](ARCHITECTURE.md) e as regras numeradas na seção 7 abaixo.

---

## 7. Regras de negócio identificadas no código

> Lista resumida com a origem de cada regra. O detalhamento com exemplos
> entrada → regra → saída está em [ARCHITECTURE.md](ARCHITECTURE.md), seção 8.

### RN-01 — Cor determina a operação
`#FF0000` → `I`; cinza (|R−G|<5, |G−B|<5, 20<R<230) → `R`; demais → `M`.
📍 `resumo.js:computeRowLogic`, `script.js:isGray`

### RN-02 — Layer determina linha viva e retensionamento
Layer `01_LV` → operação recebe prefixo `*`. Layers `01_RETENS`, `01_RETENS_LV`, `01_LV` com texto
preto disparam as regras de reinstalação (`TR-n` → `1-RTRn`, `n-100A` → `n-RCFU`).
📍 `resumo.js:computeRowLogic`

### RN-03 — Formato de ativo por origem
- `CABOS`: `[ATIVO] [FASE] [COMPRIMENTO]` (ex.: `CAA 2 ABC 35 m`)
- `OUTROS`: `<quantidade>-<ativo>`, separados por espaço (ex.: `3-IP 2-RECAL`)
- `*` no lugar da quantidade representa valor negativo
📍 `orcamento_calc.py:44-122`, `prompt_rede_eletrica.txt:66-72`

### RN-04 — Quantidade de ativos de um cabo (`qtdAtivos`)
Padrão: `len(fase)`. Exceções: prefixo `M…` ou `CAZ…` → sempre `1`; `CAA2` com fase de 1 caractere
→ `len(fase)+1`; `CA4` → sempre `len(fase)+1`. Linha "standalone" (só o ativo) **herda a fase da
linha seguinte**; o recálculo percorre a tabela de baixo para cima.
📍 `resumo.js:calcularQtdAtivos`, `recalcAllQtdAtivos`

### RN-05 — Motor de regras de conversão
Para cada item da camada unificada, toda regra cujo `origem` + `op_de` + `ativo_de` casam é aplicada
(campo vazio = "qualquer"; `%` = LIKE; senão regex ancorada). A regra pode trocar operação e ativo,
multiplicar por `fator`, arredondar (`NORMAL` 2 casas / `PARA CIMA` / `PARA BAIXO` / `INTEIRO`) e
limitar por `val_min`/`val_max`. **`ADIÇÃO` mantém o item original; `SUBST` o remove.**
📍 `resumo.js:2918-3006`

### RN-06 — Resolução de ativo na base técnica (cascata de 3 passos — TASK-122)
`ATIVO` (e apelidos) exato → `COMPONENTE` exato → `CÓDIGO` direto (neste último caso os fatores são forçados para `1.0`).
**A DESCRIÇÃO (`DESC_ATIVO`) não resolve nome nenhum** (antes havia os passos "DESC_ATIVO exato" e "parcial", removidos a pedido do usuário). Sem match → o ativo entra em
`nao_encontrados`. Todo passo respeita o filtro de `origem`: linha com `origem` vazia serve para
qualquer origem; linha com `origem` preenchida só serve para a origem igual.
📍 `orcamento_calc.py:165-231`

### RN-07 — Expansão ativo → componente → códigos
Achado o ativo, toma-se o `componente` do **primeiro** match e expandem-se **todos** os códigos
daquele componente. Havendo várias linhas para o mesmo código, vence a que tem `mdo` preenchido.
📍 `orcamento_calc.py:206-231`

### RN-08 — Prioridade de projeto na base técnica
Match exato do projeto > linha genérica (`projeto` vazio) > qualquer outra linha. O campo `projeto`
aceita várias concessionárias separadas por `/`.
📍 `orcamento_calc.py:17-41`, `126-135`

### RN-09 — Soma por código (equivalente ao SOMASE)
Chave de agrupamento `(codigo, mdo)`. `I`/`*I` somam `qtd × fator_i` em `soma_i`;
qualquer outra operação soma `qtd × fator_r` em `soma_r`. Só entram no resultado as somas `> 0`,
como linhas separadas de `I` e `R`, arredondadas em 2 casas.
📍 `orcamento_calc.py:233-268`

### RN-10 — Ordenação do resultado
`MAO-DE-OBRA` (rank 1, inclui vazio e `-`) antes de `MATERIAL` (rank 2), depois operação A–Z
(`I` < `R`), depois descrição do código A–Z.
📍 `orcamento_calc.py:270-280`

### RN-11 — Precedência da base de orçamento
Edições do próprio usuário (`tabela_orcamento` com `user_id`) > tabela master sincronizada do
Supabase (`tabela_orcamento_master`) > seed inicial (`tabela_orcamento` com `user_id IS NULL`).
📍 `sync_service.py:get_merged_orcamento`

### RN-12 — Preservação de REC de outro usuário
Se um **operador** salva um REC cujo `numero_obra` pertence a outro usuário, o original é preservado
e a versão dele é gravada como `"<numero> (Cópia - <alias do e-mail>)"`. Admin sobrescreve.
Exclusão: operador só apaga REC próprio.
📍 `recs.py:save_rec`, `delete_rec`

### RN-13 — Login offline-first
Tenta Supabase (`usuarios_nuvem`) primeiro; se indisponível ou sem match, valida contra o SQLite
local (`usuarios_locais`). Senhas SHA-256 legadas são aceitas uma vez e **migradas para bcrypt**
automaticamente.
📍 `auth.py:login`, `database.py:verify_password`, `_migrate_legacy_password`

### RN-14 — Operações restritas a admin
Alterar a base de orçamento (`/api/orcamento/upload`, `/salvar`), cadastrar projeto
(`POST /api/projetos`) e todo o `/api/admin/*` exigem `role == "admin"`.
📍 `orcamento.py`, `projetos.py`, `admin.py:_require_admin`

### RN-15 — Leitura de arquivo local só no executável
`GET /extract-local` retorna "Acesso negado" quando `IS_FROZEN` é falso, impedindo leitura
arbitrária de disco quando hospedado.
📍 `upload.py:extract_local`

### RN-16 — Regras de conversão são por projeto
Persistidas com a chave `regras_conversao_<projeto_codigo>` em `configuracoes` (nuvem/servidor) e
`regras_orcamento_<projeto_codigo>` no `localStorage` (local). A nuvem tem precedência na leitura.
📍 `regras.py`, `resumo.js:carregarRegras`

### RN-17 — Itens com quantidade zero ou vazia não vão para o cálculo
📍 `resumo.js:1838-1840`

### RN-18 — Validação das planilhas Cabos e Outros (ADR-004, TASK-009 a TASK-015)
Três camadas, da mais barata à mais cara; catálogo completo em `.ai/VALIDACOES.md`:
1. **Contrato (código, não editável):** formato do ativo em cada tabela, operação, quantidade zero, ativo repetido e
   ativo ausente da base técnica (esta sobre o payload já convertido pelas regras).
2. **Regras de domínio (dados, editáveis pelo admin; padrão + ajustes por projeto em camadas; linguagem v2, ADR-005 — condições por quantidade,
   grupos de ativos, E/OU/NÃO, regras sobre a planilha inteira, achado com explicação):** as regras técnicas do
   `prompt_rede_eletrica.txt` §5 (poste de 10 m em MT; CFU exige `1-SUPL` e EF; trafo exige PR15 e PR220, que
   dobra com duas descidas; P50 total; estrutura isolada não fica sozinha; trafo com elo só com chave; estrutura SI
   exige RA2). Valem para linhas `I`/`*I` e vêm **desligadas**: o admin liga uma a uma.
3. **IA (prompts salvos, editáveis pelo admin):** revisão semântica e correção assistida. A IA só aponta e propõe;
   **nada é aplicado sem aceite do usuário** e toda proposta é reconferida pela camada 1.
Na tela: botão **Validar**, caixas de modo **Determinística / Regras / IA / Pular IA se houver erro de contrato** (locais, padrão ligadas), opção **Validar ao montar** (local, padrão Não) e diálogo "continuar mesmo assim?" quando há
erro/aviso. A validação é um auxílio: falha da IA ou da própria validação não trava o orçamento.
📍 `services/validacao_planilhas.py`, `regras_dominio.py`, `validacao_ia.py`, `correcao_ia.py`, `routers/validacao*.py`

### Regras de domínio no prompt da IA do chat
O `prompt_rede_eletrica.txt` continua sendo só instrução ao modelo do chat: **não é** onde as regras são executadas.
A execução está na camada 2 acima, e só para as regras que o admin ligou.

---

## 8. Saídas

| Saída | Formato | Onde |
|---|---|---|
| **Orçamento calculado** | `{resultado: [{operacao, mdo, codigo, desc_codigo, filtro, total}], nao_encontrados: [...]}` | `POST /api/orcamento/calcular` |
| **Tabela Totalizadora** | Tabela editável na tela, com destaque vermelho para ativo não encontrado na base | `static/resumo.html` |
| **REC salvo** | JSON em `historico_rec` (SQLite + Supabase), recuperável por `numero_obra` | `/api/recs`, `/api/rec/*` |
| **Arquivo `.rec` / CSV** | Download pelo navegador | `static/resultado_orcamento.html`, `resumo.js:exportarRegrasCSV` |
| **Backup** | JSON com `tabela_orcamento` + `regras` + `projetos` | `GET /api/backup/export` |
| **Diagnóstico** | Contagens do banco, caminhos, flags de ambiente | `GET /api/health` |
| **Eventos em tempo real** | WebSocket `/ws`: `load_file`, `connectivity` | `websocket_manager.py` |

---

## 9. Estado atual

Ver **[STATE.md](STATE.md)** — implementado, limitações, problemas conhecidos e pontos que precisam
de confirmação do usuário.
