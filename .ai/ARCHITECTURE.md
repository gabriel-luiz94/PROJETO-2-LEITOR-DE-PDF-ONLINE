# ARQUITETURA

> Documenta a arquitetura **real**, como implementada. Cada afirmação aponta para o arquivo e a
> linha de origem. O que não pôde ser determinado pelo código está marcado como
> `[NÃO DETERMINADO PELO CÓDIGO]`.

---

## 1. Visão geral em camadas

```
┌─────────────────────────────────────────────────────────────────────┐
│  FRONTEND (HTML/CSS/JS vanilla, sem build)                          │
│  index.html + script.js     → extração e classificação inicial      │
│  resumo.html + resumo.js    → Cabos/Outros, regras, totalizadora, IA│
│  resultado_orcamento.html   → cálculo final, REC, exportação        │
│  orcamento.html             → edição da base técnica                │
│  admin.html + admin.js      → usuários, tabela master, audit log    │
│  login.html + login.js      → autenticação                          │
└──────────────────────┬──────────────────────────────────────────────┘
                       │ HTTP /api/*  +  WebSocket /ws  +  localStorage
┌──────────────────────┴──────────────────────────────────────────────┐
│  app.py — FastAPI                                                   │
│  CORS → AuthMiddleware (JWT) → routers                              │
├─────────────────────────────────────────────────────────────────────┤
│  routers/    auth · obras · regras · recs · projetos · orcamento     │
│              ai_chat · upload · health · admin · update             │
├─────────────────────────────────────────────────────────────────────┤
│  services/   pdf_service · dxf_service · orcamento_calc             │
│              supabase_client · sync_service · offline_queue         │
│              realtime_sync · connectivity_monitor · auto_updater    │
├─────────────────────────────────────────────────────────────────────┤
│  database.py (SQLite)   ◄── sync ──►   Supabase (Postgres)          │
└─────────────────────────────────────────────────────────────────────┘
```

---

No Windows, o workflow de release empacota `dist/OrcaCore.exe` em `OrcaCore-Setup.exe` com Inno Setup. O manifesto do instalador pede o mesmo nível de privilégio do usuário atual. A instalação escreve em `%LOCALAPPDATA%\Programs\OrcaCore` e cria a entrada de desinstalação em HKCU. `services/auto_updater.py` sincroniza `DisplayVersion` quando o executável registrado inicia. [ADR-008](decisions/ADR-008-instalador-windows-por-usuario.md).

## 2. Fluxo de dados completo (pipeline do orçamento)

```
   ARQUIVO (PDF / DXF)
        │
        ▼
┌───────────────────┐
│ EXTRAÇÃO          │  POST /upload  →  pdf_service | dxf_service
│                   │  saída: {pagina, texto, fonte, tamanho, cor, flags, layer}
└────────┬──────────┘
         ▼
┌───────────────────┐
│ CLASSIFICAÇÃO     │  script.js (aba principal) → usuário revisa/edita
│ (CONTEXTO)        │  cor + layer + texto  →  {entidade, operacao, ativo}
└────────┬──────────┘
         │  localStorage['processar_dados']
         ▼
┌───────────────────┐
│ SEPARAÇÃO         │  resumo.js: computeRowLogic() por linha
│                   │
│   entidade=CABO ──────────► TABELA CABOS
│   entidade∈{RAMAIS,IP,APOIO*} ──► modal RAMAIS (_ramaisData)
│   demais (≠0) ────────────► TABELA OUTROS
└────────┬──────────┘
         ▼
┌───────────────────┐
│ CAMADA UNIFICADA  │  syncTotalizadora() → rawItems[]
│                   │  { baseId:"TOT-n", obs:entidade, operacao,
│                   │    ativo, qtd, desc, origem:"CABOS"|"OUTROS" }
│                   │  ▸ baseId preserva a rastreabilidade da linha de origem
│                   │  ▸ origem preserva a procedência do registro
└────────┬──────────┘
         ▼
┌───────────────────┐
│ MOTOR DE REGRAS   │  Tabela de Regras de Conversão (por projeto)
│                   │  match: origem + op_de + ativo_de
│                   │  aplica: op_para, ativo_para, fator,
│                   │          arredondamento, val_min, val_max
│                   │  ADIÇÃO → mantém original + gera novo
│                   │  SUBST  → substitui o original
└────────┬──────────┘
         ▼
┌───────────────────┐
│ TOTALIZADORA      │  editável manualmente pelo usuário
└────────┬──────────┘
         │  localStorage['orcamentoPayload'] = {cabos[], outros[], projeto}
         ▼
┌───────────────────┐
│ CÁLCULO           │  POST /api/orcamento/calcular
│                   │  processar_calculo(cabos, outros, projeto, base_técnica)
│                   │    1. índice ATIVO → linhas (com prioridade de projeto)
│                   │    2. parse dos formatos CABOS e OUTROS → ativos_qtd[]
│                   │    3. cascata de resolução (5 passos) → componente → códigos
│                   │    4. soma_i / soma_r por (codigo, mdo)
│                   │    5. uma linha por operação com soma > 0
└────────┬──────────┘
         ▼
┌───────────────────┐
│ RESULTADO         │  {operacao, mdo, codigo, desc_codigo, filtro, total}
│                   │  + nao_encontrados[]
└────────┬──────────┘
         ▼
   REC (historico_rec)  ·  export .rec/CSV  ·  impressão
```

Na leitura automática do nanoCAD, `POST /api/plugin/ler-dxf` usa o extrator de `/upload` e `obter_leitor()` para executar `static/regras_leitor_engine.js` com as regras do projeto. O plugin associa o resultado à geometria e monta a obra localmente. [TASK-212](tasks/TASK-212-20-11-2026.md).

No desktop, `POST /api/plugin/receber` valida o caminho da obra do nanoCAD e cria um identificador pendente. O Resumo autenticado carrega o arquivo com `GET /api/plugin/pendente/{id}/projeto`, que reutiliza a leitura de `services/projeto_desktop.py`. `GridRProjeto.abrirDoPlugin` aplica os dados e usa os diálogos do projeto. A vinculação por poste consulta um índice espacial local à rede. [TASK-209](tasks/TASK-209-20-11-2026.md).

`services/janela_desktop.py` usa a URL atual da janela para decidir como entregar o identificador pendente. Fora do Resumo, carrega a URL do Resumo diretamente. No Resumo local, tenta usar a ponte JavaScript da página.

O Assistente usa um prazo comum para o contexto, chamadas de IA e as ferramentas. A Totalizadora, o orçamento, o catálogo e o analisador de vínculos consultam o prazo em cálculos longos. Uma chamada de I/O já iniciada segue o limite da biblioteca até o próximo ponto de checagem. O DeepSeek direto desativa o modo de raciocínio para o ciclo de ferramentas. [TASK-217](tasks/TASK-217-21-11-2026.md).

---

A montagem manual usa POST /api/plugin/receber-anotacoes com credencial do registro local. A janela já autenticada lê o lote e confirma o resultado depois de acrescentar as linhas ao Resumo. A adição é um passo de histórico e o lote confirmado é idempotente durante a sessão. [TASK-218](tasks/TASK-218-22-11-2026.md).

## 3. Módulos e responsabilidades

### 3.1 Raiz

PyMuPDF, ezdxf e openpyxl são importados nas operações que abrem ou produzem esses arquivos. FastAPI registra as rotas sem carregar essas bibliotecas no início. [TASK-216](tasks/TASK-216-21-11-2026.md).

| Arquivo | Responsabilidade |
|---|---|
| `app.py` | Cria o FastAPI, configura CORS por modo, registra `AuthMiddleware`, chama `init_db()`, monta `/static`, serve as páginas HTML, expõe `/ws` e `/api/version`, inclui todos os routers, e faz o bootstrap desktop (pywebview) ou servidor (uvicorn headless) |
| `config.py` | Versão, logging, resolução de caminhos (dev vs. PyInstaller `_MEIPASS`), `DB_PATH`, `STATIC_DIR`, `PROMPT_PATH`, `SEED_CSV_PATH`, `APP_MODE`, `JWT_SECRET`, `SERVER_URL` |
| `database.py` | Conexões SQLite (WAL), hash/verificação de senha, migração SHA-256→bcrypt, `init_db()` com criação de tabelas, `ALTER TABLE` idempotentes, admin inicial e seed do CSV |
| `models.py` | Modelos Pydantic de request |
| `websocket_manager.py` | `ConnectionManager` com conexões por `user_id` e anônimas; `broadcast` e `send_personal_message` |
| `trigger.py` | Utilitário Windows/Tkinter: escolhe um PDF e o envia ao app via `/trigger-file`, subindo o app se necessário |

### 3.2 `routers/`

| Router | Prefixo | Responsabilidade |
|---|---|---|
| `auth.py` | `/api/auth` | Login (Supabase → SQLite), refresh de token, JWT + bcrypt |
| `upload.py` | — | `POST /upload` (PDF/DXF), `GET /extract-local` (só `.exe`), `POST /api/importar-rec-pdf`, `GET /trigger-file` |
| `orcamento.py` | `/api/orcamento` | `upload` e `salvar` da base (admin), `dados` (merge), `search`, `detalhes`, **`calcular`** |
| `regras.py` | `/api/regras` | Regras de aprendizado da IA (`GET`/`POST`) e **regras de conversão por projeto** (`/conversao`) |
| `recs.py` | — | `/api/recs` e `/api/rec/*`: histórico de RECs com preservação de REC de terceiros |
| `aprendizado.py` | `/api/aprendizado` | Aprendizado supervisionado do autônomo (TASK-059, só admin): `resumo`, `propostas`, `analisar`, `aprovar`/`recusar` (aprovar cria o ajuste pelo cadastro de Ajustes), `ia/sugerir` (após `IA_MINIMO_OBRAS`), `historico`; núcleo puro em `services/autonomo/aprendizado.py` (ajustes) e `aprendizado_leitor.py` (regras do leitor, simuladas no motor QuickJS), armazenamento local em `aprendizado_repo.py`, orquestração em `aprendizado_servico.py`; `POST /leitor` recebe a captura do botão Processar; `GET /confianca` (nível de confiança do autônomo, `services/autonomo/confianca.py`, usado pelo pipeline para confirmar exclusões sozinho quando o projeto permite e o tipo é confiável); o registro nasce em `POST /api/obras` com `origem_execucao` |
| `obras.py` | `/api/obras` | CRUD de obras por usuário (Supabase com fallback SQLite); `GET /indice` (leve, sem `dados_json`) e `GET /{id}` (uma obra) servem à IA do chat (TASK-028); `GET /{id}/exportar` (arquivo `.obra.json`) e `POST /importar?projeto=` (cópia particular de quem importa, só do projeto selecionado) — TASK-056, formato em `services/obras_arquivo.py`; visibilidade pública/particular (TASK-057): regra única `_pode_ver` (dono · pública do mesmo projeto · sem dono só admin), `PUT /{id}/visibilidade`, `POST /{id}/assumir`, `gravar_obra` compartilhada com importação e modo autônomo; colunas `obras.publica`/`dono_nome`; modelos com variável V (TASK-058): `obras.tipo`='modelo', `services/modelos_obra.py` (detectar/analisar/gerar, puro; quantidades `V` e ativo variável `X(...)` — TASK-060), `POST /modelo/detectar`, `GET /{id}/modelo`, `POST /{id}/gerar` |
| `projetos.py` | `/api/projetos` | Lista mesclada local+nuvem; cadastro só admin |
| `ai_chat.py` | `/api/gemini` | Listagem de modelos e chat com Gemini/OpenAI/Claude (TASK-055), injetando `prompt_rede_eletrica.txt` e as regras aprendidas. Gemini usa `generate_content_stream` (chamada única, sem sessão — TASK-054); cada provedor tem a própria lista de fallback. Chave resolvida por `resolver_credencial()`: usuário > salva > padrão do ambiente (`GEMINI_API_KEY`/`GOOGLE_API_KEY`, `OPENAI_API_KEY`, `ANTHROPIC_API_KEY`); rate-limit por usuário só com a chave padrão (TASK-009) |
| `assistente.py` | `/api/assistente` | Chat NDJSON, prévia de orçamento, skills, catálogo e teste do provedor reserva. O agente usa as ferramentas de `services/assistente/ferramentas.py`. O navegador prepara o orçamento da prévia com a Totalizadora do Resumo e aplica planos somente após confirmação. [TASK-204](tasks/TASK-204-20-11-2026.md) · [TASK-205](tasks/TASK-205-20-11-2026.md) |
| `validacao.py` | `/api/validacao` | Validação das planilhas Cabos/Outros: `POST /planilhas` (camadas 1 e 2, `services/validacao_planilhas.py` e `regras_dominio.py`) `POST /ia` (camada 3, `services/validacao_ia.py`) e `POST /corrigir` (`services/correcao_ia.py`) |
| `validacao_ajustes.py` | `/api/validacao/ajustes` | Cadastro de ajustes (receitas) em camadas, histórico, reversão, semente, `preview` (diff), `preview-lote` (cartões por ajuste + cadeia; alimenta o botão Ajustar) e `descrever`; motor em `services/ajustes_planilhas.py`, camadas em `services/ajustes_camadas.py`, armazenamento em `services/repo_json.py` (TASK-022/023, ADR-006) |
| `services/autonomo/` (não é rota) | — | Modo autônomo (TASK-031; API e tela `/autonomo` prontas — falta verificar no .exe/Windows): `leitor_js.py`/`trabalhador_js.py` rodam o mesmo `static/regras_leitor_engine.js` num QuickJS em subprocesso; `montagem.py`, `aplicar.py` e `totalizadora.py` portam `resumo.js`; `pipeline.py` orquestra (confirmação de exclusões, reversão); `execucoes.py` (tabela local `execucoes_autonomas`) e `saida.py` (JSON+CSV) Paridade com o JS real em `tests/test_autonomo_*.py` (oráculo `tests/oraculo_tela.py`) — alterar o motor do leitor ou a montagem do `resumo.js` exige rodar esses testes |
| `autonomo.py` | `/api/autonomo` | Controle do modo autônomo (TASK-031, só admin): config, ligar/desligar, status, varrer, histórico de execuções, confirmar/rejeitar exclusões, reverter, reprocessar; vigia em `services/autonomo/pasta.py`, config em `services/autonomo/config_autonomo.py` |
| `validacao_regras.py` | `/api/validacao/regras` | Regras de domínio editáveis (camada 2, linguagem v2 — ADR-005), histórico, reversão, semente, `descrever` e teste do rascunho com explicação; motor em `services/regras_dominio.py` (TASK-013/016) |
| `validacao_prompts.py` | `/api/validacao/prompts` | Prompts de validação por projeto (com fallback `DEFAULT`), histórico e reversão; escrita só admin (TASK-012). `buscar_prompt()` é o ponto de leitura para a IA (TASK-014) |
| `admin.py` | `/api/admin` | Usuários (CRUD, role, senha), tabela master (add/upload CSV/sync completo), audit log |
| `health.py` | — | `/api/health`, `/api/backup/export`, `/api/health/sync-master` |
| `update.py` | `/api/update` | `check` (público, consulta `configuracoes`) e `apply` (só desktop) |

### 3.3 `services/`

| Service | Responsabilidade | Wired? |
|---|---|---|
| `pdf_service.py` | Extração de spans do PDF com cor e flags | ✅ usado por `upload.py` |
| `dxf_service.py` | Extração de DXF com resolução de cor e quebra de MTEXT | ✅ usado por `upload.py` |
| `orcamento_calc.py` | **Núcleo de cálculo do orçamento** (puro, sem I/O) | ✅ usado por `orcamento.py` |
| `supabase_client.py` | Singleton thread-safe do cliente Supabase, credenciais só via env | ✅ usado por vários routers |
| `sync_service.py` | `sync_tabela_master()` (baixa master paginada do Supabase) e `get_merged_orcamento()` (precedência da base) | ✅ usado por `orcamento.py` e `health.py` |
| `offline_queue.py` | Fila persistente `sync_log` + worker de replay a cada 30 s | ⚠️ **definido, nunca chamado** |
| `realtime_sync.py` | Listener do Supabase Realtime → atualiza SQLite e emite WebSocket | ⚠️ **definido, nunca chamado** |
| `connectivity_monitor.py` | Testa o Supabase a cada 15 s e emite status via WebSocket | ⚠️ **definido, nunca chamado** |
| `auto_updater.py` | Verifica versão no servidor, baixa `.exe` e reinicia via `.bat` | ✅ usado por `update.py` |

⚠️ `start_offline_queue_worker()`, `start_realtime_sync()`, `start_connectivity_monitor()` e
`enqueue_operation()` **não são chamados em lugar nenhum** do código. A sincronização em produção
acontece apenas de forma síncrona, sob demanda (`sync_tabela_master()` dentro de
`GET /api/orcamento/dados` e de `POST /api/health/sync-master`). Ver STATE.md.

### 3.4 `middleware/auth_middleware.py`

Middleware global que protege `/api/*`. Extrai o JWT de `Authorization: Bearer` ou do
query param `?token=`, valida, e injeta `request.state.user = {user_id, email, role}`.

- **`PUBLIC_ROUTES`** (sem auth): `/api/auth/login`, `/api/health`, `/api/health/sync-master`,
  `/api/update/check`, `/api/orcamento/dados`, `/api/orcamento/calcular`, `/api/orcamento/search`,
  `/api/orcamento/detalhes`, `/trigger-file`
- **`OPTIONAL_AUTH_ROUTES`**: `/api/projetos`
- **`PUBLIC_PREFIXES`**: `/static`, `/`, `/login`, `/resumo`, `/admin`, `/upload`, `/extract-local`,
  `/ws`, `/docs`, `/openapi.json`

Helpers: `create_jwt_token` (24 h), `create_refresh_token` (30 d), `decode_jwt_token`,
`require_role(*roles)` (dependency para rotas privilegiadas, como a configuração do provedor reserva)
e `get_current_user_from_state`.

Servidor e modo headless exigem `JWT_SECRET` de implantação. O desktop gera segredo persistente no perfil do sistema quando não há um valor configurado. A política de destinos e credenciais está no [ADR-009](decisions/ADR-009-origem-das-credenciais.md).

---

## 4. Banco de dados

### 4.1 SQLite local (`banco_resumo.db`) — `database.py:init_db`

| Tabela | Chave | Campos principais | Observação |
|---|---|---|---|
| `obras` | `id` TEXT | `nome`, `data`, `dados_json`, `user_id`, `updated_at` | Projeto em edição |
| `regras` | `id` AUTOINC | `conteudo`, `embedding`, `updated_at` | Regras de aprendizado da IA. `embedding` existe mas **nunca é preenchido** |
| `configuracoes` | `chave` | `valor` | Chave/valor: API key da IA, `regras_conversao_<projeto>`, `latest_desktop_version`, `latest_desktop_url` |
| `tabela_orcamento` | `id` AUTOINC | `user_id`, `ativo`, `desc_ativo`, `componente`, `projeto`, `mdo`, `codigo`, `desc_codigo`, `fator_i`, `fator_r`, `filtro`, `origem` | **Base técnica** do usuário; `user_id IS NULL` = seed |
| `tabela_orcamento_master` | `id` AUTOINC | idem, sem `user_id` | Base oficial, espelho do Supabase |
| `sessoes` | `user_id` | `email`, `access_token`, `refresh_token`, `is_admin`, `role`, `ultimo_login` | Sessão local |
| `usuarios_locais` | `id` AUTOINC | `email` UNIQUE, `senha_hash`, `is_admin`, `role`, `ativo`, timestamps | Login offline e painel admin |
| `historico_rec` | `numero_obra` | `dados_json`, `data_criacao`, `user_id`, `updated_at` | REC da obra |
| `projetos` | `nome` | `codigo`, `updated_at` | Seed: PARAIBA/027, RONDONIA/229 |
| `sync_log` | `id` AUTOINC | `tabela`, `operacao`, `registro_id`, `dados_json`, `timestamp`, `sincronizado`, `tentativas`, `erro` | Fila offline — **nunca alimentada** (`enqueue_operation` não é chamado) |
| `prompts_validacao` | (`projeto_codigo`, `prompt_id`) | `conteudo` (cabeçalho + corpo), `updated_at` | Prompts de validação (TASK-012); `DEFAULT` vale para projetos sem versão própria; semeada de `data/validacoes/*.md` |
| `regras_dominio` | `projeto_codigo` | `regras_json`, `updated_at` | Regras de domínio (TASK-013/018); `DEFAULT` = container completo `{versao,grupos,regras}`, projeto = overlay `{overlay,grupos,adicionadas,sobrescritas,ocultas}` (`services/regras_camadas.py`); semeada de `data/validacoes/regras_dominio_seed.json` (tudo desligado) |
| `ajustes_planilhas` | `projeto_codigo` | `ajustes_json`, `updated_at` | Ajustes (receitas) das planilhas (TASK-023, ADR-006); `DEFAULT` = container `{versao,ajustes}`, projeto = overlay `{overlay,adicionadas,sobrescritas,ocultas}` (`services/ajustes_camadas.py`); semeada de `data/validacoes/ajustes_seed.json` (tudo desligado); **espelhada no Supabase** |
| `ajustes_planilhas_historico` | `id` AUTOINC | `projeto_codigo`, `ajustes_json`, `criado_em`, `criado_por` | Versões sobrescritas, para reverter |
| `regras_dominio_historico` | `id` AUTOINC | `projeto_codigo`, `regras_json`, `criado_em`, `criado_por` | Versões sobrescritas, para reverter |
| `prompts_validacao_historico` | `id` AUTOINC | `projeto_codigo`, `prompt_id`, `conteudo`, `criado_em`, `criado_por` | Versões sobrescritas, para reverter pela UI (admin) |
| `audit_log` | `id` AUTOINC | `user_id`, `email`, `action`, `table_name`, `record_id`, `details`, `created_at` | Alimentado apenas por `admin.py:_audit` |

Migrações: `init_db()` roda `ALTER TABLE … ADD COLUMN` dentro de `try/except
sqlite3.OperationalError`, tornando a evolução do schema idempotente. Não há ferramenta de migração.

### 4.2 Supabase (`scripts/schema_supabase.sql`)

`historico_rec`, `obras`, `projetos`, `tabela_orcamento_master`, `usuarios_nuvem` + índices; `prompts_validacao` e `prompts_validacao_historico` (TASK-012); `regras_dominio` e `regras_dominio_historico` (TASK-013); `ajustes_planilhas` e `ajustes_planilhas_historico` (TASK-023).

⚠️ Divergências entre o schema versionado e o que o código escreve:
- `tabela_orcamento_master` no schema **não tem a coluna `origem`**, mas `admin.py:upload-master` e
  `admin.py:add-row` a enviam e `sync_service` a lê.
- `usuarios_nuvem` no schema **não tem a coluna `is_admin`**, mas `auth.py` e `admin.py` leem e
  escrevem `is_admin`.

### 4.3 Estratégia offline-first

```
LEITURA da base técnica (get_merged_orcamento):
   tabela_orcamento WHERE user_id = <atual>     ← edições do usuário (maior prioridade)
        ↓ vazio
   tabela_orcamento_master                      ← master sincronizada do Supabase
        ↓ vazio
   tabela_orcamento WHERE user_id IS NULL       ← seed do CSV

LOGIN (auth.py):
   Supabase usuarios_nuvem  →  fallback SQLite usuarios_locais

DEMAIS ENTIDADES (obras, recs, projetos):
   tenta Supabase; em qualquer exceção, cai para o SQLite silenciosamente (except: pass)
```

---

## 5. API — mapa de rotas

| Método | Rota | Auth | Descrição |
|---|---|---|---|
| GET | `/`, `/login`, `/resumo`, `/admin`, `/manual`, `/autonomo` | pública (as páginas de dados exigem login nas chamadas `/api/*`; `/autonomo` só abre para admin no navegador e a API é só admin) | Páginas HTML (no-cache) |
| GET | `/api/version` | JWT | Versão e modo |
| WS | `/ws` | pública | Eventos `load_file`, `connectivity` |
| POST | `/api/auth/login` | pública | Login → access + refresh token |
| POST | `/api/auth/refresh` | pública¹ | Renova o access token |
| POST | `/upload` | pública | Extrai PDF/DXF |
| GET | `/extract-local?path=` | pública | Só quando `IS_FROZEN` |
| POST | `/api/importar-rec-pdf` | JWT | Importa Orçamento+Lista |
| GET | `/trigger-file?path=` | pública | Broadcast de `load_file` |
| GET | `/api/orcamento/dados` | **pública** | Base técnica mesclada (dispara `sync_tabela_master`) |
| POST | `/api/orcamento/calcular` | **pública** | **Cálculo do orçamento** |
| GET | `/api/orcamento/search` | **pública** | Busca na base |
| POST | `/api/orcamento/detalhes` | **pública** | Descrição/MDO por código |
| POST | `/api/orcamento/upload` | JWT + admin | Substitui a base via CSV |
| POST | `/api/orcamento/salvar` | JWT + admin | Substitui a base do usuário |
| GET/POST | `/api/regras` | JWT | Regras de aprendizado da IA |
| GET/POST | `/api/regras/conversao` | JWT | Regras de conversão por projeto |
| GET/POST/DELETE | `/api/recs`, `/api/recs/{n}` | JWT | Histórico de RECs |
| POST/GET | `/api/rec/salvar`, `/api/rec/{n}` | JWT | Rotas alternativas de REC |
| GET/POST/DELETE | `/api/obras` | JWT | Obras do usuário |
| GET/POST | `/api/obras/{id}/exportar` · `/api/obras/importar?projeto=` | JWT | Exportar a obra do usuário como `.obra.json` · importar arquivo (até 5 MB, só do projeto selecionado) como obra nova e particular |
| GET | `/api/obras/indice?projeto=` · `/api/obras/{id}` | JWT | Índice leve das obras do projeto · uma obra completa (o frontend valida o id citado pela IA) |
| GET | `/api/projetos` | opcional | Lista mesclada |
| POST | `/api/projetos` | JWT + admin | Cadastra projeto |
| GET | `/api/gemini/models` | JWT | Modelos disponíveis |
| POST | `/api/gemini/chat` | JWT | Chat com contexto da tabela |
| GET/POST/PUT/DELETE | `/api/admin/*` | JWT + admin | Usuários, master, audit log |
| POST | `/api/validacao/corrigir` | JWT | Correção assistida: a IA PROPÕE (nada é aplicado); cada proposta é reconferida (linha existente, muda algo, passa na camada 1) |
| POST | `/api/validacao/ajustes-ia` | JWT | Ajustes por IA (TASK-025): a IA propõe ações estruturadas (inclui excluir); o motor calcula o diff; nada é aplicado; prompt `ajustar-planilhas` |
| POST | `/api/validacao/ia` | JWT | Camada 3 (IA) com o prompt salvo; falha da IA volta como `status` com HTTP 200; limite por minuto só com a chave padrão |
| POST | `/api/validacao/planilhas` | JWT | Achados das camadas 1 e 2 (`erro`/`aviso`/`info`); `payload_calculo` opcional liga `C1-BASE`; `projeto_codigo` escolhe as regras de domínio |
| GET | `/api/manual` | JWT (qualquer perfil) | Manual de uso (Markdown) de `data/manual_regras_e_ajustes.md`; a página `/manual` o renderiza |
| GET/POST | `/api/validacao/ajustes[/historico\|/reverter\|/restaurar-semente\|/preview\|/preview-lote\|/descrever]` | JWT (POST/histórico: admin; `preview`/`preview-lote`/`descrever`: qualquer autenticado) | Cadastro de ajustes e diff (`preview` não altera nada; o frontend aplica após aceite) |
| GET/POST | `/api/validacao/regras[/ativos\|/historico\|/reverter\|/restaurar-semente\|/adicionar-novas\|/descrever\|/testar]` | JWT (POST/histórico: admin) | Regras de domínio da validação |
| GET/POST | `/api/validacao/prompts[/{id}[/historico\|/reverter\|/restaurar-semente]]` | JWT (POST/histórico: admin) | Prompts de validação editáveis |
| GET | `/api/health`, `/api/backup/export` | pública / JWT | Diagnóstico e backup (`ai_key_source` = origem da chave de IA: `salva`/`padrao`/`nenhuma`, nunca o valor) |
| GET | `/api/update/check` | pública | Versão mais recente |
| POST | `/api/update/apply` | JWT | Auto-update (só desktop) |

¹ `/api/auth/refresh` não está em `PUBLIC_ROUTES`; como todo `/api/*` não listado exige JWT válido,
o comportamento efetivo desse endpoint precisa de verificação. Ver STATE.md.

---

## 6. Modos de operação (`APP_MODE`)

| | `desktop` | `server` |
|---|---|---|
| CORS | `["*"]` | `CORS_ORIGINS` (fallback `["*"]`) |
| Janela | pywebview, fallback navegador | headless (uvicorn `0.0.0.0:$PORT`) |
| `/extract-local` | permitido se `IS_FROZEN` | bloqueado |
| `connectivity_monitor` | iniciaria (função não é chamada) | não inicia |
| `/api/update/check` | consulta o servidor central | lê `configuracoes` |

⚠️ `config.py:84` — `APP_MODE = os.environ.get("APP_MODE", "desktop" if IS_FROZEN else "desktop")`:
os dois ramos do ternário são iguais, então o default é sempre `"desktop"`. O modo servidor só é
ativado definindo explicitamente `APP_MODE=server` no ambiente.

---

## 7. Frontend — páginas e estado compartilhado

| Página | Papel |
|---|---|
| `index.html` + `script.js` | Upload, tabela de extração, edição de entidade/operação/ativo, filtros estilo Excel, seleção de células, cópia, modal de RECs |
| `resumo.html` + `resumo.js` | Tabelas Cabos e Outros, undo/redo, autocomplete, chat de IA, modais geradores (Cabos, Postes e Estruturas, Ramais, Conexões), Tabela de Regras, Tabela Totalizadora |
| `ler_projeto.js` | Botão "Ler projeto" do Resumo (TASK-062): módulo puro `processar(itens, proc, cls, motor)` (passo do Leitor + computeRowLogic + separação) e `extrair(arquivo)` (`POST /upload`); paridade com Leitor→Processar→Resumo em `tests/test_ler_projeto.py` |
| `comparar_obras.js` | Comparação de Cabos e Outros no Resumo (TASK-211). Consome as linhas da tela e a obra validada nas três entradas. Compara alvos de vínculo por identidade do poste e da estrutura, mostrando divergências em um diálogo local. |
| `abrir_na_app.js` · `janela_auxiliar.js` | Resultado e Base abrem em tela inteira no Resumo, podem minimizar em abas no rodapé e podem destacar no desktop (TASK-215). Na troca de host, transferem o estado da visualização por `BroadcastChannel` de mesma origem, com identificador próprio. O Resumo continua dono da gravação da obra e fornece o pedido para recalcular na janela que exibe o Resultado. A Vinculação continua reaproveitando o próprio modal e o host da obra. |
| `services/janelas_auxiliares.py` | A ponte principal cria visualizações nativas dedicadas via `webview.create_window`, com o mesmo perfil persistente e servidor local. O catálogo restringe os destinos a Resultado e Base de Orçamento. A barra nativa do sistema operacional controla o arraste e o encaixe entre monitores. Fechar a janela principal encerra as auxiliares. |
| `grade_tabela.js` | Grade estilo Excel de Cabos/Outros (TASK-067): lógica pura de colar (`aplicarColagem`, `parseColagem`), copiar (`textoDoIntervalo`) e limpar intervalo; também usada pelo modal RAMAIS (TASK-066). Testes: `tests/test_grade_tabela.py` |
| `atalhos_modal.js` · `gerador_modal.js` | Modais geradores de Cabos e Postes (TASK-068): atalhos de fábrica/projeto/computador (mescla pura + armazenamento), painéis, favoritos e grade estilo Excel. API: `routers/atalhos.py` (`/api/atalhos/{modal}`, tabela `atalhos_modais`) |
| `barra_modais.js` · `routers/barra_modais.py` | Barra de modais por projeto (TASK-117): ocultar/ordenar os botões (`[data-modal-id]` da barra do Resumo), excluir/copiar modais montáveis entre projetos; seção "Modais do projeto" do painel Configurações. API `/api/barra-modais` (leitura qualquer usuário, escrita admin; tabela `atalhos_modais`, chave `barra_modais`) |
| `services/rede_adaptativa.py` · `services/copia_local.py` · `routers/rede.py` | Rede adaptativa e cópia local do banco (TASK-121, **só desktop**: `APP_MODE=desktop`, desligável com `REDE_ADAPTATIVA=0`). Rede: proxy × direto × offline testados contra o Supabase ao iniciar e por uma vigia; disjuntor em `get_supabase()` (None offline). Cópia: nuvem → SQLite (mescla de 3 vias com `copia_local_base`, conflitos em `conflitos_locais`, contas em `usuarios_locais.nuvem_id`). API `/api/rede/estado` e `/api/rede/copiar` |
| `scripts/compilar_instalador_privado.py` · `installer/OrcaCore.iss` | O script compila o Setup privado usando o executável, o `.env` fornecido e um backup SQLite sem sessões. A definição `EntregaDir` inclui os dados só nessa compilação. O instalador grava os dados ao lado de `OrcaCore.exe` quando o arquivo de destino está ausente. [TASK-232](tasks/TASK-232-23-11-2026.md). |
| `static/tema.css` · `static/tailwind_local.css` · `static/fontes/` | Estilo que vale para todas as telas e funciona sem internet (TASK-153): `tema.css` (fontes locais Inter/JetBrains Mono + foco do teclado) é ligado em todas as páginas; `tailwind_local.css` tem só as classes do Tailwind usadas em `login.html`/`admin.html` (regenerar com `node scripts/gerar_tailwind_local.js` ao mudar classes dessas telas). Nenhuma página pode linkar CDN ou fonte externa (`tests/test_usabilidade_153.py`). Menus suspensos do Resumo (`[data-menu]`, "Mais ▾"/"Exibição ▾") ficam em `resumo_layout.js`/`.css`. |
| `static/ativo_dica.js` | Dica de parâmetros ao digitar `(` na coluna Ativo de Outros (TASK-122): parte pura (`contextoDoParentese`, `construirContexto`, `dica`, testada em Node) + caixa na tela; usa `AtivoParametros` e a base carregada (`orcamentoBaseData`) |
| `static/ativo_avaliar.js` | Avaliação do ativo da Totalizadora com NOME separado dos PARÂMETROS (TASK-123): `construirIndice`, `avaliarAtivo` → `{desc, naoEncontrado, erroParametros}`; usada por `avaliarTot` em `resumo.js` (edição do ATIVO/ORIGEM na Totalizadora); a geração também separa: vermelho = nome inexistente, âmbar = parâmetros com problema (`avisoParametros`, porte em `services/autonomo/totalizadora.py`) |
| `orcamento_comparar.js` | Modo comparação do Resultado do Orçamento (TASK-071): chave operação\|MDO\|código, status igual/diferente/só atual/só referência, encaixe das linhas-fantasma; só visual — nada disso entra no `.rec` |
| `orcamento_sap.js` | Visão SAP do Resultado do Orçamento (TASK-070): ODI/ODD, rótulos M/N, filtros, TSV; só projeção do REC. Excel: `POST /api/orcamento/exportar-xlsx` → `services/exportar_relatorio_xlsx.py` (TASK-256: Título, ODI/ODD no layout SAP de `exportar_xlsx.py`, Relatório ODI/ODD com o preenchimento da ICP de `services/icp_mapa.py` + `data/icp/`, Relatório unificado) |
| `resultado_orcamento.html` | Chama `/api/orcamento/calcular`, consolida por `operação|mdo|código`, permite edição manual, salva REC, exporta |
| `orcamento.html` | Visualiza e edita a base técnica com filtros por coluna |
| `admin.html` + `admin.js` | Painel administrativo (usuários, tabela master, audit log) |
| `painel_regras.js` + `.css`, `regras_editor.js`, `painel_ajustes.js`, `painel_prompts.js` | Gaveta "Regras de validação" do Resumo (TASK-019): editor visual das regras de domínio, grupos, prompts da IA (só admin) e teste do rascunho; carregados sob demanda |
| `login.html` + `login.js` | Login; grava `auth_token` no `localStorage` |
| `auth_fetch.js` | Wrapper de `fetch` que injeta o `Authorization: Bearer` |

A exportação da ICP no Resultado solicita `/api/orcamento/exportar-icp?formato=arquivos`. O servidor devolve duas partes binárias de um único cálculo e a interface salva a ICP antes do relatório. O cabeçalho da nota identifica os arquivos da ICP e do PDF SAP. [TASK-295](tasks/TASK-295-04-12-2026.md).

### Estado em `localStorage` (contrato entre páginas)

| Chave | Escrita em | Leitura em |
|---|---|---|
| `processar_dados` | `script.js:836` | `resumo.js:57` |
| `orcamentoPayload` | `resumo.js:1885` | `resultado_orcamento.html:1155` |
| `projeto_selecionado`, `projeto_selecionado_codigo` | `resumo.html`, `resumo.js` | `resumo.js`, cálculo |
| `regras_orcamento_<projCode>` | `resumo.js:salvarRegras` | `resumo.js:carregarRegras` |
| `numero_obra` | `resumo.html`, `resultado_orcamento.html` | `resultado_orcamento.html` |
| `auth_token`, `user_id`, `user_email`, `is_admin` | `login.js` | `auth_fetch.js` e páginas |
| `ai_provider`, `gemini_api_key`, `gemini_model`, `openai_api_key`, `openai_model`, `anthropic_api_key`, `anthropic_model` | `resumo.js` | `resumo.js` |

⚠️ `localStorage` é o mecanismo de transporte entre telas. Qualquer mudança no formato de
`processar_dados` ou `orcamentoPayload` quebra a página seguinte — são **contratos**, trate-os como tal.

---

## 8. Detalhamento das regras principais (entrada → regra → saída)

> Exemplos construídos a partir do código citado. Onde o exemplo depende de dados reais da base
> técnica, está marcado.

### 8.1 Operação pela cor — RN-01
```
ENTRADA   texto="DT11/300", cor="#FF0000"
REGRA     computeRowLogic: cor #FF0000 → I
SAÍDA     { operacao: "I" }

ENTRADA   texto="DT11/300", cor="#808080"   (cinza: |R-G|<5, |G-B|<5, 20<R<230)
REGRA     computeRowLogic: isGray → R
SAÍDA     { operacao: "R" }
```

### 8.2 Linha viva pelo layer — RN-02
```
ENTRADA   texto="1-CFU", cor="#FF0000", layer="01_LV"
REGRA     cor vermelha → I ; layer 01_LV → prefixa "*"
SAÍDA     { operacao: "*I" }
```

### 8.3 Retensionamento — RN-02
```
ENTRADA   texto="TR-2", cor preta, layer="01_RETENS"
REGRA     preto + layer de retensionamento + /TR\s*-\s*([123])/
SAÍDA     { entidade: "TRAFO", ativo: "1-RTR2", operacao: "I" }

ENTRADA   texto="3-100A", cor preta, layer="01_RETENS_LV"
REGRA     preto + layer + /^([123])\s*-\s*100\s*A/
SAÍDA     { entidade: "CHAVE", ativo: "3-RCFU", operacao: "*I" }
```

### 8.4 Normalização de texto livre — `processAtivoFormula`
```
"INSTALAR 01 U3"        → "1-U3"
"ROÇADO DE 35 METROS"   → "35-ROCO"
"REC. CALÇADA (2)"      → "2-RECAL"
"CONC. BASE 3X"         → "3-BASE"
"AFASTADOR"             → "1-AF"
"TR-1-45kVA"            → "1-TR1"
"1-100A-3H"             → "1-CFU 1-EF3H"
```

### 8.5 Quantidade de ativos do cabo — RN-04
```
"CAA 2 ABC 35 m"  → fase="ABC" (3 chars)            → qtdAtivos = 3
"CAA 2 A 35 m"    → prefixo CAA2 + fase 1 char      → qtdAtivos = 2   (len+1)
"CA 4 AB 20 m"    → prefixo CA4                     → qtdAtivos = 3   (len+1)
"M1x1x16+16 3 40 m" → prefixo começa com M          → qtdAtivos = 1
"CAZ 9,5 ABC 10 m"  → prefixo CAZ                   → qtdAtivos = 1
"P50"  (standalone, linha seguinte "CAA 2 ABC 35 m") → herda fase "ABC" → qtdAtivos = 3
```

### 8.6 Motor de regras de conversão — RN-05
```
REGRA     origem=CABOS, op_de=(vazio), ativo_de=(vazio), acao=ADICAO,
          fator=1.05, arredondamento=NORMAL
ENTRADA   { origem:"CABOS", operacao:"I", ativo:"CAA2", qtd:100 }
APLICAÇÃO qtd × 1.05 = 105 → arredonda 2 casas
SAÍDA     mantém o original { ativo:"CAA2", qtd:100 }   (ADIÇÃO não remove)
          + gera             { ativo:"CAA2", qtd:105 }

REGRA     origem=OUTROS, ativo_de=TERRA1, acao=SUBST, ativo_para=TERRA3, fator=1
ENTRADA   { origem:"OUTROS", operacao:"I", ativo:"TERRA1", qtd:2 }
SAÍDA     apenas { ativo:"TERRA3", qtd:2 }   (SUBST remove o original)
```
Padrões aceitos em `ativo_de`/`op_de`/`origem`: vazio = qualquer; `CA%` = LIKE;
`CAA\d+` = regex (ancorada automaticamente com `^…$`).

### 8.7 Cascata de resolução na base técnica — RN-06 / RN-07
```
ENTRADA   ativo = "DT9/150", origem = "OUTROS", projeto = "RONDONIA"

PASSO 1   ATIVO exato "DT9/150"  → encontrado (linha do seed)
          componente = "9150"
PASSO 7   expande TODOS os códigos do componente "9150":
            1015  MAO-DE-OBRA  Poste Limpo …     fator_i=1.0  fator_r=1.0
            22758 MATERIAL     POSTE CONCRETO …  fator_i=1.0  fator_r=1.0
SAÍDA     2 linhas no orçamento, cada uma com total = qtd × fator
```
Não achando por `ATIVO` (ou apelido), tenta `COMPONENTE` exato → `CÓDIGO` direto (fatores forçados a `1.0`).
A descrição (`DESC_ATIVO`) **não** resolve nome (TASK-122). Falhando tudo, o ativo entra em `nao_encontrados`
e a linha fica destacada em vermelho na Totalizadora.

**Filtros por linha (TASK-078):** em TODOS os passos acima, na expansão do componente e no código direto, uma linha da base só
conta se passar em (a) `origem` (CABOS/OUTROS) e (b) `lv` (`services/orcamento_lv.py`): `A` vale para qualquer operação; `LV` só para
operações com `*` (`*I`, `*R`, `*M` = linha viva); `LM` só para operações sem `*`. Ativo que só existe com o outro tipo vai para
`nao_encontrados` como `"ATIVO (só existe para linha morta|viva)"`.

**Arredondamento por linha (TASK-107):** a linha da base tem `arred` (`services/orcamento_arred.py`): na soma por código, a quantidade de cada uso (`qtd × fator_i` ou `fator_r`) passa por `aplicar_arred` antes de somar — `NORMAL` não arredonda o uso (o total sai com 2 casas), `INTEIRO` arredonda a 0 casas (meio para cima), `CIMA` e `BAIXO` vão ao inteiro acima/abaixo. Vazio/ausente/desconhecido = `NORMAL`. Código direto (passo 5) usa fatores e `arred` neutros.

**Fator em fórmula (TASK-109):** `fator_i`/`fator_r` da linha podem ser uma fórmula guardada em `formula_i`/`formula_r` (`services/fator_formula.py`, avaliador sem `eval`). Cada uso da linha (`componentes_qtd`) carrega os parâmetros do pedido; `_fator_do_uso` avalia a fórmula (ex.: `=NUM(fios)/8`) ou usa o número, e só depois vem o `arred` da TASK-107. Fórmula com erro: aviso e a linha não soma no uso. `validar_base` exige que a fórmula use só parâmetros declarados pelo ativo da linha.

**Ativo composto (TASK-110):** linha da base `NOME:=item + qtd*item` (só definição, sem código/componente) lida por `analisar_composto`; `compostos_do_projeto` monta o mapa por projeto e `_expandir_compostos` (em `processar_calculo`, antes da busca no passo 3) substitui o pedido do composto pelos itens com a quantidade multiplicada, em cadeia e com proteção contra ciclo. O composto nunca vira linha de cálculo.

Ao montar o Resultado, o Resumo associa um identificador efêmero ao pedido e guarda as referências às linhas de origem. A navegação da ICP compara o identificador e o conteúdo das linhas da obra antes de mostrar destinos no mapa.

A prévia da publicação de um ativo usa o SQLite local para validar o rascunho e montar as diferenças. O Supabase é consultado ao publicar para comparar a assinatura da definição atual e obter os IDs das linhas a trocar. O cálculo de simulação é feito quando solicitado.

**Ativos com parâmetros (TASK-079):** `N1(XLPE,DT)` é nome-base `N1` + parâmetros. A base declara `N1=N1(cabo=XLPE, poste=DT)` (1ª linha do ativo) e
os grupos `N1(cabo=XLPE)`… (cada grupo com o seu COMPONENTE); `_preparar_parametros` troca cada grupo por uma chave própria no índice e o
pedido seleciona o grupo comum + os grupos cujos parâmetros ele satisfaz (`services/ativo_parametros.py`, espelhado em
`static/ativo_parametros.js`). Os demais passos (origem, LV, soma por código) não mudam.
TASK-080: os grupos aceitam restrições `=`/`!=` com lista (`|`) e curinga (`%`) — `{op, alts}` por parâmetro; o pedido segue concreto. `preencher_componentes` gera o COMPONENTE dos grupos na gravação da base. Base sem a coluna ou com `lv` vazio = `A` (resultado idêntico ao anterior,
provado por `tests/referencia_orcamento_calc_antes_lv.py`).

TASK-081: o texto de Outros pode vir no formato antigo (`2-N3 1-T3`) ou compacto (`11600D, 2 N3, T3`), nunca misturados. `services/anotacao_outros.py` (espelho `static/anotacao_outros.js`) traduz de forma implícita: apelidos da base → nome oficial, poste compacto → `DT11/600`, parâmetro `poste` (forma compacta, ex.: `N3(11600D)`) pelo poste mais próximo à esquerda, e a regra do M/*M (poste ignorado, demais itens `I`/`*I`). O leitor do formato antigo é injetado por quem chama (`orcamento_calc._classico_outros`, `resumo.js _classicoTotalizadora`, `autonomo.totalizadora.classico_totalizadora`). A célula do usuário nunca é reescrita.

TASK-083: a linha de Cabos pode vir no formato antigo (`ATIVO FASE COMPRIMENTO`) ou na notação do LABEL (`3xA35P(7,94)-13,8kV 45 m`); `services/anotacao_cabos.py` (espelho `static/anotacao_cabos.js`) traduz de forma implícita para (cabo × fases + neutro à parte). O cálculo do backend não muda: a Totalizadora já entrega `ATIVO 1 COMPRIMENTO` por ativo.

TASK-084: a vinculação cabo⇄estrutura tem duas tabelas por projeto (`vinculacao_config`: cabos, estruturas, ordem_maior, scripts). A lógica pura vive em `services/vinculacao_regras.py` (espelho `static/vinculacao_regras.js`): `analisar` dá o estado de cada cabo/estrutura e o valor do parâmetro `cabo`; a Totalizadora injeta esse valor na estrutura (`parametros_linha` em `interpretar_linha`) quando o pedido não o traz. O cabo fictício é só um código guardado na linha de Outros (`cabosFicticios`). O modal é `static/vinculacao_ui.js` (host = `window.VinculacaoHost` em `resumo.js`).

O editor do mapa insere linhas por `VinculacaoHost` no Resumo e usa o histórico habitual. `_mapaId` e `_mapaPosteRef` guardam o agrupamento explícito de pontos no envelope v1. O motor de vinculação continua usando as unidades das linhas de Outros, e os fictícios usam `cabosFicticios` ou `cabosFicticiosSlots`. Adicionar uma obra às tabelas recria as identidades das cópias e ajusta as referências dos cabos às novas linhas. [TASK-220](tasks/TASK-220-22-11-2026.md).

O mapa aplica `planejarVinculosDoMapa` aos pontos afetados pelas ações de montagem. O plano usa as unidades e os ocupantes da análise vigente, incluindo fictícios, e considera apenas chegadas confirmadas em `vinculoPostes`. Os vínculos são acrescentados a `vinculoEstruturas` no mesmo passo do histórico. A origem `mapa` identifica cabos com vínculos exclusivamente automáticos feitos no mapa. **Editar poste** valida a linha e os dados do grupo juntos. Se houver mudança de índices, `aplicarLista` remapeia os vínculos. [TASK-231](tasks/TASK-231-23-11-2026.md).

A edição de um cartão envia a linha original ao `VinculacaoHost` junto com os campos editados. O Resumo valida a identidade da linha e simula as regras de vinculação antes de gravar. Em Demais Ativos, mantém o código no mesmo índice quando uma estrutura já tem vínculos. O nível explícito da linha tem precedência para a cor do vão. [TASK-223](tasks/TASK-223-22-11-2026.md).

`_mapaPoste` guarda a posição visual inclusive para pontos com `_poste` de CAD. Uma âncora usa uma linha congelada identificada por `_mapaPosteFicticio`. Seus nomes são guardados em `_mapaEstruturasFicticias`. A associação visual fica em `_mapaAncoras` no cabo e usa a identidade do ponto, recriada ao adicionar uma cópia da obra. A vinculação automática respeita a topologia explícita mesmo quando os pontos escolhidos não têm estruturas reais. [TASK-222](tasks/TASK-222-22-11-2026.md).

A edição manual do traçado registra `vinculoPostes` e a marca `_mapaTopologia` no cabo. O grafo usa esses pontos como referência explícita, inclusive se todas as pontas foram soltas. A geometria original permanece no arquivo. O painel interno escreve em `vinculoEstruturas` e usa as regras de compatibilidade existentes. `AtivoSugestao` renderiza a lista no diálogo ativo e filtra os ativos pela origem e pelo projeto. [TASK-221](tasks/TASK-221-22-11-2026.md).

Em obras sem traçado explícito no mapa, os vínculos confirmados ajudam a desenhar os vãos. Atribuições de **Cabos ⇄ Postes** e extremidades de geometria identificam os postes candidatos ao lote. A proposta é conferida de novo ao aplicar e usa o histórico do Resumo. `_mapaPoste` e `_mapaCabo` são pares normalizados guardados nas linhas de Outros e Cabos pelo histórico, pelo arquivo de trabalho e pelo exportador v1. Esses campos só descrevem a vista esquemática. [TASK-219](tasks/TASK-219-22-11-2026.md).

O mapa envia ao chat os IDs das linhas do poste ou do trecho selecionado. `consultar_vinculos` usa o analisador Python e a configuração vigente do projeto para apresentar ocupação, critérios e pendências. A consulta de tabelas oferece filtro e paginação. Skills novas são publicadas em `data/skills/projeto-<código>` ou no diretório de dados do usuário, com histórico local por hash. A precedência de leitura é código, pasta legada por nome e escopo geral. [TASK-205](tasks/TASK-205-20-11-2026.md).

`static/resumo.js` confere o estado das tabelas, os objetos de linha e a obra ativa para detectar planos desatualizados. A cópia de trabalho é normalizada e os vínculos de postes e estruturas são remapeados antes de simular ou aplicar. A prévia e **Montar Orçamento** compartilham a construção da Totalizadora e do payload. `POST /api/assistente/previa` compara quantidades por operação, código e mão de obra com a base do usuário no servidor. [TASK-204](tasks/TASK-204-20-11-2026.md).

### 8.8 Soma por código — RN-09
```
ENTRADA   3 itens resolvidos para o código 1015 (MAO-DE-OBRA):
            qtd=2 op=I fator_i=1.0
            qtd=1 op=I fator_i=1.0
            qtd=4 op=R fator_r=1.0
REGRA     chave (1015, "MAO-DE-OBRA"); I/*I → soma_i; demais → soma_r
SAÍDA     { operacao:"I", codigo:"1015", total:3.0 }
          { operacao:"R", codigo:"1015", total:4.0 }
```

### 8.9 Prioridade de projeto — RN-08
```
BASE      linha A: ativo=CFU projeto="RONDONIA"
          linha B: ativo=CFU projeto=""            (genérica)
          linha C: ativo=CFU projeto="PARAIBA/BAHIA"

req_projeto = "RONDONIA"  → usa apenas a linha A
req_projeto = "CEARA"     → nenhuma exata, nenhuma… usa a genérica B
req_projeto = "" (vazio)  → usa a genérica B
```

---

## 9. Arquitetura conceitual (CABOS/POSTES → CONTEXTO → UNIFICADA → CÁLCULO)

Correspondência entre o modelo conceitual e o que existe no código:

| Etapa conceitual | Implementação real | Situação |
|---|---|---|
| Entrada **CABOS** | `tableStates.cabos` (entidade `CABO`), origem `"CABOS"` | ✅ existe |
| Entrada **POSTES** | **não é uma origem separada.** `POSTE` é uma das 10 *entidades*, e postes entram pela tabela **OUTROS**. Existe um modal "Gerador de Códigos — POSTES E ESTRUTURAS" (`resumo.js:2085`) que **alimenta a tabela OUTROS** | ⚠️ diverge do modelo conceitual |
| **CONTEXTO / REGRAS** | duas camadas distintas: (a) classificação automática por cor/layer/texto (`computeRowLogic`); (b) Tabela de Regras de Conversão (motor `ADIÇÃO`/`SUBST` com fator, arredondamento e limites) | ✅ existe, em duas partes |
| **CAMADA UNIFICADA** | `rawItems[]` em `syncTotalizadora` → Tabela Totalizadora. Mantém `origem` (procedência) e `baseId` `TOT-n` (agrupamento/rastreabilidade) | ✅ existe, sem esse nome no código |
| **CÁLCULO** | `processar_calculo()` no backend | ✅ existe |
| **RESULTADO** | `{operacao, mdo, codigo, desc_codigo, filtro, total}` | ⚠️ ver abaixo |

Sobre os campos esperados no resultado final: o cálculo devolve `codigo`, `desc_codigo`, `mdo`,
`filtro`, `operacao` e `total`. **`ativo`, `desc_ativo`, `fator`, `fator_i` e `fator_r` não são
devolvidos** — eles são *insumos* do cálculo (colunas da base técnica) e se perdem na agregação por
`(codigo, mdo)`. Se o resultado final precisar carregar o ativo de origem, isso é uma mudança de
comportamento, não uma correção.

### Regras de ativos U1–U4, U23, U32, TR
`U1`, `U2`, `U3`, `U4`, `U23`, `U32` aparecem **apenas** em `prompt_rede_eletrica.txt` (lista de
códigos válidos para a IA) e, como dados, nas linhas da base técnica. **Não existe lógica de código
que trate esses ativos de forma especial** — eles são resolvidos pela cascata genérica da seção 8.7.
Sobre `TR`: o código trata `TR-1/TR-2/TR-3` → `1-TR1/1-TR2/1-TR3` e `RTR1/RTR2/RTR3`
(retensionamento). A notação `TR+1`, `TR+2`, `TR+3` **não existe no código**.

---

## 10. Dependências entre módulos

```
app.py
 ├── config ─────────────► (todos)
 ├── database ──────────► routers/*, services/sync_service, offline_queue
 ├── middleware.auth_middleware ──► routers/auth, orcamento, obras, recs, projetos, admin
 ├── websocket_manager ─► routers/upload, services/connectivity_monitor, realtime_sync
 └── routers/
      ├── upload ──────► services/pdf_service, dxf_service, websocket_manager
      ├── orcamento ───► services/orcamento_calc, sync_service
      ├── auth ────────► services/supabase_client, database, middleware
      ├── admin ───────► services/supabase_client, database
      ├── ai_chat ─────► database, config.PROMPT_PATH
      ├── update ──────► services/auto_updater
      └── health ──────► services/sync_service

services/sync_service ──► supabase_client, offline_queue, database
services/offline_queue ─► supabase_client, database
services/realtime_sync ─► supabase_client, database, websocket_manager
services/orcamento_calc ─► (nenhuma — função pura, só stdlib `re`)
```

`orcamento_calc.py` não importa nada do projeto: é testável isoladamente e é o melhor ponto
para cobertura de testes.

---

## 11. Duplicação conhecida de lógica

`static/script.js` e `static/resumo.js` contêm **cópias independentes** de:
- `isGray()` (`script.js:278`, `resumo.js:129`)
- `processAtivoFormula()` (`script.js:295`, `resumo.js:137`)
- a cascata de classificação de entidade (`script.js:updateRowLogic:360`,
  `resumo.js:computeRowLogic:181`, `resumo.js:autoClassifyEntidade:1006`)

Alterar uma regra de classificação exige alterar **todas** as cópias, senão a aba principal e a aba
de resumo passam a discordar. Ver RULES.md, Regra 4.

Também (TASK-011): a normalização do ativo da tabela **Cabos** (`CAA 2` → `CAA2`, `P 50` → `P50`, remoção
de `/` e do `m` final) existe em `static/resumo.js` (`calcularQtdAtivos`, `extrairPrefixoEComprimentoCabo`)
e em `services/validacao_planilhas.py` (`_tokens_cabo_tabela`). Mudou a regra no frontend → ajuste o validador.

A montagem do payload de cálculo (Totalizadora → `cabos`/`outros`) está em `obterPayloadCalculo()` (`static/resumo.js`), usada pelo botão "Montar Orçamento" e pela validação.
