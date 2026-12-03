"""
database.py — Inicialização do banco de dados SQLite e acesso centralizado.

Usa bcrypt para hashing de senhas. Admin inicial configurado via variáveis de ambiente.
Inclui tabela sync_log para controle de sincronização offline-first.
"""
import sqlite3
import csv
import io
import os
import json
import bcrypt
from config import (
    DB_PATH, SEED_CSV_PATH, logger,
    REGRAS_LEITOR_PROCESSAMENTO_SEED_PATH, REGRAS_LEITOR_CLASSIFICACAO_SEED_PATH,
    REGRAS_VINCULACAO_SEED_PATH,
    VALIDACOES_SEED_DIR, REGRAS_DOMINIO_SEED_PATH, AJUSTES_SEED_PATH,
)
from services.prompts_validacao import ler_sementes
from services.orcamento_lv import lv_tolerante
from services.orcamento_arred import arred_tolerante


def get_connection() -> sqlite3.Connection:
    """Retorna uma conexão SQLite configurada. Caller é responsável por fechar."""
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")  # Melhor concorrência
    return conn


def get_row_connection() -> sqlite3.Connection:
    """Retorna uma conexão SQLite com row_factory = sqlite3.Row."""
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.row_factory = sqlite3.Row
    return conn


def hash_password(password: str) -> str:
    """Hash de senha usando bcrypt (com salt automático)."""
    return bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")


def verify_password(password: str, hashed: str) -> bool:
    """Verifica senha contra hash bcrypt. Suporta legado SHA-256 para migração."""
    try:
        return bcrypt.checkpw(password.encode("utf-8"), hashed.encode("utf-8"))
    except (ValueError, TypeError):
        # Fallback: tenta SHA-256 para senhas legadas (migração automática)
        import hashlib
        if hashlib.sha256(password.encode()).hexdigest() == hashed:
            return True
        return False


def _migrate_legacy_password(email: str, password: str, conn: sqlite3.Connection):
    """Migra senha legada SHA-256 para bcrypt automaticamente."""
    new_hash = hash_password(password)
    cursor = conn.cursor()
    cursor.execute(
        "UPDATE usuarios_locais SET senha_hash = ? WHERE email = ?",
        (new_hash, email)
    )
    conn.commit()
    logger.info(f"Senha migrada para bcrypt: {email}")


def _seed_regras_leitor(cursor: sqlite3.Cursor):
    """
    Seed inicial das regras do leitor (TASK-006), para os projetos PARAIBA (código "027") e
    RONDONIA (código "229"), só para o projeto que ainda não tem linha na tabela. Ambos os projetos recebem
    o mesmo conjunto de regras — a transcrição fiel do comportamento hoje embutido em
    static/script.js — já que hoje a classificação é idêntica para qualquer projeto. Depois do
    seed, cada projeto pode editar suas próprias regras livremente.
    """
    # Semeia por projeto (INSERT OR IGNORE abaixo): um banco que já tem regras de outro projeto
    # (ex.: salvas por um admin antes do seed existir) ainda recebe 027/229 se faltarem.
    try:
        with open(REGRAS_LEITOR_PROCESSAMENTO_SEED_PATH, "r", encoding="utf-8") as f:
            regras_proc = json.load(f)
        with open(REGRAS_LEITOR_CLASSIFICACAO_SEED_PATH, "r", encoding="utf-8") as f:
            regras_cls = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError) as e:
        logger.warning(f"Seed de regras do leitor não encontrado/inválido: {e}")
        return

    # Chave é o CÓDIGO do projeto ("027"/"229"), não o nome — mesma convenção de
    # projeto_selecionado_codigo/regras_conversao.projeto_codigo em todo o resto do app.
    for projeto_codigo in ("027", "229"):
        cursor.execute(
            "INSERT OR IGNORE INTO regras_leitor_processamento (projeto_codigo, regras_json) VALUES (?, ?)",
            (projeto_codigo, json.dumps(regras_proc, ensure_ascii=False))
        )
        cursor.execute(
            "INSERT OR IGNORE INTO regras_leitor_classificacao (projeto_codigo, regras_json) VALUES (?, ?)",
            (projeto_codigo, json.dumps(regras_cls, ensure_ascii=False))
        )
    logger.info(f"Seed de regras do leitor concluído: {len(regras_proc)} regras de processamento, "
                f"{len(regras_cls)} de classificação, para PARAIBA e RONDONIA.")
    _seed_regras_leitor_pernambuco(cursor)


def _seed_regras_leitor_pernambuco(cursor: sqlite3.Cursor):
    """TASK-082/177: regras do leitor dos projetos que têm pacote de partida embutido (data/pacotes/<id>/: hoje o de Pernambuco, código "081" no manifesto), do zero (postes compactos e
    cabos pelo LABEL). Só para quem ainda não tem linha; depois disso o admin edita livremente. (O nome da função é histórico: ela não conhece projeto nenhum.)"""
    try:
        from services import pacote_projeto as pp
        pacotes = pp.pacotes_embutidos()
    except Exception as e:  # noqa: BLE001
        logger.warning(f"Pacotes de partida indisponíveis: {e}")
        return
    for m in pacotes.values():
        codigo = str(m.get("projeto_codigo_padrao") or "").strip()
        proc, cls = pp.parte_embutida(m["id"], "leitor_processamento"), pp.parte_embutida(m["id"], "leitor_classificacao")
        if not codigo or not isinstance(proc, list) or not isinstance(cls, list):
            continue
        cursor.execute("INSERT OR IGNORE INTO regras_leitor_processamento (projeto_codigo, regras_json) VALUES (?, ?)", (codigo, json.dumps(proc, ensure_ascii=False)))
        cursor.execute("INSERT OR IGNORE INTO regras_leitor_classificacao (projeto_codigo, regras_json) VALUES (?, ?)", (codigo, json.dumps(cls, ensure_ascii=False)))


def _seed_regras_vinculacao(cursor: sqlite3.Cursor):
    """
    Seed inicial das regras de vinculação estrutura<->cabo (TASK-032), para os projetos PARAIBA
    ("027") e RONDONIA ("229"), só para o projeto que ainda não tem linha na tabela. Mesmo padrão de
    _seed_regras_leitor.
    """
    cursor.execute("SELECT COUNT(*) FROM regras_vinculacao")
    if cursor.fetchone()[0] > 0:
        return  # já semeado

    try:
        with open(REGRAS_VINCULACAO_SEED_PATH, "r", encoding="utf-8") as f:
            regras = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError) as e:
        logger.warning(f"Seed de regras de vinculação não encontrado/inválido: {e}")
        return

    for projeto_codigo in ("027", "229"):
        cursor.execute(
            "INSERT OR IGNORE INTO regras_vinculacao (projeto_codigo, regras_json) VALUES (?, ?)",
            (projeto_codigo, json.dumps(regras, ensure_ascii=False))
        )
    logger.info(f"Seed de regras de vinculação concluído: {len(regras)} regras, para PARAIBA e RONDONIA.")


def _seed_prompts_validacao(cursor: sqlite3.Cursor):
    """
    Seed dos prompts de validação (TASK-012) a partir de data/validacoes/*.md, sob o projeto
    "DEFAULT". Idempotente por prompt (INSERT OR IGNORE): um prompt novo adicionado ao repositório
    aparece na próxima inicialização, e um já editado pelo admin nunca é sobrescrito.
    """
    sementes, ignorados = ler_sementes(VALIDACOES_SEED_DIR)
    for nome, motivo in ignorados:
        logger.warning(f"Seed de prompt de validação ignorado ({nome}): {motivo}")
    for prompt_id, texto in sementes.items():
        cursor.execute(
            "INSERT OR IGNORE INTO prompts_validacao (projeto_codigo, prompt_id, conteudo) VALUES ('DEFAULT', ?, ?)",
            (prompt_id, texto)
        )


def _seed_regras_dominio(cursor: sqlite3.Cursor):
    """
    Seed das regras de domínio (TASK-013) sob o projeto "DEFAULT", só se ainda não houver versão
    DEFAULT. Todas as regras da semente vêm com ativa=false: o admin liga cada uma depois de revisar.
    """
    cursor.execute("SELECT COUNT(*) FROM regras_dominio WHERE projeto_codigo = 'DEFAULT'")
    if cursor.fetchone()[0] > 0:
        return
    try:
        with open(REGRAS_DOMINIO_SEED_PATH, "r", encoding="utf-8") as f:
            semente = json.load(f)  # container v2: {"versao": 2, "grupos": {...}, "regras": [...]}
    except (FileNotFoundError, json.JSONDecodeError) as e:
        logger.warning(f"Seed de regras de domínio não encontrado/inválido: {e}")
        return
    cursor.execute(
        "INSERT OR IGNORE INTO regras_dominio (projeto_codigo, regras_json) VALUES ('DEFAULT', ?)",
        (json.dumps(semente, ensure_ascii=False),)
    )


def _seed_ajustes_planilhas(cursor: sqlite3.Cursor):
    """Seed dos ajustes (receitas) das planilhas (TASK-023) sob "DEFAULT", só se ainda não houver. Todas vêm desligadas."""
    cursor.execute("SELECT COUNT(*) FROM ajustes_planilhas WHERE projeto_codigo = 'DEFAULT'")
    if cursor.fetchone()[0] > 0:
        return
    try:
        with open(AJUSTES_SEED_PATH, "r", encoding="utf-8") as f:
            semente = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError) as e:
        logger.warning(f"Seed de ajustes não encontrado/inválido: {e}")
        return
    cursor.execute(
        "INSERT OR IGNORE INTO ajustes_planilhas (projeto_codigo, ajustes_json) VALUES ('DEFAULT', ?)",
        (json.dumps(semente, ensure_ascii=False),)
    )


def init_db():
    """Cria todas as tabelas e faz seed automático se necessário."""
    conn = get_connection()
    cursor = conn.cursor()

    # Tabela Obras
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS obras (
            id TEXT PRIMARY KEY,
            nome TEXT NOT NULL,
            data TEXT NOT NULL,
            dados_json TEXT NOT NULL,
            user_id TEXT,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE obras ADD COLUMN user_id TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE obras ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE obras ADD COLUMN projeto TEXT DEFAULT '229'")
    except sqlite3.OperationalError:
        pass
    # TASK-057: visibilidade (0 = particular, padrão; 1 = pública no projeto) e nome curto do dono
    for ddl in ("ALTER TABLE obras ADD COLUMN publica INTEGER DEFAULT 0", "ALTER TABLE obras ADD COLUMN dono_nome TEXT",
                "ALTER TABLE obras ADD COLUMN tipo TEXT DEFAULT 'obra'"):   # TASK-058: 'obra' | 'modelo'
        try:
            cursor.execute(ddl)
        except sqlite3.OperationalError:
            pass

    # Tabela Regras de Aprendizado
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            conteudo TEXT NOT NULL,
            embedding TEXT,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE regras ADD COLUMN embedding TEXT")
    except sqlite3.OperationalError:
        pass  # Column already exists
    try:
        cursor.execute("ALTER TABLE regras ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE regras ADD COLUMN projeto_codigo TEXT DEFAULT '229'")
    except sqlite3.OperationalError:
        pass

    # Tabela Configurações
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS configuracoes (
            chave TEXT PRIMARY KEY,
            valor TEXT NOT NULL
        )
    ''')

    # Tabelas Regras do Leitor (TASK-006) — Processamento e Classificação, uma linha por projeto
    # com um array JSON de regras (mesmo padrão de regras_conversao/TASK-003).
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_leitor_processamento (
            projeto_codigo TEXT PRIMARY KEY,
            regras_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_leitor_classificacao (
            projeto_codigo TEXT PRIMARY KEY,
            regras_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')

    # Histórico de versões das Regras do Leitor (TASK-007) — a versão sobrescrita por um POST
    # é preservada aqui antes de ser substituída, para permitir reverter pela UI (admin).
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_leitor_processamento_historico (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_codigo TEXT NOT NULL,
            regras_json TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_leitor_classificacao_historico (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_codigo TEXT NOT NULL,
            regras_json TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT
        )
    ''')
    _seed_regras_leitor(cursor)

    # Regras de Vinculação Estrutura<->Cabo (TASK-032) — uma linha por projeto com um array JSON
    # de regras, mesmo padrão de regras_leitor_*/regras_conversao.
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_vinculacao (
            projeto_codigo TEXT PRIMARY KEY,
            regras_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    _seed_regras_vinculacao(cursor)

    # TASK-084: Tabela de Cabos + Tabela de Estruturas + scripts da vinculação — uma linha por projeto com um JSON (sem linha = migra as regras
    # antigas acima; Pernambuco ("081") nasce com o ponto de partida de data/vinculacao_pernambuco_seed.json, na leitura).
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS vinculacao_config (
            projeto_codigo TEXT PRIMARY KEY,
            config_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')

    # TASK-131: configuração de LEITURA do plugin do nanoCAD por projeto (layers da rede MT/BT, blocos de poste, guias, raios):
    # um JSON por projeto, para valer em qualquer computador. Sem linha = o plugin usa o padrão / a configuração local.
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS plugin_leitura_config (
            projeto_codigo TEXT PRIMARY KEY,
            config_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')

    # Atalhos e favoritos dos modais geradores (TASK-068) — um JSON por (projeto, modal). Escopo "Projeto" na nuvem;
    # o escopo "Computador" fica só no localStorage do navegador.
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS atalhos_modais (
            projeto_codigo TEXT NOT NULL,
            modal TEXT NOT NULL,
            dados_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now')),
            PRIMARY KEY (projeto_codigo, modal)
        )
    ''')

    # Prompts de validação (TASK-012) — um texto (cabeçalho + corpo) por (projeto, prompt), com
    # histórico de versões para reverter pela UI (admin). "DEFAULT" vale para todo projeto sem
    # versão própria.
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS prompts_validacao (
            projeto_codigo TEXT NOT NULL,
            prompt_id TEXT NOT NULL,
            conteudo TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now')),
            PRIMARY KEY (projeto_codigo, prompt_id)
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS prompts_validacao_historico (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_codigo TEXT NOT NULL,
            prompt_id TEXT NOT NULL,
            conteudo TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT
        )
    ''')
    _seed_prompts_validacao(cursor)

    # Regras de domínio (TASK-013) — array JSON de regras por projeto ("DEFAULT" = padrão de quem
    # não tem versão própria) + histórico de versões para reverter pela UI (admin).
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_dominio (
            projeto_codigo TEXT PRIMARY KEY,
            regras_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS regras_dominio_historico (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_codigo TEXT NOT NULL,
            regras_json TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT
        )
    ''')
    _seed_regras_dominio(cursor)

    # Ajustes (receitas) das planilhas (TASK-023, ADR-006) — container por projeto ("DEFAULT" = padrão; projeto = overlay)
    # + histórico para reverter. Mesmo desenho de regras_dominio.
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ajustes_planilhas (
            projeto_codigo TEXT PRIMARY KEY,
            ajustes_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ajustes_planilhas_historico (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_codigo TEXT NOT NULL,
            ajustes_json TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT
        )
    ''')
    _seed_ajustes_planilhas(cursor)

    # Contextos dentro de um projeto (TASK-044) — metadados de quais contextos existem por projeto;
    # compartilhável no futuro por outros mecanismos além de Ajustes (ex.: Regras de Domínio).
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS contextos (
            projeto_codigo TEXT NOT NULL,
            contexto TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT,
            PRIMARY KEY (projeto_codigo, contexto)
        )
    ''')

    # Overlay de Ajustes por contexto (TASK-044) — terceira camada sobre padrão+projeto, mesmo
    # shape de overlay de services/ajustes_camadas.py, só que chaveado por (projeto_codigo, contexto).
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ajustes_contextos (
            projeto_codigo TEXT NOT NULL,
            contexto TEXT NOT NULL,
            ajustes_json TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now')),
            PRIMARY KEY (projeto_codigo, contexto)
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ajustes_contextos_historico (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_codigo TEXT NOT NULL,
            contexto TEXT NOT NULL,
            ajustes_json TEXT NOT NULL,
            criado_em TEXT DEFAULT (datetime('now')),
            criado_por TEXT
        )
    ''')

    # Tabela Orçamento (Customizado do Usuário)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS tabela_orcamento (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id TEXT,
            ativo TEXT,
            desc_ativo TEXT,
            componente TEXT,
            projeto TEXT,
            mdo TEXT,
            codigo TEXT,
            desc_codigo TEXT,
            fator_i REAL,
            fator_r REAL,
            filtro TEXT,
            origem TEXT,
            lv TEXT DEFAULT 'A',
            arred TEXT DEFAULT 'NORMAL',
            formula_i TEXT DEFAULT '',
            formula_r TEXT DEFAULT '',
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE tabela_orcamento ADD COLUMN filtro TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento ADD COLUMN user_id TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento ADD COLUMN origem TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento ADD COLUMN lv TEXT DEFAULT 'A'")   # TASK-078: LV / LM / A
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento ADD COLUMN arred TEXT DEFAULT 'NORMAL'")   # TASK-107: NORMAL / INTEIRO / INTEIRO_MIN1 / CIMA / BAIXO
    except sqlite3.OperationalError:
        pass
    for coluna_formula in ("formula_i", "formula_r"):                                                # TASK-109: fator em fórmula ("=NUM(fios)/8"); fator_i/fator_r ficam 0
        try:
            cursor.execute(f"ALTER TABLE tabela_orcamento ADD COLUMN {coluna_formula} TEXT DEFAULT ''")
        except sqlite3.OperationalError:
            pass

    # Tabela Orçamento Mestre (Admin)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS tabela_orcamento_master (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ativo TEXT,
            desc_ativo TEXT,
            componente TEXT,
            projeto TEXT,
            mdo TEXT,
            codigo TEXT,
            desc_codigo TEXT,
            fator_i REAL,
            fator_r REAL,
            filtro TEXT,
            origem TEXT,
            lv TEXT DEFAULT 'A',
            arred TEXT DEFAULT 'NORMAL',
            formula_i TEXT DEFAULT '',
            formula_r TEXT DEFAULT '',
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE tabela_orcamento_master ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento_master ADD COLUMN origem TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento_master ADD COLUMN lv TEXT DEFAULT 'A'")   # TASK-078
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE tabela_orcamento_master ADD COLUMN arred TEXT DEFAULT 'NORMAL'")   # TASK-107
    except sqlite3.OperationalError:
        pass
    for coluna_formula in ("formula_i", "formula_r"):                                                # TASK-109
        try:
            cursor.execute(f"ALTER TABLE tabela_orcamento_master ADD COLUMN {coluna_formula} TEXT DEFAULT ''")
        except sqlite3.OperationalError:
            pass
    # TASK-078: bancos antigos (e linhas sem valor) ficam todos com 'A' = vale para linha viva e morta (nada muda no cálculo).
    for tabela_lv in ("tabela_orcamento", "tabela_orcamento_master"):
        cursor.execute(f"UPDATE {tabela_lv} SET lv = 'A' WHERE lv IS NULL OR TRIM(lv) = ''")
        cursor.execute(f"UPDATE {tabela_lv} SET arred = 'NORMAL' WHERE arred IS NULL OR TRIM(arred) = ''")   # TASK-107: dados existentes = NORMAL

    # Tabela de Sessão Local (Login offline)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS sessoes (
            user_id TEXT PRIMARY KEY,
            email TEXT NOT NULL,
            access_token TEXT NOT NULL,
            refresh_token TEXT,
            is_admin BOOLEAN DEFAULT 0,
            role TEXT DEFAULT 'viewer',
            ultimo_login TEXT
        )
    ''')
    try:
        cursor.execute("ALTER TABLE sessoes ADD COLUMN role TEXT DEFAULT 'viewer'")
    except sqlite3.OperationalError:
        pass

    # Tabela de Usuários Locais (Para Login Offline e Painel Admin)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS usuarios_locais (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT UNIQUE NOT NULL,
            senha_hash TEXT NOT NULL,
            is_admin BOOLEAN DEFAULT 0,
            role TEXT DEFAULT 'viewer',
            ativo BOOLEAN DEFAULT 1,
            created_at TEXT DEFAULT (datetime('now')),
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE usuarios_locais ADD COLUMN role TEXT DEFAULT 'viewer'")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE usuarios_locais ADD COLUMN ativo BOOLEAN DEFAULT 1")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE usuarios_locais ADD COLUMN created_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE usuarios_locais ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE usuarios_locais ADD COLUMN nuvem_id TEXT")       # TASK-121: id do usuário na nuvem (o login offline usa o MESMO user_id do online)
    except sqlite3.OperationalError:
        pass
    # TASK-121: cópia local do banco da nuvem (services/copia_local.py): estado da última cópia, "foto" de cada linha na última cópia (para saber o que
    # mudou só aqui ou só na nuvem) e backup do que a nuvem sobrescreveu num conflito.
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS copia_local_meta (chave TEXT PRIMARY KEY, valor TEXT)
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS copia_local_base (tabela TEXT NOT NULL, chave TEXT NOT NULL, hash TEXT NOT NULL, PRIMARY KEY (tabela, chave))
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS conflitos_locais (
            id INTEGER PRIMARY KEY AUTOINCREMENT, tabela TEXT NOT NULL, chave TEXT NOT NULL, dados_json TEXT, motivo TEXT, em TEXT DEFAULT (datetime('now'))
        )
    ''')

    # Inserir admin padrão caso a tabela de usuarios esteja vazia
    # Credenciais lidas de variáveis de ambiente (nunca hardcoded)
    cursor.execute("SELECT COUNT(*) FROM usuarios_locais")
    if cursor.fetchone()[0] == 0:
        admin_email = os.environ.get("ADMIN_EMAIL", "admin@local.com")
        admin_password = os.environ.get("ADMIN_PASSWORD", "admin123")
        senha_hash = hash_password(admin_password)
        cursor.execute('''
            INSERT INTO usuarios_locais (email, senha_hash, is_admin, role)
            VALUES (?, ?, 1, 'admin')
        ''', (admin_email, senha_hash))
        logger.info(f"Admin inicial criado: {admin_email}")

    # Tabela Histórico REC
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS historico_rec (
            numero_obra TEXT PRIMARY KEY,
            dados_json TEXT NOT NULL,
            data_criacao TEXT NOT NULL,
            user_id TEXT,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE historico_rec ADD COLUMN user_id TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE historico_rec ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE historico_rec ADD COLUMN projeto TEXT DEFAULT '229'")
    except sqlite3.OperationalError:
        pass

    # Tabela Projetos
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS projetos (
            nome TEXT PRIMARY KEY,
            codigo TEXT NOT NULL,
            updated_at TEXT DEFAULT (datetime('now'))
        )
    ''')
    try:
        cursor.execute("ALTER TABLE projetos ADD COLUMN updated_at TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        cursor.execute("ALTER TABLE projetos ADD COLUMN pacote_inicial TEXT DEFAULT ''")      # TASK-177: pacote de partida do projeto (id de data/pacotes/<id>/); vazio = o que o manifesto declarar
    except sqlite3.OperationalError:
        pass
    cursor.execute("CREATE TABLE IF NOT EXISTS projeto_partes (projeto_codigo TEXT NOT NULL, parte TEXT NOT NULL, conteudo_json TEXT NOT NULL, updated_at TEXT DEFAULT (datetime('now')), PRIMARY KEY (projeto_codigo, parte))")
    cursor.execute("INSERT OR IGNORE INTO projetos (nome, codigo) VALUES ('PARAIBA', '027')")
    cursor.execute("INSERT OR IGNORE INTO projetos (nome, codigo) VALUES ('RONDONIA', '229')")

    # ── Tabela de Sync Log (controle de sincronização offline-first) ──
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS sync_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tabela TEXT NOT NULL,
            operacao TEXT NOT NULL,
            registro_id TEXT,
            dados_json TEXT,
            timestamp TEXT DEFAULT (datetime('now')),
            sincronizado BOOLEAN DEFAULT 0,
            tentativas INTEGER DEFAULT 0,
            erro TEXT
        )
    ''')

    # ── Tabela de Audit Log (quem fez o quê e quando) ──
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ativo_versoes (
            projeto TEXT NOT NULL,
            ativo TEXT NOT NULL,
            linhas_json TEXT NOT NULL,
            usuario TEXT,
            criado_em TEXT DEFAULT (datetime('now')),
            PRIMARY KEY (projeto, ativo)
        )
    ''')       # TASK-148: UM passo anterior por ativo (o que havia antes da última publicação) — alimenta o "Desfazer"
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id TEXT,
            email TEXT,
            action TEXT NOT NULL,
            table_name TEXT,
            record_id TEXT,
            details TEXT,
            created_at TEXT DEFAULT (datetime('now'))
        )
    ''')

    conn.commit()

    # ── Seed automático da tabela_orcamento ──
    try:
        cursor.execute("SELECT COUNT(*) FROM tabela_orcamento")
        count = cursor.fetchone()[0]
        if count == 0 and os.path.exists(SEED_CSV_PATH):
            logger.info(f"tabela_orcamento vazia -> importando seed de {SEED_CSV_PATH}")
            with open(SEED_CSV_PATH, "r", encoding="utf-8-sig") as f:
                text = f.read()
                reader = csv.DictReader(io.StringIO(text), delimiter=";")
                if not reader.fieldnames or len(reader.fieldnames) < 2:
                    f.seek(0)
                    reader = csv.DictReader(io.StringIO(f.read()), delimiter=",")
                for row in reader:
                    row_upper = {k.strip().upper(): v for k, v in row.items() if k}
                    ativo = row_upper.get("ATIVO", "")
                    codigo = row_upper.get("CODIGO", "")
                    if not ativo and not codigo:
                        continue
                    try:
                        fator_i = float(row_upper.get("FATOR I", "0").replace(",", "."))
                    except ValueError:
                        fator_i = 0.0
                    try:
                        fator_r = float(row_upper.get("FATOR R", "0").replace(",", "."))
                    except ValueError:
                        fator_r = 0.0
                    cursor.execute('''
                        INSERT INTO tabela_orcamento (ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r, filtro, lv, arred)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        ativo,
                        row_upper.get("DESC ATIVO", ""),
                        row_upper.get("COMPONENTE", ""),
                        row_upper.get("PROJETO", ""),
                        row_upper.get("MDO", ""),
                        row_upper.get("CODIGO", ""),
                        row_upper.get("DESC CODIGO", ""),
                        fator_i,
                        fator_r,
                        row_upper.get("FILTRO", ""),
                        lv_tolerante(row_upper.get("LV")),
                        arred_tolerante(row_upper.get("ARRED"))
                    ))
            conn.commit()
            cursor.execute("SELECT COUNT(*) FROM tabela_orcamento")
            logger.info(f"Seed concluido: {cursor.fetchone()[0]} linhas importadas.")
    except Exception as e:
        logger.error(f"Erro no seed automatico: {e}")

    conn.close()
