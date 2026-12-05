"""
routers/admin.py — Rotas para gerenciamento de usuários (Painel Admin).

Suporta três roles: admin, editor, viewer.
Inclui audit log e sincronização com Supabase.
"""
import io
import csv
from typing import Optional
from fastapi import APIRouter, HTTPException, Request, UploadFile, File, Form
from fastapi.responses import JSONResponse
from pydantic import BaseModel
from database import get_connection, get_row_connection, hash_password
from services.supabase_client import get_supabase, registrar_falha
from services.sync_service import (
    validar_linhas_do_projeto, normalizar_projeto, migrar_projetos_compartilhados, espelhar_master_no_pessoal,
)
from middleware.auth_middleware import get_current_user_from_state
from services import publicar_ativo as pub
from config import logger
from models import SalvarOrcamentoRequest
from services.orcamento_lv import normalizar_lv
from services.orcamento_arred import normalizar_arred
from services.fator_formula import normalizar_fator
from typing import Union
from services.ativo_parametros import agrupar_avisos, preencher_componentes, validar_base, resumo_erros

router = APIRouter(prefix="/api/admin", tags=["admin"])

# ── Roles válidas ────────────────────────────────────────────────────────────
VALID_ROLES = {"admin", "operador"}


class UserCreate(BaseModel):
    email: str
    password: str
    role: str = "operador"  # "admin", "operador"


class UserUpdate(BaseModel):
    role: str  # "admin", "operador"


class PasswordUpdate(BaseModel):
    password: str


class MasterRowCreate(BaseModel):
    ativo: str = ""
    desc_ativo: str = ""
    componente: str = ""
    projeto: str = ""
    mdo: str = ""
    codigo: str = ""
    desc_codigo: str = ""
    fator_i: Union[float, str] = 0.0      # TASK-109: número ou fórmula ("=NUM(fios)/8")
    fator_r: Union[float, str] = 0.0
    filtro: str = ""
    origem: str = ""
    lv: str = "A"          # TASK-078: LV / LM / A
    arred: str = "NORMAL"  # TASK-107: NORMAL / INTEIRO / INTEIRO_MIN1 / CIMA / BAIXO


# ── Helpers ──────────────────────────────────────────────────────────────────

def _require_admin(request: Request) -> dict:
    """Valida que o usuário autenticado é admin."""
    user = get_current_user_from_state(request)
    if user.get("role") != "admin":
        raise HTTPException(
            status_code=403,
            detail="Acesso negado. Apenas administradores podem acessar este recurso."
        )
    return user


def _audit(user: dict, action: str, table_name: str, record_id: str = None, details: str = None):
    """Registra ação no audit log."""
    try:
        conn = get_connection()
        cur = conn.cursor()
        cur.execute('''
            INSERT INTO audit_log (user_id, email, action, table_name, record_id, details)
            VALUES (?, ?, ?, ?, ?, ?)
        ''', (
            user.get("user_id"),
            user.get("email"),
            action,
            table_name,
            record_id,
            details,
        ))
        conn.commit()
        conn.close()
    except Exception as e:
        logger.warning(f"Erro ao registrar audit log: {e}")


# ── Rotas ────────────────────────────────────────────────────────────────────

@router.get("/users")
def list_users(request: Request):
    """Lista todos os usuários. Sincroniza da nuvem para o local se houver internet."""
    admin = _require_admin(request)
    supabase = get_supabase()
    conn = get_row_connection()
    cur = conn.cursor()

    if supabase:
        try:
            # Sincroniza Nuvem -> Local
            res = supabase.table("usuarios_nuvem").select("*").execute()
            cloud_users = res.data
            for cu in cloud_users:
                role = cu.get("role", "admin" if cu.get("is_admin") else "viewer")
                cur.execute('''
                    INSERT INTO usuarios_locais (email, senha_hash, is_admin, role, nuvem_id)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(email) DO UPDATE SET senha_hash=excluded.senha_hash, is_admin=excluded.is_admin, role=excluded.role, nuvem_id=excluded.nuvem_id
                ''', (cu["email"], cu["senha_hash"], int(cu.get("is_admin", False)), role, str(cu.get("id")) if cu.get("id") is not None else None))          # TASK-121: não troca o id local nem perde o id da nuvem
            conn.commit()
        except Exception as e:
            registrar_falha("admin.list_users", e)

    cur.execute("SELECT id, email, is_admin, role, ativo, created_at, updated_at FROM usuarios_locais")
    users = [dict(row) for row in cur.fetchall()]
    conn.close()
    return users


@router.post("/users")
def add_user(req: UserCreate, request: Request):
    """Adiciona um novo usuário (Nuvem + Local)."""
    admin = _require_admin(request)

    if len(req.password) < 6:
        raise HTTPException(status_code=400, detail="A senha deve ter pelo menos 6 caracteres.")

    if req.role not in VALID_ROLES:
        raise HTTPException(status_code=400, detail=f"Role inválida. Válidas: {', '.join(VALID_ROLES)}")

    senha_hash = hash_password(req.password)
    is_admin = 1 if req.role == "admin" else 0
    supabase = get_supabase()

    if supabase:
        try:
            supabase.table("usuarios_nuvem").insert({
                "email": req.email,
                "senha_hash": senha_hash,
                "is_admin": bool(is_admin),
                "role": req.role,
            }).execute()
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Erro ao inserir na nuvem: o e-mail já pode existir.")

    conn = get_connection()
    cur = conn.cursor()
    try:
        cur.execute('''
            INSERT OR REPLACE INTO usuarios_locais (email, senha_hash, is_admin, role)
            VALUES (?, ?, ?, ?)
        ''', (req.email, senha_hash, is_admin, req.role))
        conn.commit()
        user_id = cur.lastrowid
    except Exception as e:
        conn.close()
        raise HTTPException(status_code=400, detail="Erro local: E-mail já está em uso.")

    conn.close()

    _audit(admin, "CREATE_USER", "usuarios_locais", str(user_id), f"email={req.email}, role={req.role}")

    return {"id": user_id, "email": req.email, "role": req.role, "msg": "Usuário criado com sucesso!"}


@router.delete("/users/{user_id}")
def delete_user(user_id: int, request: Request):
    """Remove um usuário."""
    admin = _require_admin(request)
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT email FROM usuarios_locais WHERE id = ?", (user_id,))
    row = cur.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Usuário não encontrado.")
    email = row[0]

    # Não permitir auto-exclusão
    if email == admin.get("email"):
        conn.close()
        raise HTTPException(status_code=400, detail="Não é possível excluir a si mesmo.")

    supabase = get_supabase()
    if supabase:
        try:
            supabase.table("usuarios_nuvem").delete().eq("email", email).execute()
        except Exception as e:
            registrar_falha("admin.delete_user", e)

    cur.execute("DELETE FROM usuarios_locais WHERE id = ?", (user_id,))
    conn.commit()
    conn.close()

    _audit(admin, "DELETE_USER", "usuarios_locais", str(user_id), f"email={email}")

    return {"msg": "Usuário removido com sucesso."}


@router.put("/users/{user_id}/role")
def update_role(user_id: int, req: UserUpdate, request: Request):
    """Atualiza a role de um usuário."""
    admin = _require_admin(request)

    if req.role not in VALID_ROLES:
        raise HTTPException(status_code=400, detail=f"Role inválida. Válidas: {', '.join(VALID_ROLES)}")

    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT email FROM usuarios_locais WHERE id = ?", (user_id,))
    row = cur.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Usuário não encontrado.")
    email = row[0]

    is_admin = 1 if req.role == "admin" else 0

    supabase = get_supabase()
    if supabase:
        try:
            supabase.table("usuarios_nuvem").update({
                "is_admin": bool(is_admin),
                "role": req.role,
            }).eq("email", email).execute()
        except Exception as e:
            registrar_falha("admin.update_role", e)

    cur.execute(
        "UPDATE usuarios_locais SET is_admin = ?, role = ?, updated_at = datetime('now') WHERE id = ?",
        (is_admin, req.role, user_id)
    )
    conn.commit()
    conn.close()

    _audit(admin, "UPDATE_ROLE", "usuarios_locais", str(user_id), f"email={email}, role={req.role}")

    return {"msg": f"Role atualizada para '{req.role}' com sucesso."}


# Manter compatibilidade com endpoint antigo
@router.put("/users/{user_id}/admin")
def toggle_admin(user_id: int, request: Request):
    """Ativa ou desativa os privilégios de admin (compatibilidade)."""
    from pydantic import BaseModel
    class OldUserUpdate(BaseModel):
        is_admin: bool
    # Redireciona para o novo endpoint
    import json
    body = {}
    try:
        # Tenta ler o body
        conn = get_row_connection()
        cur = conn.cursor()
        cur.execute("SELECT role FROM usuarios_locais WHERE id = ?", (user_id,))
        row = cur.fetchone()
        conn.close()
    except Exception:
        pass
    # Fallback simples
    return update_role(user_id, UserUpdate(role="admin"), request)


@router.put("/users/{user_id}/password")
def update_password(user_id: int, req: PasswordUpdate, request: Request):
    """Redefine a senha de um usuário."""
    admin = _require_admin(request)

    if len(req.password) < 6:
        raise HTTPException(status_code=400, detail="A senha deve ter pelo menos 6 caracteres.")

    senha_hash = hash_password(req.password)

    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT email FROM usuarios_locais WHERE id = ?", (user_id,))
    row = cur.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Usuário não encontrado.")
    email = row[0]

    supabase = get_supabase()
    if supabase:
        try:
            supabase.table("usuarios_nuvem").update({"senha_hash": senha_hash}).eq("email", email).execute()
        except Exception as e:
            registrar_falha("admin.reset_senha", e)

    cur.execute(
        "UPDATE usuarios_locais SET senha_hash = ?, updated_at = datetime('now') WHERE id = ?",
        (senha_hash, user_id)
    )
    conn.commit()
    conn.close()

    _audit(admin, "RESET_PASSWORD", "usuarios_locais", str(user_id), f"email={email}")

    return {"msg": "Senha redefinida com sucesso."}


@router.get("/audit-log")
def get_audit_log(request: Request, limit: int = 100):
    """Retorna o log de auditoria."""
    _require_admin(request)

    conn = get_row_connection()
    cur = conn.cursor()
    cur.execute(
        "SELECT * FROM audit_log ORDER BY created_at DESC LIMIT ?",
        (limit,)
    )
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return {"logs": rows}


@router.post("/add-row")
def add_master_row(req: MasterRowCreate, request: Request):
    """(Admin) Adiciona uma linha na tabela master local e na nuvem (Supabase)."""
    admin = _require_admin(request)
    try:
        lv = normalizar_lv(req.lv)
        arred = normalizar_arred(req.arred)
        fator_i, formula_i = normalizar_fator(req.fator_i, "FATOR I")          # TASK-109
        fator_r, formula_r = normalizar_fator(req.fator_r, "FATOR R")
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    componente_final = req.componente.strip()
    if "(" in req.ativo or "=" in req.ativo:           # TASK-079: só a sintaxe (a consistência com o resto da base é conferida nas importações)
        linha_nova, _ = preencher_componentes([{"ativo": req.ativo, "componente": req.componente, "codigo": req.codigo, "projeto": req.projeto, "lv": lv, "formula_i": formula_i, "formula_r": formula_r}])
        componente_final = linha_nova[0]["componente"].strip()          # TASK-080: início de grupo sem COMPONENTE ganha o nome automático
        val_ativo = validar_base(linha_nova)
        if val_ativo["erros"]:
            raise HTTPException(status_code=400, detail=resumo_erros(val_ativo["erros"]))

    conn = get_connection()
    cur = conn.cursor()
    cur.execute('''
        INSERT INTO tabela_orcamento_master 
        (ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r, filtro, origem, lv, arred, formula_i, formula_r)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (
        req.ativo.strip(),
        req.desc_ativo.strip(),
        componente_final,
        req.projeto.strip(),
        req.mdo.strip(),
        req.codigo.strip(),
        req.desc_codigo.strip(),
        fator_i,
        fator_r,
        req.filtro.strip(),
        req.origem.strip() if hasattr(req, 'origem') and req.origem else "",
        lv,
        arred,
        formula_i,
        formula_r
    ))
    conn.commit()
    row_id = cur.lastrowid
    conn.close()
    espelhar_master_no_pessoal(admin.get("user_id"), req.projeto.strip())          # TASK-142: a nova linha já vale na cópia pessoal do admin

    supabase = get_supabase()
    if supabase:
        try:
            supabase.table("tabela_orcamento_master").insert({
                "ativo": req.ativo.strip(),
                "desc_ativo": req.desc_ativo.strip(),
                "componente": componente_final,
                "projeto": req.projeto.strip(),
                "mdo": req.mdo.strip(),
                "codigo": req.codigo.strip(),
                "desc_codigo": req.desc_codigo.strip(),
                "fator_i": fator_i,
                "fator_r": fator_r,
                "filtro": req.filtro.strip(),
                "origem": req.origem.strip() if hasattr(req, 'origem') and req.origem else "",
                "lv": lv,
                "arred": arred,
                "formula_i": formula_i,
                "formula_r": formula_r
            }).execute()
        except Exception as e:
            logger.warning(f"Erro ao salvar linha master no Supabase: {e}")

    _audit(admin, "ADD_MASTER_ROW", "tabela_orcamento_master", str(row_id), f"codigo={req.codigo}, ativo={req.ativo}")
    return {"status": "ok", "msg": "Linha Master salva com sucesso na nuvem!"}


@router.post("/upload-master")
async def upload_master_csv(request: Request, file: UploadFile = File(...), projeto: Optional[str] = Form(None)):
    """(Admin) Upload de arquivo CSV para atualizar a Tabela Master no SQLite e no Supabase.

    TASK-052: sem `projeto`, comportamento histórico — substitui a tabela inteira (modo "todos os
    projetos", ação deliberada e separada na tela). Com `projeto`, escopa tudo ao projeto
    selecionado: só as linhas desse projeto são apagadas antes de inserir (local e Supabase); toda
    linha do CSV deve pertencer a esse projeto (vazia é aceita e preenchida automaticamente; outro
    projeto nomeado é rejeitado, nada é gravado).
    """
    admin = _require_admin(request)
    try:
        contents = await file.read()
        try:
            text = contents.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = contents.decode("cp1252", errors="replace")          # TASK-137: CSV em ANSI (Windows-1252) do Excel
        reader = csv.DictReader(io.StringIO(text), delimiter=";")
        if not reader.fieldnames or len(reader.fieldnames) < 2:
            reader = csv.DictReader(io.StringIO(text), delimiter=",")

        rows_to_insert = []
        for n, row in enumerate(reader, start=2):
            row_upper = {k.strip().upper(): v for k, v in row.items() if k}
            ativo = row_upper.get("ATIVO", "").strip()
            codigo = row_upper.get("CODIGO", "").strip()
            if not ativo and not codigo:
                continue

            try:
                fator_i, formula_i = normalizar_fator(row_upper.get("FATOR I"), "FATOR I")          # TASK-109: número ou fórmula
                fator_r, formula_r = normalizar_fator(row_upper.get("FATOR R"), "FATOR R")
            except ValueError as e:
                raise HTTPException(status_code=400, detail=f"Linha {n} do arquivo: {e} Nada foi alterado.")

            try:
                lv = normalizar_lv(row_upper.get("LV"))
            except ValueError as e:
                raise HTTPException(status_code=400, detail=f"Linha {n} do arquivo: {e} Nada foi alterado.")

            try:
                arred = normalizar_arred(row_upper.get("ARRED"))      # TASK-107: coluna opcional; vazia = NORMAL
            except ValueError as e:
                raise HTTPException(status_code=400, detail=f"Linha {n} do arquivo: {e} Nada foi alterado.")

            rows_to_insert.append({
                "ativo": ativo,
                "desc_ativo": row_upper.get("DESC ATIVO", "").strip(),
                "componente": row_upper.get("COMPONENTE", "").strip(),
                "projeto": row_upper.get("PROJETO", "").strip(),
                "mdo": row_upper.get("MDO", "").strip(),
                "codigo": codigo,
                "desc_codigo": row_upper.get("DESC CODIGO", "").strip(),
                "fator_i": fator_i,
                "fator_r": fator_r,
                "filtro": row_upper.get("FILTRO", "").strip(),
                "origem": row_upper.get("ORIGEM", "").strip(),
                "lv": lv,
                "arred": arred,
                "formula_i": formula_i,
                "formula_r": formula_r
            })

        if projeto:
            try:
                rows_to_insert = validar_linhas_do_projeto(rows_to_insert, projeto)
            except ValueError as e:
                raise HTTPException(status_code=400, detail=str(e))

        rows_to_insert, n_comp = preencher_componentes(rows_to_insert)     # TASK-080: COMPONENTE em branco dos grupos
        val_param = validar_base(rows_to_insert)          # TASK-079: ativos com parâmetros
        if val_param["erros"]:
            raise HTTPException(status_code=400, detail=resumo_erros(val_param["erros"]) + " Nada foi alterado.")

        conn = get_connection()
        cur = conn.cursor()
        if projeto:
            cur.execute("DELETE FROM tabela_orcamento_master WHERE UPPER(TRIM(projeto)) = ?",
                        (normalizar_projeto(projeto),))
        else:
            cur.execute("DELETE FROM tabela_orcamento_master")

        for item_dict in rows_to_insert:
            cur.execute('''
                INSERT INTO tabela_orcamento_master
                (ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r, filtro, origem, lv, arred, formula_i, formula_r)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                item_dict["ativo"], item_dict["desc_ativo"], item_dict["componente"],
                item_dict["projeto"], item_dict["mdo"], item_dict["codigo"],
                item_dict["desc_codigo"], item_dict["fator_i"], item_dict["fator_r"], item_dict["filtro"], item_dict["origem"], item_dict["lv"], item_dict["arred"], item_dict["formula_i"], item_dict["formula_r"]
            ))

        conn.commit()
        conn.close()
        espelhar_master_no_pessoal(admin.get("user_id"), projeto if projeto else None)          # TASK-142: o que acabou de importar já vale na cópia pessoal

        supabase = get_supabase()
        if supabase and rows_to_insert:
            try:
                if projeto:
                    supabase.table("tabela_orcamento_master").delete().ilike(
                        "projeto", normalizar_projeto(projeto)).execute()
                else:
                    supabase.table("tabela_orcamento_master").delete().neq("id", 0).execute()
                for i in range(0, len(rows_to_insert), 500):
                    supabase.table("tabela_orcamento_master").insert(rows_to_insert[i:i+500]).execute()
                logger.info(f"Master sincronizado com Supabase: {len(rows_to_insert)} linhas"
                            + (f" (projeto={projeto})" if projeto else " (todos os projetos)"))
            except Exception as e:
                logger.warning(f"Erro ao enviar Master para Supabase: {e}")
                raise HTTPException(status_code=500, detail=f"Tabela local atualizada, mas falhou ao sincronizar com a nuvem (Supabase): {e}")

        _audit(admin, "UPLOAD_MASTER_CSV", "tabela_orcamento_master", None,
               f"total_rows={len(rows_to_insert)}, projeto={projeto or 'TODOS'}")
        resposta = {"status": "ok", "msg": f"Tabela Master atualizada com {len(rows_to_insert)} linhas."}
        if n_comp:
            resposta["componentes_gerados"] = n_comp
        if val_param["avisos"]:
            resposta["avisos"], det = agrupar_avisos(val_param["avisos"])          # TASK-172: ativo com muitos avisos de sobreposição vira um resumo
            if det:
                resposta["avisos_detalhe"] = det
        return resposta

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Erro ao processar CSV Master: {e}")

@router.post("/sync-master-all")
def sync_master_all(req: SalvarOrcamentoRequest, request: Request):
    """(Admin) Sobrescreve a tabela master da nuvem e local com os dados fornecidos.

    TASK-052: sem `req.projeto`, comportamento histórico — substitui a tabela inteira (modo "todos
    os projetos", ação deliberada e separada na tela). Com `req.projeto`, escopa tudo ao projeto
    selecionado, no mesmo padrão de `upload-master`.
    """
    admin = _require_admin(request)

    dados = req.dados
    if req.projeto:
        try:
            dados = validar_linhas_do_projeto(dados, req.projeto)
        except ValueError as e:
            raise HTTPException(status_code=400, detail=str(e))

    # TASK-078: LV inválido recusa tudo antes de tocar na base
    for i, row in enumerate(dados, start=1):
        try:
            row["lv"] = normalizar_lv(row.get("lv"))
            row["arred"] = normalizar_arred(row.get("arred"))        # TASK-107
            row["fator_i"], row["formula_i"] = normalizar_fator(row.get("fator_i"), "FATOR I")      # TASK-109: número ou fórmula
            row["fator_r"], row["formula_r"] = normalizar_fator(row.get("fator_r"), "FATOR R")
        except ValueError as e:
            raise HTTPException(status_code=400, detail=f"Linha {i}: {e}")
    dados, n_comp = preencher_componentes(dados)       # TASK-080: COMPONENTE em branco dos grupos
    val_param = validar_base(dados)                   # TASK-079: ativos com parâmetros
    if val_param["erros"]:
        raise HTTPException(status_code=400, detail=resumo_erros(val_param["erros"]))

    conn = get_connection()
    cur = conn.cursor()

    rows_to_insert = []

    cur.execute("BEGIN TRANSACTION")
    if req.projeto:
        cur.execute("DELETE FROM tabela_orcamento_master WHERE UPPER(TRIM(projeto)) = ?",
                    (normalizar_projeto(req.projeto),))
    else:
        cur.execute("DELETE FROM tabela_orcamento_master")

    for row in dados:
        ativo = row.get("ativo", "").strip()
        codigo = row.get("codigo", "").strip()
        if not ativo and not codigo:
            continue

        fator_i, fator_r = row["fator_i"], row["fator_r"]                 # já normalizados acima (TASK-109)

        item_dict = {
            "ativo": ativo,
            "desc_ativo": row.get("desc_ativo", "").strip(),
            "componente": row.get("componente", "").strip(),
            "projeto": row.get("projeto", "").strip(),
            "mdo": row.get("mdo", "").strip(),
            "codigo": codigo,
            "desc_codigo": row.get("desc_codigo", "").strip(),
            "fator_i": fator_i,
            "fator_r": fator_r,
            "filtro": row.get("filtro", "").strip(),
            "origem": row.get("origem", "").strip(),
            "lv": row["lv"],
            "arred": row["arred"],
            "formula_i": row["formula_i"],
            "formula_r": row["formula_r"]
        }
        rows_to_insert.append(item_dict)

        cur.execute('''
            INSERT INTO tabela_orcamento_master
            (ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r, filtro, origem, lv, arred, formula_i, formula_r)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            item_dict["ativo"], item_dict["desc_ativo"], item_dict["componente"],
            item_dict["projeto"], item_dict["mdo"], item_dict["codigo"],
            item_dict["desc_codigo"], item_dict["fator_i"], item_dict["fator_r"], item_dict["filtro"], item_dict["origem"], item_dict["lv"], item_dict["arred"], item_dict["formula_i"], item_dict["formula_r"]
        ))

    cur.execute("COMMIT")
    conn.close()
    espelhar_master_no_pessoal(admin.get("user_id"), req.projeto if req.projeto else None)          # TASK-142: banco local sincronizado na hora (cópia pessoal = master)

    supabase = get_supabase()
    if supabase and rows_to_insert:
        try:
            if req.projeto:
                supabase.table("tabela_orcamento_master").delete().ilike(
                    "projeto", normalizar_projeto(req.projeto)).execute()
            else:
                supabase.table("tabela_orcamento_master").delete().neq("id", 0).execute()
            for i in range(0, len(rows_to_insert), 500):
                supabase.table("tabela_orcamento_master").insert(rows_to_insert[i:i+500]).execute()
        except Exception as e:
            logger.warning(f"Erro ao enviar Master all para Supabase: {e}")
            raise HTTPException(status_code=500, detail=f"Erro ao sincronizar com Supabase: {e}")

    _audit(admin, "SYNC_MASTER_ALL", "tabela_orcamento_master", None,
           f"total_rows={len(rows_to_insert)}, projeto={req.projeto or 'TODOS'}")
    resposta = {"status": "ok", "msg": f"Tabela Master na nuvem atualizada com {len(rows_to_insert)} linhas."}
    if n_comp:
        resposta["componentes_gerados"] = n_comp
    if val_param["avisos"]:
        resposta["avisos"], det = agrupar_avisos(val_param["avisos"])              # TASK-172
        if det:
            resposta["avisos_detalhe"] = det
    return resposta


@router.post("/migrar-projetos-compartilhados")
def migrar_projetos_compartilhados_endpoint(request: Request):
    """(Admin) TASK-052: divide toda linha de `tabela_orcamento_master` cujo `projeto` combina mais
    de um nome separado por "/" (ex. "PARAIBA/PARAIBANOVO") em uma linha exclusiva por projeto —
    pré-requisito pra tela por projeto poder escopar o DELETE por igualdade exata sem nunca atingir
    uma linha compartilhada. Ação explícita, não automática; idempotente (rodar de novo sem
    nenhuma linha com "/" não faz nada)."""
    admin = _require_admin(request)
    try:
        resultado = migrar_projetos_compartilhados()
    except RuntimeError as e:
        raise HTTPException(status_code=500, detail=str(e))
    _audit(admin, "MIGRAR_PROJETOS_COMPARTILHADOS", "tabela_orcamento_master", None, str(resultado))
    return {"status": "ok", **resultado}


# ───────────────────────── TASK-148: publicar / desfazer UM ativo ─────────────────────────
def _erro_pub(e: "pub.ErroPublicacao"):
    detalhe = {"detail": e.mensagem, **e.extra}
    return JSONResponse(status_code=e.status, content=detalhe)


@router.get("/ativo/versao")
def ativo_versao(request: Request, projeto: str, nome: str, local: bool = False):
    """(Admin) Linhas atuais do ativo no projeto + assinatura (para detectar edição simultânea) + se há um passo anterior para desfazer."""
    _require_admin(request)
    return pub.versao(projeto, nome, None if local else get_supabase())


@router.post("/ativo/previa")
async def ativo_previa(request: Request):
    """(Admin) Prévia da publicação, SEM gravar: validação, diff (novas/alteradas/removidas), quem chama o ativo. Corpo: {projeto, nome, linhas}."""
    _require_admin(request)
    corpo = await request.json()
    try:
        return pub.previa(corpo.get("projeto", ""), corpo.get("nome", ""), corpo.get("linhas") or [], renomear_de=corpo.get("renomear_de"))
    except pub.ErroPublicacao as e:
        return _erro_pub(e)


@router.post("/ativo/publicar")
async def ativo_publicar(request: Request):
    """(Admin) Troca só as linhas do ativo (local + nuvem). Corpo: {projeto, nome, linhas, esperada?, forcar?}. 409 se outro admin alterou o ativo desde a abertura."""
    admin = _require_admin(request)
    corpo = await request.json()
    try:
        r = pub.publicar(admin, corpo.get("projeto", ""), corpo.get("nome", ""), corpo.get("linhas") or [], corpo.get("esperada"), bool(corpo.get("forcar")), renomear_de=corpo.get("renomear_de"))
    except pub.ErroPublicacao as e:
        return _erro_pub(e)
    _audit(admin, "PUBLICAR_ATIVO", "tabela_orcamento_master", f"{(corpo.get('projeto') or '').strip().upper()}|{(corpo.get('nome') or '').strip().upper()}",
           f"linhas={r['linhas']}, removidas={r['removidas']}, nuvem={r['nuvem']}" + (f", renomeado_de={r['renomeado_de']}" if r.get("renomeado_de") else ""))
    return r


@router.post("/ativo/desfazer")
async def ativo_desfazer(request: Request):
    """(Admin) Volta o ativo ao que havia antes da última publicação (um passo; de novo, refaz). Corpo: {projeto, nome}."""
    admin = _require_admin(request)
    corpo = await request.json()
    try:
        r = pub.desfazer(admin, corpo.get("projeto", ""), corpo.get("nome", ""))
    except pub.ErroPublicacao as e:
        return _erro_pub(e)
    _audit(admin, "DESFAZER_ATIVO", "tabela_orcamento_master", f"{(corpo.get('projeto') or '').strip().upper()}|{(corpo.get('nome') or '').strip().upper()}",
           f"linhas={r['linhas']}, removidas={r['removidas']}, nuvem={r['nuvem']}")
    return r
