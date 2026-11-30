"""
routers/vinculacao_config.py — Tabela de Cabos, Tabela de Estruturas e scripts da vinculação cabo<->estrutura por projeto (TASK-084).

Nuvem primeiro, fallback local, erro de sincronização visível (mesmo padrão de routers/regras_vinculacao.py). Sem configuração salva:
 * Pernambuco ("081") nasce com o ponto de partida de data/vinculacao_pernambuco_seed.json;
 * os demais projetos MIGRAM as regras antigas (regras_vinculacao: tipo da estrutura, qtd_cabos, compatibilidade) para a Tabela de Estruturas.
A configuração só é gravada quando alguém salva — a migração é feita na leitura, sem efeito colateral.
"""
import json

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

from config import logger
from database import get_connection
from routers.regras_vinculacao import _get_regras as _get_regras_legadas
from services import vinculacao_regras as vr
from services.supabase_client import get_supabase

router = APIRouter(prefix="/api/vinculacao-config", tags=["vinculacao-config"])

class ConfigPayload(BaseModel):
    projeto_codigo: str
    config: dict


def _config_salva(projeto_codigo: str):
    supabase = get_supabase()
    if supabase:
        try:
            res = supabase.table("vinculacao_config").select("config_json").eq("projeto_codigo", projeto_codigo).execute()
            if res.data:
                cfg = json.loads(res.data[0]["config_json"])
                if isinstance(cfg, dict) and (cfg.get("cabos") or cfg.get("estruturas") or cfg.get("scripts") or cfg.get("dicionario_cabos") or cfg.get("postes") or cfg.get("exportacao") or cfg.get("nomes_relatorio")):
                    return cfg
        except Exception as e:
            logger.warning(f"Falha ao buscar vinculacao_config no Supabase: {e}")
    conn = get_connection()
    try:
        row = conn.execute("SELECT config_json FROM vinculacao_config WHERE projeto_codigo = ?", (projeto_codigo,)).fetchone()
    finally:
        conn.close()
    if row:
        try:
            cfg = json.loads(row[0])
            if isinstance(cfg, dict):
                return cfg
        except Exception:
            pass
    return None


def postes_do_projeto(nome_ou_codigo: str):
    """TASK-174: a convenção de postes (tabela `postes`) salva para o projeto — pelo código ("081") ou pelo nome ("PERNAMBUCO") —; None = a de Pernambuco."""
    return parte_do_projeto(nome_ou_codigo, "postes")


def perfil_do_projeto(nome_ou_codigo: str):
    """TASK-176: o perfil de exportação (`exportacao`) salvo para o projeto; None = o de Neoenergia."""
    return parte_do_projeto(nome_ou_codigo, "exportacao")


def nomes_relatorio_do_projeto(nome_ou_codigo: str) -> dict:
    """TASK-257: {ATIVO: NOME} do Relatório ODI salvo para o projeto (só os que têm NOME)."""
    lista = parte_do_projeto(nome_ou_codigo, "nomes_relatorio", list) or []
    return {r["ativo"]: r["nome"] for r in vr.normalizar_nomes_relatorio(lista) if r["nome"]}


def parte_do_projeto(nome_ou_codigo: str, parte: str, tipo=dict):
    chave = str(nome_ou_codigo or "").strip()
    if not chave:
        return None
    codigos = [chave]
    conn = get_connection()
    try:
        r = conn.execute("SELECT codigo FROM projetos WHERE upper(nome) = ?", (chave.upper(),)).fetchone()
        if r:
            codigos.append(r[0])
    except Exception:  # noqa: BLE001
        pass
    finally:
        conn.close()
    for c in codigos:
        cfg = _config_salva(c)
        if isinstance(cfg, dict) and isinstance(cfg.get(parte), tipo):
            return cfg[parte]
    return None


def obter_config(projeto_codigo: str) -> dict:
    """Configuração efetiva do projeto, normalizada (salva > ponto de partida de Pernambuco > migração das regras antigas)."""
    return obter_config_com_origem(projeto_codigo)[0]


def obter_config_com_origem(projeto_codigo: str):
    salva = _config_salva(projeto_codigo)
    if salva is not None:
        return vr.normalizar_config(salva), "salva"
    from services import pacote_projeto as pp                                     # TASK-177: o ponto de partida vem do pacote do projeto, não de um `if`
    try:
        inicial = pp.config_inicial(projeto_codigo)
        if inicial is not None:
            return vr.normalizar_config(inicial), (pp.pacote_inicial_de(projeto_codigo) or {}).get("origem") or "pacote"
    except Exception as e:  # noqa: BLE001
        logger.warning(f"Pacote de partida da vinculação ilegível: {e}")
    legado = _get_regras_legadas(projeto_codigo)
    if legado:
        return vr.config_de_legado(legado), "migrada"
    return vr.config_vazia(), "vazia"


def salvar_config(projeto_codigo: str, cfg: dict) -> dict:
    erros = vr.validar_config(cfg)
    if erros:
        raise HTTPException(status_code=400, detail={"erros": erros})
    valor = json.dumps(vr.normalizar_config(cfg), ensure_ascii=False)
    conn = get_connection()
    try:
        conn.execute("INSERT OR REPLACE INTO vinculacao_config (projeto_codigo, config_json) VALUES (?, ?)", (projeto_codigo, valor))
        conn.commit()
    finally:
        conn.close()
    supabase = get_supabase()
    if supabase:
        try:
            supabase.table("vinculacao_config").upsert({"projeto_codigo": projeto_codigo, "config_json": valor}).execute()
        except Exception as e:
            logger.warning(f"Erro ao salvar vinculacao_config no Supabase: {e}")
            raise HTTPException(status_code=500, detail=f"Configuração salva localmente, mas falhou ao sincronizar com a nuvem (Supabase): {e}")
    return {"status": "success"}


@router.get("")
def get_vinculacao_config(projeto_codigo: str = "DEFAULT"):
    cfg, origem = obter_config_com_origem(projeto_codigo)
    return {"config": cfg, "origem": origem}


@router.post("")
def post_vinculacao_config(payload: ConfigPayload):
    return salvar_config(payload.projeto_codigo, payload.config)


class NomesPayload(BaseModel):
    projeto_codigo: str
    nomes: list


@router.get("/nomes-relatorio")
def get_nomes_relatorio(projeto_codigo: str = "DEFAULT"):
    """TASK-257: a tabela ATIVO → NOME do Relatório ODI do projeto (Painel Admin)."""
    return {"nomes": obter_config(projeto_codigo).get("nomes_relatorio") or []}


@router.post("/nomes-relatorio")
def post_nomes_relatorio(payload: NomesPayload):
    """TASK-257: grava só a tabela de nomes; o resto da configuração do projeto fica como está (a efetiva, se ainda não havia uma salva)."""
    cfg = obter_config(payload.projeto_codigo)
    cfg["nomes_relatorio"] = vr.normalizar_nomes_relatorio(payload.nomes)
    salvar_config(payload.projeto_codigo, cfg)
    return {"status": "success", "nomes": cfg["nomes_relatorio"]}
