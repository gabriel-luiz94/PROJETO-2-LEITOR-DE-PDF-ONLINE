"""
services/publicar_ativo.py — Publicar (e desfazer) UM ativo na master da Base de Orçamento, local + nuvem (TASK-148).

Em vez de reenviar a tabela inteira, só as linhas do ativo (no projeto) são trocadas. Antes de gravar: a validação é a da importação da base (`rascunho_ativo.avaliar`), e
uma ASSINATURA do que o usuário viu detecta edição simultânea por outro admin. A nuvem é gravada PRIMEIRO (insere as novas, depois apaga as antigas; se algo falhar nada
fica pela metade e o local não muda); depois o banco local e a cópia pessoal do admin. Guarda UM passo anterior por (projeto, ativo): o que havia antes da última publicação
(vazio = o ativo não existia), usado por `desfazer` (que troca o atual pelo anterior, então um segundo "desfazer" refaz).
"""
import hashlib
import json

from config import logger
from database import get_connection, get_row_connection
from services.ativo_parametros import analisar_celula_base, nome_base
from services.rascunho_ativo import avaliar
from services.supabase_client import get_supabase
from services.sync_service import espelhar_master_no_pessoal

CAMPOS = ("ativo", "desc_ativo", "componente", "projeto", "mdo", "codigo", "desc_codigo", "fator_i", "fator_r", "filtro", "origem", "lv", "arred", "formula_i", "formula_r")
TABELA = "tabela_orcamento_master"


class ErroPublicacao(Exception):
    def __init__(self, mensagem, status=400, extra=None):
        super().__init__(mensagem)
        self.mensagem, self.status, self.extra = mensagem, status, extra or {}


def _u(v) -> str:
    return str(v if v is not None else "").strip().upper()


def _escopo(r) -> str:
    return _u(r.get("projeto"))


def ids_do_ativo(linhas, nome, projeto):
    """`linhas` na ordem da tabela (dicts com 'id'): os ids das linhas do ativo `nome` no projeto (linha com ATIVO em branco herda o ativo de cima)."""
    alvo, proj, atual, ids = _u(nome), _u(projeto), None, []
    for r in linhas:
        cel = str(r.get("ativo") or "").strip()
        if cel:
            atual = nome_base(cel)
        if atual == alvo and _escopo(r) == proj:
            ids.append(r["id"])
    return ids


def _canon(r) -> tuple:
    def n(v):
        try:
            return f"{float(v or 0):.6g}"
        except (TypeError, ValueError):
            return "0"
    return (str(r.get("ativo") or "").strip(), str(r.get("desc_ativo") or "").strip(), str(r.get("componente") or "").strip(), _u(r.get("projeto")), str(r.get("mdo") or "").strip(),
            str(r.get("codigo") or "").strip(), str(r.get("desc_codigo") or "").strip(), n(r.get("fator_i")), n(r.get("fator_r")), str(r.get("filtro") or "").strip(),
            (str(r.get("lv") or "A").strip() or "A"), (str(r.get("arred") or "NORMAL").strip() or "NORMAL"), str(r.get("formula_i") or "").strip(), str(r.get("formula_r") or "").strip())


def assinatura(linhas) -> str:
    """Impressão digital estável das linhas do ativo (sem ids): muda se qualquer campo mudar."""
    return hashlib.sha1(json.dumps([_canon(r) for r in linhas], ensure_ascii=False).encode("utf-8")).hexdigest()[:16]


def _so_campos(r) -> dict:
    return {c: r.get(c, "" if c not in ("fator_i", "fator_r") else 0) for c in CAMPOS}


# ───────────────────────── leitura ─────────────────────────
def _locais():
    conn = get_row_connection()
    try:
        return [dict(x) for x in conn.execute(f"SELECT * FROM {TABELA} ORDER BY id").fetchall()]
    finally:
        conn.close()


def _da_nuvem(sb, projeto, colunas="*"):
    linhas, ini = [], 0
    while True:
        res = sb.table(TABELA).select(colunas).ilike("projeto", _u(projeto)).order("id").range(ini, ini + 999).execute()
        lote = res.data or []
        linhas.extend(lote)
        if len(lote) < 1000:
            break
        ini += 1000
    return [r for r in linhas if _escopo(r) == _u(projeto)]


def _linhas_dos_ativos(projeto, nomes, sb=None, base=None):
    """Consulta uma vez o índice do projeto e carrega só os campos completos dos ativos pedidos."""
    nomes = list(nomes)
    if sb:
        indice = _da_nuvem(sb, projeto, "id,ativo,projeto")
    else:
        indice = [r for r in (_locais() if base is None else base) if _escopo(r) == _u(projeto)]
    ids = {nome: ids_do_ativo(indice, nome, projeto) for nome in nomes}
    if sb:
        buscar = list(dict.fromkeys(i for lista in ids.values() for i in lista))
        completas = {}
        for pos in range(0, len(buscar), 150):
            lote = sb.table(TABELA).select("*").in_("id", buscar[pos:pos + 150]).execute().data or []
            completas.update((r["id"], r) for r in lote)
    else:
        completas = {r["id"]: r for r in indice}
    return {nome: [completas[i] for i in lista if i in completas] for nome, lista in ids.items()}


def linhas_do_ativo(projeto, nome, sb=None):
    """Linhas do ativo no projeto, na nuvem se solicitada ou no banco local."""
    return _linhas_dos_ativos(projeto, [nome], sb)[nome]


def _anterior(projeto, nome):
    """(linhas, usuario, criado_em, limpar) do passo anterior. `limpar` = nomes de OUTROS ativos que o desfazer também apaga (renomeação); a coluna guarda uma lista
    (publicação comum) ou {"linhas": [...], "limpar": [...]} (renomeação)."""
    conn = get_row_connection()
    try:
        r = conn.execute("SELECT linhas_json, usuario, criado_em FROM ativo_versoes WHERE projeto = ? AND ativo = ?", (_u(projeto), _u(nome))).fetchone()
        if not r:
            return None
        j = json.loads(r["linhas_json"])
        linhas, limpar = (j.get("linhas") or [], j.get("limpar") or []) if isinstance(j, dict) else (j, [])
        return (linhas, r["usuario"], r["criado_em"], limpar)
    finally:
        conn.close()


def _ultimo_editor(projeto, nome):
    conn = get_row_connection()
    try:
        r = conn.execute("SELECT email, created_at FROM audit_log WHERE record_id = ? AND action IN ('PUBLICAR_ATIVO', 'DESFAZER_ATIVO') ORDER BY id DESC LIMIT 1", (f"{_u(projeto)}|{_u(nome)}",)).fetchone()
        return (r["email"], r["created_at"]) if r else (None, None)
    finally:
        conn.close()


def versao(projeto, nome, sb=None) -> dict:
    atuais = linhas_do_ativo(projeto, nome, sb)
    ant = _anterior(projeto, nome)
    return {"assinatura": assinatura(atuais), "linhas": [_so_campos(r) for r in atuais], "tem_anterior": ant is not None, "anterior_em": ant[2] if ant else None, "anterior_por": ant[1] if ant else None}


# ───────────────────────── prévia ─────────────────────────
def diff(antigas, novas) -> dict:
    """Linhas novas / alteradas / removidas de um ativo. Chave: (ATIVO, código, MDO), com ocorrências repetidas casadas na ordem."""
    chave = lambda r: (str(r.get("ativo") or "").strip(), str(r.get("codigo") or "").strip(), _u(r.get("mdo")) if str(r.get("codigo") or "").strip() else "")   # linha sem código (declaração/chamada): o MDO não identifica
    fila = {}
    for r in antigas:
        fila.setdefault(chave(r), []).append(r)
    campos = ("desc_ativo", "componente", "mdo", "desc_codigo", "fator_i", "fator_r", "formula_i", "formula_r", "filtro", "lv", "arred")
    novas_l, alteradas, iguais = [], [], 0
    for r in novas:
        velha = (fila.get(chave(r)) or [None]).pop(0) if fila.get(chave(r)) else None
        if velha is None:
            novas_l.append(_so_campos(r))
            continue
        ca, cb = _canon(velha), _canon(r)
        if ca == cb:
            iguais += 1
        else:
            mudou = [c for c in campos if _campo(velha, c) != _campo(r, c)]
            alteradas.append({"antes": _so_campos(velha), "depois": _so_campos(r), "campos": mudou})
    removidas = [_so_campos(r) for lista in fila.values() for r in lista]
    return {"novas": novas_l, "alteradas": alteradas, "removidas": removidas, "iguais": iguais}


def _campo(r, c):
    v = r.get(c)
    if c in ("fator_i", "fator_r"):
        try:
            return f"{float(v or 0):.6g}"
        except (TypeError, ValueError):
            return "0"
    return str(v if v is not None else "").strip()


def chamadores(base, nome) -> list:
    """Ativos que chamam `nome` (composto `:=` ou grupo que chama): [{ativo, qtd}]."""
    alvo, saida = _u(nome), {}
    for r in base:
        cel = str(r.get("ativo") or "").strip()
        if ":=" not in cel:
            continue
        a = analisar_celula_base(cel)
        for it in (a.get("itens") or []):
            if nome_base(it["ativo"]) == alvo and _u(a.get("base")) != alvo:
                saida[a["base"]] = saida.get(a["base"], 0) + 1
    return [{"ativo": k, "referencias": v} for k, v in sorted(saida.items())]


def _renomeia(nome, renomear_de) -> bool:
    return bool(str(renomear_de or "").strip()) and _u(renomear_de) != _u(nome)


def previa(projeto, nome, linhas, sb=None, renomear_de=None) -> dict:
    """`renomear_de`: nome ANTIGO quando o ativo está sendo renomeado para `nome` (as linhas atuais comparadas são as do nome antigo)."""
    base = _locais()
    renomeando = _renomeia(nome, renomear_de)
    ava = avaliar(base, linhas, projeto, tirar=[renomear_de] if renomeando else None)
    alvo = renomear_de if renomeando else nome
    encontradas = _linhas_dos_ativos(projeto, [alvo, nome] if renomeando else [nome], sb, base)
    atuais = encontradas[alvo]
    novas = ava["linhas"] if not ava["erros"] else []
    d = diff(atuais, novas) if novas else {"novas": [], "alteradas": [], "removidas": [], "iguais": 0}
    ant = _anterior(projeto, nome)
    resposta = {**ava, "diff": d, "chamadores": chamadores(base, renomear_de if renomeando else nome), "total_base": len(base),
                "assinatura": assinatura(atuais), "existe": bool(encontradas[nome]), "tem_anterior": ant is not None}
    if renomeando:
        resposta["renomeacao"] = {"de": str(renomear_de).strip(), "para": nome, "existe_destino": resposta["existe"], "origem_existe": bool(atuais)}
    return resposta


# ───────────────────────── gravação ─────────────────────────
def _ids_de(linhas, nomes, projeto):
    """ids das linhas de um ou mais ativos (`nomes`: texto ou lista) no projeto, sem repetir."""
    lista = [nomes] if isinstance(nomes, str) else list(nomes)
    saida, vistos = [], set()
    for n in lista:
        for i in ids_do_ativo(linhas, n, projeto):
            if i not in vistos:
                vistos.add(i)
                saida.append(i)
    return saida


def _inserir_local(cur, linhas):
    for r in linhas:
        v = _so_campos(r)
        cur.execute(f"INSERT INTO {TABELA} ({', '.join(CAMPOS)}) VALUES ({', '.join('?' * len(CAMPOS))})", [v[c] for c in CAMPOS])


def _aplicar(projeto, nome, novas, sb, atuais):
    """`nome`: um ativo ou uma LISTA de ativos cujas linhas saem (renomeação/desfazer de renomeação). Troca as linhas do ativo no projeto: nuvem primeiro (sem deixar nada pela metade), depois o banco local."""
    novas = [dict(_so_campos(r), projeto=r.get("projeto") or projeto) for r in novas]
    nuvem = False
    if sb:
        try:
            ids_velhos = [r["id"] for r in atuais]
            novos_ids = []
            for i in range(0, len(novas), 500):
                res = sb.table(TABELA).insert(novas[i:i + 500]).execute()
                novos_ids.extend(x["id"] for x in (res.data or []) if x.get("id") is not None)
            try:
                for i in range(0, len(ids_velhos), 200):
                    sb.table(TABELA).delete().in_("id", ids_velhos[i:i + 200]).execute()
            except Exception:
                try:                                                   # desfaz as inserções: a nuvem volta ao que era
                    for i in range(0, len(novos_ids), 200):
                        sb.table(TABELA).delete().in_("id", novos_ids[i:i + 200]).execute()
                except Exception as e2:  # noqa: BLE001
                    logger.error(f"Não foi possível desfazer as inserções na nuvem: {e2}")
                raise
            nuvem = True
        except Exception as e:  # noqa: BLE001
            logger.warning(f"Publicar ativo: falha na nuvem: {e}")
            raise ErroPublicacao(f"Não foi possível gravar na nuvem ({e}). Nada foi alterado.", 502)
    conn = get_row_connection()
    try:
        cur = conn.cursor()
        cur.execute("BEGIN")
        locais = [dict(x) for x in conn.execute(f"SELECT id, ativo, projeto FROM {TABELA} ORDER BY id")]
        ids = _ids_de(locais, nome, projeto)
        for i in range(0, len(ids), 500):
            cur.execute(f"DELETE FROM {TABELA} WHERE id IN ({','.join('?' * len(ids[i:i + 500]))})", ids[i:i + 500])
        _inserir_local(cur, novas)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return nuvem


def _guardar_anterior(projeto, nome, linhas, usuario, limpar=None):
    conn = get_connection()
    try:
        corpo = [_so_campos(r) for r in linhas]
        if limpar:
            corpo = {"linhas": corpo, "limpar": sorted({str(x) for x in limpar})}
        conn.execute("INSERT OR REPLACE INTO ativo_versoes (projeto, ativo, linhas_json, usuario, criado_em) VALUES (?, ?, ?, ?, datetime('now'))",
                     (_u(projeto), _u(nome), json.dumps(corpo, ensure_ascii=False), usuario))
        conn.commit()
    finally:
        conn.close()


def publicar(admin: dict, projeto: str, nome: str, linhas: list, esperada=None, forcar=False, sb="auto", renomear_de=None) -> dict:
    """Publica as `linhas` como a definição do ativo `nome` no `projeto`. Levanta ErroPublicacao (400 validação / 409 conflito / 502 nuvem).
    `renomear_de`: o ativo `renomear_de` passa a se chamar `nome` (as linhas do nome antigo saem, as novas entram, num passo só; o desfazer volta ao nome antigo)."""
    sb = get_supabase() if sb == "auto" else sb
    projeto, nome = str(projeto or "").strip(), str(nome or "").strip()
    if not projeto or not nome:
        raise ErroPublicacao("Escolha um projeto e informe o nome do ativo.")
    renomeando = _renomeia(nome, renomear_de)
    antigo = str(renomear_de).strip() if renomeando else None
    base = _locais()
    encontradas = _linhas_dos_ativos(projeto, [antigo, nome] if renomeando else [nome], sb, base)
    atuais = encontradas[antigo or nome]
    if renomeando:
        if not atuais:
            raise ErroPublicacao(f'O ativo "{antigo}" não existe neste projeto: não há o que renomear.')
        if encontradas[nome]:
            raise ErroPublicacao(f'Já existe um ativo chamado "{nome}" neste projeto. Escolha outro nome (ou edite aquele).')
    if esperada is not None and esperada != assinatura(atuais) and not forcar:
        quem, quando = _ultimo_editor(projeto, antigo or nome)
        raise ErroPublicacao("Este ativo mudou desde que você o abriu" + (f" (alterado por {quem} em {quando})" if quem else "") + ".", 409,
                             {"conflito": True, "assinatura_atual": assinatura(atuais), "linhas_atuais": [_so_campos(r) for r in atuais]})
    ava = avaliar(base, linhas, projeto, tirar=[antigo] if renomeando else None)
    if ava["erros"]:
        raise ErroPublicacao("A publicação foi recusada: " + " | ".join(ava["erros"][:6]), 400, {"erros": ava["erros"]})
    if not ava["linhas"]:
        raise ErroPublicacao("Não há linhas para publicar.")
    if any(nome_base(l["ativo"]) != _u(nome) for l in ava["linhas"] if str(l.get("ativo") or "").strip()):
        raise ErroPublicacao("Todas as linhas precisam ser do ativo " + nome + ".")
    novas = ava["linhas"]
    nuvem = _aplicar(projeto, antigo or nome, novas, sb, atuais)
    _guardar_anterior(projeto, nome, atuais, admin.get("email"))
    espelhar_master_no_pessoal(admin.get("user_id"), projeto)
    resposta = {"status": "ok", "linhas": len(novas), "removidas": len(atuais), "nuvem": nuvem, "assinatura": assinatura(novas), "avisos": ava["avisos"]}
    if renomeando:
        resposta["renomeado_de"] = antigo
    return resposta


def desfazer(admin: dict, projeto: str, nome: str, sb="auto") -> dict:
    """Volta o ativo ao que havia antes da última publicação (e guarda o atual como o novo "anterior": desfazer de novo refaz).
    Depois de uma RENOMEAÇÃO, desfazer apaga o nome novo e restaura o antigo (e refazer faz o caminho inverso)."""
    sb = get_supabase() if sb == "auto" else sb
    ant = _anterior(projeto, nome)
    if ant is None:
        raise ErroPublicacao("Não há versão anterior guardada para este ativo.", 404)
    nomes_ant = {nome_base(l["ativo"]) for l in ant[0] if str(l.get("ativo") or "").strip()}
    apagar = [nome] + [n for n in ant[3] if _u(n) != _u(nome)]
    encontradas = _linhas_dos_ativos(projeto, apagar, sb)
    atuais = [r for grupo in encontradas.values() for r in grupo]
    nuvem = _aplicar(projeto, apagar, ant[0], sb, atuais)
    nomes_atuais = {nome_base(l["ativo"]) for l in atuais if str(l.get("ativo") or "").strip()}
    limpar = sorted((nomes_ant | nomes_atuais) - {_u(nome)})                  # o refazer precisa apagar o que este desfazer restaurou
    _guardar_anterior(projeto, nome, atuais, admin.get("email"), limpar=limpar)
    espelhar_master_no_pessoal(admin.get("user_id"), projeto)
    return {"status": "ok", "linhas": len(ant[0]), "removidas": len(atuais), "nuvem": nuvem, "assinatura": assinatura(_linhas_dos_ativos(projeto, [nome])[nome])}
