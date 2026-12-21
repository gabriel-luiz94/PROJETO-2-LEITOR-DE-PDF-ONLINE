"""
routers/orcamento.py — Rotas para gerenciamento e cálculo do orçamento.
"""
import io
import csv
import re
from urllib.parse import quote
from uuid import uuid4
import sqlite3
from fastapi import APIRouter, UploadFile, File, Request
from fastapi.responses import JSONResponse, Response, StreamingResponse
from database import get_connection, get_row_connection
from models import SalvarOrcamentoRequest, OrcamentoRequest, DetalhesRequest
from services.orcamento_calc import processar_calculo
from services.orcamento_detalhes import detalhes_por_codigo
from services.orcamento_lv import normalizar_lv
from services.orcamento_arred import normalizar_arred
from services.fator_formula import normalizar_fator
from services.ativo_parametros import preencher_componentes, validar_base, resumo_erros
from services.exportar_xlsx import ErroExportacao, gerar_xlsx
from services.exportar_relatorio_xlsx import gerar_relatorio_xlsx
from services.exportar_sap_pdf import ErroPdf, gerar_pdf, gerar_pdf_unico
from services.rascunho_ativo import avaliar as avaliar_rascunho
from services.sync_service import (
    get_merged_orcamento, sync_tabela_master, sync_tabela_master_se_preciso, filtrar_linhas_por_categoria,
    validar_linhas_do_projeto,
)
from middleware.auth_middleware import get_current_user_from_state

router = APIRouter(prefix="/api/orcamento", tags=["orcamento"])


from fastapi import APIRouter, UploadFile, File, Request, HTTPException

@router.post("/upload")
async def upload_orcamento(request: Request, file: UploadFile = File(...)):
    user = get_current_user_from_state(request)
    if user.get("role") != "admin":
        raise HTTPException(status_code=403, detail="Apenas administradores podem atualizar a base de orçamento.")
    try:
        contents = await file.read()
        # Decode and parse CSV
        try:
            text = contents.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = contents.decode("cp1252", errors="replace")          # TASK-137: CSV salvo como "CSV (separado por vírgulas)" do Excel vem em ANSI (Windows-1252), não UTF-8
        reader = csv.DictReader(io.StringIO(text), delimiter=";")

        # fallback to comma if no columns found
        if not reader.fieldnames or len(reader.fieldnames) < 2:
            reader = csv.DictReader(io.StringIO(text), delimiter=",")

        # Lê e valida TUDO antes de apagar a tabela atual (TASK-078: LV inválido recusa o arquivo sem tocar na base)
        linhas = []
        for n, row in enumerate(reader, start=2):
            # Map by ignoring case
            row_upper = {k.strip().upper(): v for k, v in row.items() if k}
            ativo = row_upper.get("ATIVO", "")
            codigo = row_upper.get("CODIGO", "")
            if not ativo and not codigo:
                continue

            try:
                fator_i, formula_i = normalizar_fator(row_upper.get("FATOR I"), "FATOR I")          # TASK-109: número ou fórmula (=NUM(fios)/8)
                fator_r, formula_r = normalizar_fator(row_upper.get("FATOR R"), "FATOR R")
            except ValueError as e:
                return JSONResponse(status_code=400, content={"error": f"Linha {n} do arquivo: {e} Nada foi alterado."})

            try:
                lv = normalizar_lv(row_upper.get("LV"))
            except ValueError as e:
                return JSONResponse(status_code=400, content={"error": f"Linha {n} do arquivo: {e} Nada foi alterado."})

            try:
                arred = normalizar_arred(row_upper.get("ARRED"))                 # TASK-107: coluna opcional; vazia = NORMAL
            except ValueError as e:
                return JSONResponse(status_code=400, content={"error": f"Linha {n} do arquivo: {e} Nada foi alterado."})

            linhas.append((ativo, row_upper.get("DESC ATIVO", ""), row_upper.get("COMPONENTE", ""), row_upper.get("PROJETO", ""),
                           row_upper.get("MDO", ""), row_upper.get("CODIGO", ""), row_upper.get("DESC CODIGO", ""),
                           fator_i, fator_r, row_upper.get("FILTRO", ""), lv, arred, formula_i, formula_r))

        # TASK-079: ativos com parâmetros (N1=N1(cabo=XLPE), N1(cabo=ALUM)…) — recusa cadastro inconsistente antes de apagar
        reg, n_comp = preencher_componentes([{"ativo": t[0], "componente": t[2], "projeto": t[3], "codigo": t[5], "lv": t[10],
                                       "formula_i": t[12], "formula_r": t[13]} for t in linhas])   # TASK-080; TASK-109: fórmulas do fator para a validação
        linhas = [t[:2] + (r["componente"],) + t[3:] for t, r in zip(linhas, reg)]
        val = validar_base(reg)
        if val["erros"]:
            return JSONResponse(status_code=400, content={"error": f"{resumo_erros(val['erros'])} Nada foi alterado."})

        conn = get_connection()
        cursor = conn.cursor()

        # Limpar tabela atual
        cursor.execute("DELETE FROM tabela_orcamento")
        for t in linhas:
            cursor.execute('''
                INSERT INTO tabela_orcamento (ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r, filtro, lv, arred, formula_i, formula_r)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', t)

        conn.commit()
        conn.close()
        resposta = {"status": "ok", "message": "Tabela carregada com sucesso."}
        if n_comp:
            resposta["componentes_gerados"] = n_comp
        if val["avisos"]:
            resposta["avisos"] = val["avisos"]
        return resposta
    except Exception as e:
        return JSONResponse(status_code=400, content={"error": str(e)})


@router.get("/dados")
def get_orcamento_dados(request: Request, projeto: str = None, genericas: bool = False,
                         nao_reconhecido: bool = False, cache_local: bool = False):
    """Sem nenhum dos parâmetros abaixo, devolve a base inteira (comportamento histórico, usado
    pelo cálculo do orçamento — RN-06 já filtra por projeto internamente, com a base completa).

    TASK-052: `projeto` (igualdade exata), `genericas` (projeto vazio) ou `nao_reconhecido`
    (projeto preenchido mas não cadastrado em `projetos`) recortam a tela `/orcamento` por
    categoria — no máximo um por chamada. O recarregamento após publicar usa a cópia local
    que acabou de ser gravada, com cache_local=True.
    """
    user = getattr(request.state, "user", None)
    user_id = user["user_id"] if user else None
    if not cache_local:
        sync_tabela_master_se_preciso()
    merged_rows = get_merged_orcamento(user_id)

    if projeto or genericas or nao_reconhecido:
        projetos_validos = None
        if nao_reconhecido:
            conn = get_row_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT nome FROM projetos")
            projetos_validos = [r["nome"] for r in cursor.fetchall()]
            conn.close()
        merged_rows = filtrar_linhas_por_categoria(
            merged_rows, projeto=projeto, genericas=genericas, nao_reconhecido=nao_reconhecido,
            projetos_validos=projetos_validos,
        )

    return {"dados": merged_rows}


@router.post("/salvar")
def salvar_orcamento(req: SalvarOrcamentoRequest, request: Request):
    user = get_current_user_from_state(request)
    if user.get("role") != "admin":
        raise HTTPException(status_code=403, detail="Apenas administradores podem atualizar a base de orçamento.")
    user_id = user["user_id"]
    dados = req.dados
    if req.projeto:
        # TASK-052: sem isso, salvar a visão filtrada de um projeto apagaria TODOS os projetos
        # da cópia pessoal do usuário (o DELETE abaixo não tinha filtro de projeto, só de dono).
        # Fora do `try` de baixo de propósito: o `except Exception` genérico ali mascararia o
        # HTTPException como um erro 400 "{error: ...}" em vez do formato padrão de validação.
        try:
            dados = validar_linhas_do_projeto(dados, req.projeto)
        except ValueError as e:
            raise HTTPException(status_code=400, detail=str(e))

    # TASK-078: LV inválido recusa o salvamento inteiro (fora do `try` genérico, como a validação de projeto acima)
    for i, row in enumerate(dados, start=1):
        try:
            row["lv"] = normalizar_lv(row.get("lv"))
            row["arred"] = normalizar_arred(row.get("arred"))        # TASK-107
            row["fator_i"], row["formula_i"] = normalizar_fator(row.get("fator_i"), "FATOR I")      # TASK-109: número ou fórmula
            row["fator_r"], row["formula_r"] = normalizar_fator(row.get("fator_r"), "FATOR R")
        except ValueError as e:
            raise HTTPException(status_code=400, detail=f"Linha {i}: {e}")

    dados, n_comp = preencher_componentes(dados)       # TASK-080: COMPONENTE em branco dos grupos
    val = validar_base(dados)                         # TASK-079: ativos com parâmetros
    if val["erros"]:
        raise HTTPException(status_code=400, detail=resumo_erros(val["erros"]))

    try:
        conn = get_connection()
        cursor = conn.cursor()
        if req.projeto:
            projeto_norm = req.projeto.strip().upper()
            if user_id:
                cursor.execute(
                    "DELETE FROM tabela_orcamento WHERE user_id = ? AND UPPER(TRIM(projeto)) = ?",
                    (user_id, projeto_norm))
            else:
                cursor.execute(
                    "DELETE FROM tabela_orcamento WHERE user_id IS NULL AND UPPER(TRIM(projeto)) = ?",
                    (projeto_norm,))
        elif user_id:
            cursor.execute("DELETE FROM tabela_orcamento WHERE user_id = ?", (user_id,))
        else:
            cursor.execute("DELETE FROM tabela_orcamento WHERE user_id IS NULL")
        for row in dados:
            ativo = row.get("ativo", "").strip()
            codigo = row.get("codigo", "").strip()
            if not ativo and not codigo:
                continue

            fator_i, fator_r = row["fator_i"], row["fator_r"]                 # já normalizados acima (TASK-109)

            cursor.execute('''
                INSERT INTO tabela_orcamento (user_id, ativo, desc_ativo, componente, projeto, mdo, codigo, desc_codigo, fator_i, fator_r, filtro, lv, arred, formula_i, formula_r)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                user_id,
                ativo,
                row.get("desc_ativo", "").strip(),
                row.get("componente", "").strip(),
                row.get("projeto", "").strip(),
                row.get("mdo", "").strip(),
                codigo,
                row.get("desc_codigo", "").strip(),
                fator_i,
                fator_r,
                row.get("filtro", "").strip(),
                row["lv"],
                row["arred"],
                row["formula_i"],
                row["formula_r"]
            ))

        conn.commit()
        conn.close()
        resposta = {"status": "ok", "message": "Tabela atualizada com sucesso."}
        if n_comp:
            resposta["componentes_gerados"] = n_comp
        if val["avisos"]:
            resposta["avisos"] = val["avisos"]
        return resposta
    except Exception as e:
        return JSONResponse(status_code=400, content={"error": str(e)})


@router.get("/search")
def search_orcamento(q: str = "", col: str = None):
    if not q.strip():
        return {"resultados": []}

    termo = f"%{q.strip().upper()}%"
    conn = get_row_connection()
    cursor = conn.cursor()
    
    if col == "ativo":
        query = "SELECT * FROM tabela_orcamento WHERE upper(ativo) LIKE ? LIMIT 50"
        cursor.execute(query, (termo,))
    else:
        query = """
            SELECT * FROM tabela_orcamento 
            WHERE upper(ativo) LIKE ? 
               OR upper(desc_ativo) LIKE ? 
               OR upper(codigo) LIKE ? 
               OR upper(desc_codigo) LIKE ?
               OR upper(filtro) LIKE ?
            LIMIT 50
        """
        cursor.execute(query, (termo, termo, termo, termo, termo))
        
    rows = cursor.fetchall()
    conn.close()

    return {"resultados": [dict(r) for r in rows]}


@router.post("/detalhes")
def get_detalhes_codigos(req: DetalhesRequest):
    """TASK-129: descrição, filtro e MDO de cada código a partir da Base de Orçamento (a mesma do cálculo: master/nuvem). `projeto` (opcional) prefere as linhas dele."""
    if not req.codigos:
        return {}
    return detalhes_por_codigo(get_merged_orcamento(None), req.codigos, req.projeto)


@router.get("/regionais")
def get_regionais(projeto: str = ""):
    """TASK-165: tabela regional (município/UTD → regional) do projeto, para o navegador derivar OBRA.REGIAO como o cálculo; {} se o projeto não tem."""
    from services.obra_params import tabela_regional
    return tabela_regional(projeto)


@router.get("/transporte")
def get_transporte(projeto: str = ""):
    """TASK-245: parte `transporte` do projeto (faixas, pesos, km por UTD, município/bairro → UTD); {} se o projeto não tem (o menu nem aparece)."""
    from services.transporte import dados_do_projeto
    return dados_do_projeto(projeto)


@router.get("/cava_rocha")
def get_cava_rocha(request: Request, projeto: str = ""):
    """TASK-248: parte `cava_rocha` do projeto (ativo, códigos contados, índice por localidade) + `ativo_na_base` (a base do usuário
    tem o ativo para o projeto?); {} se o projeto não tem a parte (o botão nem aparece)."""
    from services import cava_rocha as cr
    dados = cr.dados_do_projeto(projeto)
    if not dados:
        return {}
    user = getattr(request.state, "user", None)
    rows = get_merged_orcamento(user["user_id"] if user else None)
    return dict(dados, ativo_na_base=cr.ativo_na_base(rows, dados.get("ativo"), projeto))


@router.post("/calcular")
def calcular_orcamento(req: OrcamentoRequest, request: Request):
    user = getattr(request.state, "user", None)
    user_id = user["user_id"] if user else None
    merged_rows = get_merged_orcamento(user_id)
    from routers.vinculacao_config import postes_do_projeto
    from routers.vinculacao_config import perfil_do_projeto
    return processar_calculo(req.cabos, req.outros, req.projeto, merged_rows, obra=req.obra, convencao_postes=postes_do_projeto(req.projeto), perfil_exportacao=perfil_do_projeto(req.projeto))


def _perfil_do_corpo(corpo):
    """TASK-176: perfil de exportação do pedido: o `perfil` enviado (pré-visualização do que está sendo editado) ou o salvo para o `projeto` (código ou nome); None = Neoenergia."""
    from services import perfil_exportacao as pe
    if isinstance(corpo.get("perfil"), dict):
        erros = pe.validar(corpo["perfil"])
        if erros:
            raise HTTPException(status_code=400, detail="; ".join(erros))
        return corpo["perfil"]
    from routers.vinculacao_config import perfil_do_projeto
    return perfil_do_projeto(corpo.get("projeto"))


@router.post("/exportar-xlsx")
async def exportar_xlsx(request: Request):
    """TASK-070/256: Excel do Resultado do Orçamento. Corpo: {odi: [...], odd: [...], projeto, formato?: "simples"|"detalhado", cabecalho?: {...},
    parametros?: bool, pedido?: {cabos, outros, projeto, obra, tabelas}}; cada linha {mdo, codigo, desc, qtd}.
    simples (padrão): só as abas ODI e ODD no layout SAP. detalhado: + Título, Relatório ODI (total das tabelas Cabos e Demais Ativos), Relatório ODD
    (DESAT2, refazendo o cálculo do `pedido`) e Relatório unificado."""
    try:
        corpo = await request.json()
    except Exception:
        raise HTTPException(status_code=400, detail="Corpo inválido.")
    if not isinstance(corpo, dict):
        raise HTTPException(status_code=400, detail="Corpo inválido.")
    formato = str(corpo.get("formato") or "simples").strip().lower()
    if formato not in ("simples", "detalhado"):
        raise HTTPException(status_code=400, detail='formato: "simples" ou "detalhado".')
    if formato == "simples":
        try:
            conteudo = gerar_xlsx(corpo.get("odi", []), corpo.get("odd", []), _perfil_do_corpo(corpo))
        except ErroExportacao as e:
            raise HTTPException(status_code=400, detail=str(e))
        return Response(content=conteudo, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": 'attachment; filename="SAP.xlsx"'})
    calculo, base_usuario = None, None
    pedido = corpo.get("pedido")
    if pedido is not None:
        if not isinstance(pedido, dict) or not isinstance(pedido.get("cabos", []), list) or not isinstance(pedido.get("outros", []), list):
            raise HTTPException(status_code=400, detail="pedido: precisa ser {cabos: [...], outros: [...]}.")
        user = getattr(request.state, "user", None)
        from routers.vinculacao_config import perfil_do_projeto, postes_do_projeto
        proj = pedido.get("projeto") or corpo.get("projeto")
        obra = pedido.get("obra") if isinstance(pedido.get("obra"), dict) else None
        base_usuario = get_merged_orcamento(user["user_id"] if user else None)
        calculo = processar_calculo(pedido.get("cabos") or [], pedido.get("outros") or [], proj, base_usuario, obra=obra,
                                    convencao_postes=postes_do_projeto(proj), perfil_exportacao=perfil_do_projeto(proj), com_entidades=True)
    try:
        tabelas = pedido.get("tabelas") if isinstance(pedido, dict) and isinstance(pedido.get("tabelas"), dict) else None
        proj_conv = (pedido or {}).get("projeto") or corpo.get("projeto")
        from routers.vinculacao_config import nomes_relatorio_do_projeto, postes_do_projeto as _postes
        conteudo = gerar_relatorio_xlsx(corpo.get("odi", []), corpo.get("odd", []), corpo.get("cabecalho"), calculo, _perfil_do_corpo(corpo),
                                        tabelas=tabelas, convencao_postes=_postes(proj_conv), base=base_usuario, projeto=proj_conv or "",
                                        nomes=nomes_relatorio_do_projeto(proj_conv), com_parametros=corpo.get("parametros") is True)
    except ErroExportacao as e:
        raise HTTPException(status_code=400, detail=str(e))
    return Response(content=conteudo, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": 'attachment; filename="SAP.xlsx"'})


@router.get("/icp-titulo")
async def icp_titulo(titulo: str = "", municipio: str = ""):
    """TASK-266: listas do título da ICP (área, tipo da nota, plano) para a janela de exportação.
    TASK-267: com `titulo` (o título da obra), "lido" = os campos que ele já traz — a janela só pede os outros."""
    from services.icp_titulo import dados, ler_titulo
    d = dados()
    return {"areas": d["areas"], "tipos_nota": d["tipos_nota"], "planos": d["planos"], "tipo_com_plano": d["tipo_com_plano"],
            "lido": ler_titulo(titulo, municipio or None) if titulo else {}}


async def _pedido_icp(request: Request):
    """Parte comum de /exportar-icp e /conferir-icp (TASK-273): lê o formulário (`file` = a ICP .xlsb, `dados` = JSON {odi, odd, projeto, cabecalho, pedido}),
    refaz o cálculo do pedido com as entidades e devolve (conteudo, calculo, corpo, cabecalho, base)."""
    import json as _json
    form = await request.form()
    file = form.get("file")
    try:
        corpo = _json.loads(form.get("dados") or "{}")
    except ValueError:
        raise HTTPException(status_code=400, detail="dados: JSON inválido.")
    if not isinstance(corpo, dict):
        raise HTTPException(status_code=400, detail="dados: JSON inválido.")
    if file is None or not hasattr(file, "read") or not (getattr(file, "filename", "") or "").lower().endswith(".xlsb"):
        raise HTTPException(status_code=400, detail="Envie a planilha ICP no formato .xlsb.")
    pedido = corpo.get("pedido")
    if not isinstance(pedido, dict) or not isinstance(pedido.get("cabos", []), list) or not isinstance(pedido.get("outros", []), list):
        raise HTTPException(status_code=400, detail="Falta o pedido do cálculo: faça um Montar Orçamento no Resumo e exporte de novo.")
    user = getattr(request.state, "user", None)
    from routers.vinculacao_config import perfil_do_projeto, postes_do_projeto
    proj = pedido.get("projeto") or corpo.get("projeto")
    obra = pedido.get("obra") if isinstance(pedido.get("obra"), dict) else None
    base_usuario = get_merged_orcamento(user["user_id"] if user else None)
    calculo = processar_calculo(pedido.get("cabos") or [], pedido.get("outros") or [], proj, base_usuario, obra=obra,
                                convencao_postes=postes_do_projeto(proj), perfil_exportacao=perfil_do_projeto(proj), com_entidades=True)
    cab = dict(corpo.get("cabecalho") or {}) if isinstance(corpo.get("cabecalho"), dict) else {}
    if obra:
        for k in ("bairro", "municipio"):
            cab.setdefault(k, obra.get(k))
    return await file.read(), calculo, corpo, cab, base_usuario       # TASK-281: a base vai também para o relatório detalhado que sai junto


def _resumo_icp(resumo: dict) -> dict:
    return {k: ({kk: vv for kk, vv in v.items() if kk != "lista_avulsos"} if isinstance(v, dict) else v) for k, v in resumo.items()}


def _base_nota_exportacao(nota) -> str:
    numero = re.sub(r"^NOTA[ _-]+", "", str(nota or "").strip(), flags=re.IGNORECASE)
    numero = re.sub(r"[^A-Za-z0-9_.-]+", "_", numero).strip("._-")[:80]
    return f"NOTA_{numero or 'EXPORT'}"


@router.post("/exportar-icp")
async def exportar_icp(request: Request, formato: str = ""):
    """TASK-266: devolve a planilha ICP (.xlsb) enviada, preenchida com o orçamento: título, abas de estrutura e de cabo, DESAT2 e as listas ODI e ODD
    (com os itens avulsos no fim). Formulário: `file` (a ICP .xlsb) e `dados` (JSON: {odi, odd, projeto, cabecalho, pedido}). Os avisos vão no cabeçalho
    X-ICP-Avisos (JSON em base64). O Resultado pede `formato=arquivos` para receber as duas planilhas separadamente."""
    import base64
    import json as _json
    from services.icp_preencher import ErroICP, preencher_icp
    conteudo, calculo, corpo, cab, base_usuario = await _pedido_icp(request)
    try:
        r = preencher_icp(conteudo, calculo.get("entidades") or [], corpo.get("odi") or [], corpo.get("odd") or [], cab)
    except ErroICP as e:
        raise HTTPException(status_code=400, detail=str(e))
    avisos = r["avisos"][:80] + ([f"… e mais {len(r['avisos']) - 80} aviso(s)"] if len(r["avisos"]) > 80 else [])
    info = {"avisos": avisos, "resumo": _resumo_icp(r["resumo"]), "passos": r.get("passos", []), "mudancas": len(r.get("mudancas") or [])}
    # O relatório detalhado inclui os ajustes registrados na mesma execução da ICP.
    pedido = corpo.get("pedido") or {}
    proj_conv = pedido.get("projeto") or corpo.get("projeto")
    try:
        from routers.vinculacao_config import nomes_relatorio_do_projeto, postes_do_projeto as _postes
        tabelas = pedido.get("tabelas") if isinstance(pedido.get("tabelas"), dict) else None
        from services import icp_versao
        with icp_versao.usar(r["resumo"].get("versao_icp")):           # TASK-339: a aba ODD do relatório usa o mapa da mesma versão da ICP
            relatorio = gerar_relatorio_xlsx(corpo.get("odi", []), corpo.get("odd", []), corpo.get("cabecalho"), calculo, _perfil_do_corpo(corpo),
                                             tabelas=tabelas, convencao_postes=_postes(proj_conv), base=base_usuario,
                                             projeto=proj_conv or "", nomes=nomes_relatorio_do_projeto(proj_conv), mudancas_icp=r.get("mudancas") or [])
    except ErroExportacao as e:
        raise HTTPException(status_code=400, detail=str(e))
    headers = {
        "Access-Control-Expose-Headers": "X-ICP-Avisos",
        "X-ICP-Avisos": base64.b64encode(_json.dumps(info, ensure_ascii=False).encode("utf-8")).decode("ascii"),
    }
    if formato == "arquivos":
        base_nota = _base_nota_exportacao(cab.get("nota"))
        arquivos = (
            ("icp", f"{base_nota}_ICP.xlsb", "application/vnd.ms-excel.sheet.binary.macroEnabled.12", r["arquivo"]),
            ("relatorio", f"{base_nota}_RELATORIO_ORÇAMENTO.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", relatorio),
        )
        limite = uuid4().hex

        async def partes():
            for campo, nome, tipo, arquivo in arquivos:
                yield (f'--{limite}\r\nContent-Disposition: form-data; name="{campo}"; filename="{nome}"\r\n'
                       f'Content-Type: {tipo}\r\n\r\n').encode("utf-8")
                yield arquivo
                yield b"\r\n"
            yield f"--{limite}--\r\n".encode("ascii")

        return StreamingResponse(partes(), media_type=f"multipart/form-data; boundary={limite}", headers=headers)

    nome = str(corpo.get("nome_arquivo") or "ORCAMENTO").strip() or "ORCAMENTO"
    nome = "".join(ch for ch in nome if ch.isalnum() or ch in "-_ .")[:80] or "ORCAMENTO"
    import zipfile
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(f"{nome}_ICP.xlsb", r["arquivo"])
        z.writestr(f"{nome}_ORCAMENTO.xlsx", relatorio)
    headers["Content-Disposition"] = f'attachment; filename="{nome}_ICP.zip"'
    return Response(content=buf.getvalue(), media_type="application/zip", headers=headers)


@router.post("/conferir-icp")
async def conferir_icp(request: Request):
    """TASK-273: confere o orçamento com a ICP SEM gerar arquivo. Mesmo formulário de /exportar-icp; devolve JSON
    {resumo, diferencas, avisos, passos, listas}: `listas` = {odi, odd: [{codigo, mdo M|N, qtd, desc}]} (TASK-279, a lista da ICP antes dos ajustes); cada diferença = {lista, codigo, desc, icp, orcacore, tipo, ativos} (tipo: qtd_diferente, so_na_icp,
    so_no_orcacore, linha_repetida). O .xlsb não é serializado (só o cálculo das macros/fórmulas)."""
    import time
    from services.icp_preencher import ErroICP, preencher_icp
    conteudo, calculo, corpo, cab, base_usuario = await _pedido_icp(request)
    t0 = time.perf_counter()
    try:
        r = preencher_icp(conteudo, calculo.get("entidades") or [], corpo.get("odi") or [], corpo.get("odd") or [], cab, salvar=False)
    except ErroICP as e:
        raise HTTPException(status_code=400, detail=str(e))
    difs = r["diferencas"]
    contagem = {t: sum(1 for d in difs if d["tipo"] == t) for t in ("qtd_diferente", "so_na_icp", "so_no_orcacore", "linha_repetida")}
    resumo = dict(_resumo_icp(r["resumo"]), diferencas=len(difs), por_tipo=contagem, segundos=round(time.perf_counter() - t0, 2))
    return {"resumo": resumo, "diferencas": difs, "avisos": r["avisos"][:200], "passos": r.get("passos", []), "listas": r.get("listas", {"odi": [], "odd": []}),
            "de_para": r.get("de_para", {})}


@router.post("/exportar-sap-pdf")
async def exportar_sap_pdf(request: Request):
    """TASK-140/161: relatório em PDF no formato da nota do SAP. Corpo: {cabecalho: {...}, odi: [...], odd: [...]} → UM PDF com o ODI e depois o ODD (seção sem itens é omitida),
    ou o formato antigo {tipo: "ODI"|"ODD", cabecalho, linhas}. Cada linha: {mdo, codigo, desc, qtd}."""
    try:
        corpo = await request.json()
    except Exception:
        raise HTTPException(status_code=400, detail="Corpo inválido.")
    if not isinstance(corpo, dict):
        raise HTTPException(status_code=400, detail="Corpo inválido.")
    try:
        if "odi" in corpo or "odd" in corpo:
            conteudo = gerar_pdf_unico(corpo.get("cabecalho") or {}, corpo.get("odi") or [], corpo.get("odd") or [], _perfil_do_corpo(corpo))
        else:
            conteudo = gerar_pdf(corpo.get("cabecalho") or {}, corpo.get("tipo", ""), corpo.get("linhas", []), _perfil_do_corpo(corpo))
    except ErroPdf as e:
        raise HTTPException(status_code=400, detail=str(e))
    cabecalho = corpo.get("cabecalho")
    nota = cabecalho.get("nota") if isinstance(cabecalho, dict) else None
    nome = f"{_base_nota_exportacao(nota)}_ORÇAMENTO.pdf"
    return Response(content=conteudo, media_type="application/pdf",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(nome)}"})


@router.post("/rascunho")
async def avaliar_rascunho_ativo(request: Request):
    """TASK-147: avalia um rascunho de ativo (cadastro rápido) SEM gravar. Corpo: {linhas: [...], projeto, simular?: [{ativo}]}.
    Devolve os erros/avisos NOVOS (os que a base já tinha não entram), as linhas com COMPONENTE preenchido e a simulação pedida."""
    user = get_current_user_from_state(request)
    try:
        corpo = await request.json()
    except Exception:
        raise HTTPException(status_code=400, detail="Corpo inválido.")
    if not isinstance(corpo, dict):
        raise HTTPException(status_code=400, detail="Corpo inválido.")
    base = get_merged_orcamento(user.get("user_id"))
    return avaliar_rascunho(base, corpo.get("linhas") or [], corpo.get("projeto") or "", corpo.get("simular"), tirar=[corpo.get("renomear_de")] if corpo.get("renomear_de") else None)
