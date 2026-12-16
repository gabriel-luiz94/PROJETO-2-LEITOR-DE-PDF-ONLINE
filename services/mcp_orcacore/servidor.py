"""
services/mcp_orcacore/servidor.py — Registro das ferramentas no servidor MCP (TASK-312/313/314). Só este módulo importa a biblioteca `mcp`
(requirements-mcp.txt), então o resto do OrçaCore roda igual sem ela.

Quem usa: o usuário que entrou no OrçaCore deste computador (tabela `sessoes`), escolhido por ORCACORE_MCP_EMAIL quando há mais de um,
ou o dono de um token do OrçaCore em ORCACORE_MCP_TOKEN. Projeto: ORCACORE_MCP_PROJETO (código, ex.: 081) ou o parâmetro `projeto` de cada ferramenta.
Escrita: só com ORCACORE_MCP_ESCRITA=1 (sem isso, as ferramentas de escrita nem aparecem para o agente).
"""
import os

from services.mcp_orcacore import nucleo
from services.mcp_orcacore.nucleo import ErroMCP, Sessao

INSTRUCOES = (
    "Servidor do OrçaCore (orçamento de obras de rede de distribuição). Antes de corrigir qualquer coisa, leia decisoes_registradas() — começa pelas Regras de ouro: não invente nomes; nunca troque cabo, bitola, fases, metragem ou operação para sumir um aviso (vínculo se resolve vinculando ou escrevendo o parâmetro); prefixo «2-» é quantidade; antes de perguntar, use ver_geometria e analisar_vinculos; só afirme o que a ferramenta devolveu. "
    "A obra que o usuário está vendo no Resumo do OrçaCore (mesmo sem salvar) é a obra `tela` (ver_obra_aberta); use obra=\"tela\" em qualquer ferramenta — "
    "o que você alterar nela aparece na tela em até 1 s (Ctrl+Z desfaz lá) e só vira obra salva quando o usuário salvar. Quando ele falar da obra aberta, use `tela`. "
    "Com o arquivo do desenho (DWG/DXF), comece por ler_desenho_no_plugin. Para várias alterações, use editar_linhas/vincular_varios (uma chamada) em vez de repetir editar_linha/vincular; para decidir pontas de vínculo, ver_geometria. Fluxo: listar_obras → abrir_obra → validar_obra → analisar_vinculos (vincular o que faltar) → (corrigir só o mecânico, se a escrita estiver ligada) → prever_cava/lancar_cava → "
    "calcular_orcamento → comparar_com_icp → classificar cada diferença em explicada (decisão registrada), corrigível ou dúvida → "
    "perguntar as dúvidas ao usuário → exportar → registrar_aprendizado com cada decisão nova do usuário (proposta; só vale depois de aprovada). "
    "Nunca invente código de material; nunca aprove um aprendizado sem o usuário pedir; pare e pergunte quando o manual mandar. "
    "Base de orçamento: buscar_na_base/ler_ativo_base/verificar_ativo para consultar; para mudar ou criar um ativo, SEMPRE propor_mudanca_base primeiro, "
    "mostrar ao usuário o diff e a simulação e só publicar_mudanca_base depois que ele aprovar aquela prévia, com as mesmas linhas e a assinatura. "
    "Regras de vínculo: ler_regras_vinculo → propor_regra_vinculo → aprovação do usuário → publicar_regra_vinculo (mesmo cuidado). "
    "Linhas são identificadas por C<n> (Cabos) e O<n> (Demais Ativos), como abrir_obra devolve. "
    "Economia: abrir_obra/ver_obra_aberta devolvem cada linha como texto curto e analisar_vinculos só o pendente (completo=true para tudo); "
    "para mudar um ativo grande da base use propor_mudanca_base com acrescentar/remover em vez de reenviar todas as linhas."
)

PROMPT_ORCAR = """Faça o orçamento da obra {obra} no OrçaCore seguindo o manual do agente.

1. Leia decisoes_registradas() inteiro.
2. abrir_obra e validar_obra. Corrija só o que é mecânico (nome fora do padrão, parâmetro que o ponto indica, linha duplicada),
   em lotes de no máximo 10 linhas, mostrando o antes e o depois. Valide de novo até não sobrar aviso que você possa corrigir.
3. prever_cava com o município da nota ({municipio}); se houver cavas previstas e a obra não tiver a linha, lancar_cava.
4. calcular_orcamento e comparar_com_icp (ICP de referência: {caminho_icp}).
5. Separe cada diferença em: explicada (cite a decisão registrada), corrigível (corrija e volte ao passo 2) ou dúvida.
6. Liste as dúvidas para mim e espere a resposta antes de exportar.
7. Só então exportar para a pasta {pasta}. Termine com um resumo: linhas corrigidas, cavas lançadas, diferenças restantes e por quê.
8. Para cada decisão nova que eu tomei nas respostas, registrar_aprendizado (fica como proposta) e me mostre a lista para eu aprovar ou rejeitar.
"""


def usuario_do_ambiente() -> dict:
    """O usuário do agente: o dono de ORCACORE_MCP_TOKEN, ou a sessão do OrçaCore deste computador (ORCACORE_MCP_EMAIL escolhe entre várias)."""
    token = str(os.environ.get("ORCACORE_MCP_TOKEN") or "").strip()
    if token:
        from middleware.auth_middleware import decode_jwt_token
        p = decode_jwt_token(token)
        if not p or p.get("type") == "refresh" or not p.get("sub"):
            raise ErroMCP("ORCACORE_MCP_TOKEN inválido ou vencido.")
        return {"user_id": p["sub"], "email": p.get("email") or "", "role": p.get("role") or "viewer"}
    import database
    email = str(os.environ.get("ORCACORE_MCP_EMAIL") or "").strip().lower()
    conn = database.get_connection()
    try:
        linhas = conn.execute("SELECT user_id, email, role FROM sessoes ORDER BY ultimo_login DESC").fetchall()
    except Exception:                                                       # banco sem a tabela de sessões (OrçaCore nunca usado)
        linhas = []
    finally:
        conn.close()
    if email:
        linhas = [r for r in linhas if str(r[1] or "").strip().lower() == email]
    if not linhas:
        raise ErroMCP("Nenhum usuário do OrçaCore encontrado neste computador: entre no OrçaCore uma vez (ou configure ORCACORE_MCP_EMAIL/ORCACORE_MCP_TOKEN).")
    if len(linhas) > 1 and not email:
        raise ErroMCP("Há mais de um usuário do OrçaCore neste computador: configure ORCACORE_MCP_EMAIL com o seu e-mail.")
    r = linhas[0]
    return {"user_id": r[0], "email": r[1] or "", "role": r[2] or "viewer"}


def criar_servidor(fonte=None, usuario: dict = None, projeto_padrao: str = None):
    """`usuario` (user_id, email, role) fixa quem usa o servidor — a tela «Conectar IA» passa o usuário logado; sem ele, vem do ambiente.
    `projeto_padrao` vale quando a ferramenta não diz o projeto (antes de ORCACORE_MCP_PROJETO)."""
    from mcp.server.mcpserver import MCPServer
    from mcp.server.mcpserver.exceptions import ToolError
    from mcp.types import ToolAnnotations

    def _chamar(f):
        """Recusa do OrçaCore (ErroMCP) → erro da ferramenta com a mensagem, que chega ao agente (um erro inesperado continua genérico)."""
        try:
            return f()
        except ErroMCP as e:
            raise ToolError(str(e)) from e

    fonte = fonte or nucleo.FONTE
    app = MCPServer(name="OrçaCore", instructions=INSTRUCOES)
    estado = {"user": dict(usuario) if usuario else None, "sessoes": {}}

    def sessao(projeto: str = None) -> Sessao:
        if estado["user"] is None:
            estado["user"] = usuario_do_ambiente()
        codigo = str(projeto or projeto_padrao or os.environ.get("ORCACORE_MCP_PROJETO") or "").strip()
        if not codigo:
            raise ErroMCP("Informe o projeto (código, ex.: 081) no parâmetro projeto ou em ORCACORE_MCP_PROJETO.")
        if codigo not in estado["sessoes"]:
            estado["sessoes"][codigo] = Sessao(user=estado["user"], projeto=codigo)
        return estado["sessoes"][codigo]

    leitura = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=False)
    escrita = ToolAnnotations(read_only_hint=False, destructive_hint=False, open_world_hint=False)
    apaga = ToolAnnotations(read_only_hint=False, destructive_hint=True, open_world_hint=False)

    # ── leitura ──
    @app.tool(annotations=leitura)
    def listar_obras(filtro: str = "", projeto: str = None) -> dict:
        """Obras do projeto que o usuário pode ver (as dele e as públicas). `filtro` = trecho do nome ou do id."""
        return _chamar(lambda: nucleo.listar_obras(sessao(projeto), filtro, fonte=fonte))

    @app.tool(annotations=leitura)
    def abrir_obra(obra: str, limite: int = 400, completo: bool = False, projeto: str = None) -> dict:
        """Linhas de Cabos (C1, C2…) e Demais Ativos (O1, O2…) de uma obra, com operação e ativo. `obra` = id ou trecho único do nome."""
        return _chamar(lambda: nucleo.abrir_obra(sessao(projeto), obra, limite, fonte=fonte, compacto=not completo))

    @app.tool(annotations=leitura)
    def ver_obra_aberta(limite: int = 400, completo: bool = False, projeto: str = None) -> dict:
        """A obra aberta AGORA no Resumo do OrçaCore, como está na tela (inclusive o que ainda não foi salvo). Nas outras ferramentas ela é a obra `tela`:
        validar_obra("tela"), analisar_vinculos("tela"), adicionar_linhas("tela", …) etc. O que o agente alterar nela aparece na tela em até 1 s."""
        return _chamar(lambda: nucleo.abrir_obra(sessao(projeto), "tela", limite, fonte=fonte, compacto=not completo))

    @app.tool(annotations=leitura)
    def ver_geometria(obra: str, cabos: list[str] = None, so_pendentes: bool = True, raio: float = 15.0, projeto: str = None) -> dict:
        """Geometria do desenho (como no Mapa): para cada cabo, as 2 pontas e os postes mais perto de cada uma (distância, linhas O<n> do poste, vínculo atual).
        Sem `cabos`, mostra só os cabos não-F com vínculo pendente. Use para decidir vínculos e depois vincular_varios."""
        return _chamar(lambda: nucleo.ver_geometria(sessao(projeto), obra, cabos, so_pendentes, raio, fonte=fonte))

    @app.tool(annotations=leitura)
    def validar_obra(obra: str, projeto: str = None) -> dict:
        """Os avisos que o OrçaCore mostra para a obra: linha inválida, ativo não encontrado, parâmetro faltando, vínculo e regras do projeto."""
        return _chamar(lambda: nucleo.validar_obra(sessao(projeto), obra, fonte=fonte))

    @app.tool(annotations=leitura)
    def calcular_orcamento(obra: str, municipio: str = None, projeto: str = None) -> dict:
        """Monta o orçamento como o botão Montar Orçamento e devolve o resumo (linhas ODI/ODD, ativos não encontrados)."""
        return _chamar(lambda: nucleo.calcular_orcamento(sessao(projeto), obra, municipio, fonte=fonte))

    @app.tool(annotations=leitura)
    def detalhar_resultado(obra: str, codigo: str = None, ativo: str = None, lista: str = None, municipio: str = None, projeto: str = None) -> dict:
        """Linhas do resultado: de um `codigo`, da `lista` odi/odd, ou o que um `ativo` (ex.: 'N3(cabo=S04)') gera sozinho na instalação e na retirada."""
        return _chamar(lambda: nucleo.detalhar_resultado(sessao(projeto), obra, codigo, ativo, lista, municipio, fonte=fonte))

    @app.tool(annotations=leitura)
    def consultar_ativo(nome: str, projeto: str = None) -> dict:
        """Como a base do projeto define um ativo: parâmetros, apelidos e as linhas de material/serviço com condição e fatores."""
        return _chamar(lambda: nucleo.consultar_ativo(sessao(projeto), nome, fonte=fonte))

    @app.tool(annotations=leitura)
    def prever_cava(obra: str, municipio: str = None, projeto: str = None) -> dict:
        """Cavas em rocha que a ICP vai prever (pelo município da nota) e se a obra já tem a linha da cava."""
        return _chamar(lambda: nucleo.prever_cava(sessao(projeto), obra, municipio, fonte=fonte))

    @app.tool(annotations=leitura)
    def comparar_com_icp(obra: str, caminho_icp: str, municipio: str = None, projeto: str = None) -> dict:
        """Confere o orçamento com a ICP (.xlsb deste computador): diferenças com código, quantidades e ativos de origem. Não grava arquivo."""
        return _chamar(lambda: nucleo.comparar_com_icp(sessao(projeto), obra, caminho_icp, municipio, fonte=fonte))

    @app.tool(annotations=leitura)
    def decisoes_registradas(tema: str = "", projeto: str = None) -> dict:
        """O que seguir no projeto: manual comum + manual do projeto + aprendizados APROVADOS do projeto (e a lista de propostas pendentes).
        Leia antes de corrigir."""
        return _chamar(lambda: nucleo.decisoes_registradas(sessao(projeto), tema))

    # ── aprendizado contínuo por projeto (TASK-315) ──
    @app.tool(annotations=escrita)
    def registrar_aprendizado(tema: str, texto: str, evidencia: str = "", projeto: str = None) -> dict:
        """Registra como PROPOSTA uma decisão nova que o usuário tomou (tema curto, a regra em 1–2 frases, evidência: obra e linhas).
        Não vale como regra até o usuário aprovar. Não duplica texto já registrado."""
        return _chamar(lambda: nucleo.registrar_aprendizado(sessao(projeto), tema, texto, evidencia))

    @app.tool(annotations=leitura)
    def listar_aprendizados(status: str = None, projeto: str = None) -> dict:
        """Aprendizados do projeto (status: proposta, aprovado, rejeitado, arquivado; vazio = todos)."""
        return _chamar(lambda: nucleo.listar_aprendizados(sessao(projeto), status))

    @app.tool(annotations=apaga)
    def decidir_aprendizado(id_aprendizado: int, decisao: str, motivo: str = "", projeto: str = None) -> dict:
        """aprovar ou rejeitar uma proposta; arquivar um aprovado que deixou de valer. SÓ quando o usuário pedir, para este aprendizado."""
        return _chamar(lambda: nucleo.decidir_aprendizado(sessao(projeto), id_aprendizado, decisao, motivo))

    # ── vínculo cabo ↔ estrutura da obra (TASK-322) ──
    @app.tool(annotations=leitura)
    def analisar_vinculos(obra: str, completo: bool = False, projeto: str = None) -> dict:
        """Situação do vínculo da obra: cabos (pontas ligadas/precisas, em quais estruturas) e estruturas (regra, cabos, parâmetros recebidos, erros).
        Estruturas: O<n> = 1ª da linha, O<n>.<k> = k-ésima (ex.: '9400D, N1, N4' → O3 = N1, O3.2 = N4)."""
        return _chamar(lambda: nucleo.analisar_vinculos(sessao(projeto), obra, fonte=fonte, so_pendentes=not completo))

    # ── base de orçamento (TASK-318): ler, conferir e propor sempre; publicar só com escrita + admin ──
    @app.tool(annotations=leitura)
    def buscar_na_base(texto: str, limite: int = 30, projeto: str = None) -> dict:
        """Procura na base de orçamento do projeto por nome/apelido do ativo, descrição, código SAP ou descrição do código."""
        return _chamar(lambda: nucleo.buscar_na_base(sessao(projeto), texto, limite, fonte=fonte))

    @app.tool(annotations=leitura)
    def ler_ativo_base(nome: str, projeto: str = None) -> dict:
        """Todas as linhas de um ativo na base OFICIAL (todos os campos), com a assinatura atual e se há versão anterior."""
        return _chamar(lambda: nucleo.ler_ativo_base(sessao(projeto), nome, fonte=fonte))

    @app.tool(annotations=leitura)
    def verificar_ativo(texto: str, projeto: str = None) -> dict:
        """Confere um ativo como seria escrito na obra (ex.: N3(cabo=S04,poste=12600F)): nome, parâmetros e o que gera em I e R."""
        return _chamar(lambda: nucleo.verificar_ativo(sessao(projeto), texto, fonte=fonte))

    @app.tool(annotations=leitura)
    def propor_mudanca_base(nome: str, linhas: list[dict] = None, acrescentar: list[dict] = None, remover: list[dict] = None,
                            renomear_de: str = None, obras: list[str] = None, limite_obras: int = 5, projeto: str = None) -> dict:
        """Prévia SEM gravar de uma mudança num ativo: validação da base, diff (compacto), quem chama o ativo e simulação nas obras.
        AJUSTE (prefira — economiza): `acrescentar` = linhas novas; `remover` = [{ativo, codigo, mdo?, lv?}] das linhas atuais que saem
        (trocar = remover + acrescentar). O resto do ativo fica como está na base. DEFINIÇÃO COMPLETA: `linhas` (para criar um ativo, com a
        linha de cadastro NOME=NOME(parâmetros), apelidos). Devolve a assinatura para publicar. limite_obras=0 = sem simulação (mais rápido)."""
        def fazer():
            s = sessao(projeto)
            ls = linhas if linhas else nucleo.linhas_com_ajuste(s, nome, acrescentar, remover, fonte=fonte)
            return nucleo.propor_mudanca_base(s, nome, ls, renomear_de, obras, limite_obras, fonte=fonte, compacto=True)
        return _chamar(fazer)

    # ── regras de vínculo (TASK-319): ler e propor sempre; publicar só com escrita + admin ──
    @app.tool(annotations=leitura)
    def ler_regras_vinculo(filtro: str = "", estrutura: str = None, projeto: str = None) -> dict:
        """Tabela de Estruturas da vinculação (regra #n; vale a primeira que casa). `estrutura` (ex.: SUH_REAP) diz qual regra se aplica e o efeito."""
        return _chamar(lambda: nucleo.ler_regras_vinculo(sessao(projeto), filtro, estrutura, fonte=fonte))

    @app.tool(annotations=leitura)
    def propor_regra_vinculo(acao: str, numero: int = None, regra: dict = None, obras: list[str] = None, limite_obras: int = 5,
                             projeto: str = None) -> dict:
        """Prévia SEM gravar: acao adicionar (na posição numero ou no fim) / alterar / remover a regra #numero. Valida, mostra antes/depois e simula nas obras."""
        return _chamar(lambda: nucleo.propor_regra_vinculo(sessao(projeto), acao, numero, regra, obras, limite_obras, fonte=fonte))

    # ── escrita (TASK-313): só aparece com ORCACORE_MCP_ESCRITA=1 ──
    if nucleo.escrita_ligada():
        @app.tool(annotations=escrita)
        def criar_obra(nome: str, copiar_de: str = None, linhas: list[dict] = None, municipio: str = None, bairro: str = None,
                       projeto: str = None) -> dict:
            """Cria uma obra NOVA sua: vazia ou cópia das tabelas de outra obra (copiar_de), com até 10 linhas iniciais
            [{tabela: cabos|outros, operacao, ativo}] e município/bairro dos dados do projeto. Depois, adicionar_linhas."""
            return _chamar(lambda: nucleo.criar_obra(sessao(projeto), nome, copiar_de, linhas, municipio, bairro, fonte=fonte))

        @app.tool(annotations=escrita)
        def adicionar_linhas(obra: str, tabela: str, linhas: list[dict], projeto: str = None) -> dict:
            """Acrescenta até 10 linhas [{operacao, ativo}] no fim de 'cabos' ou 'outros'. Guarda a versão anterior (desfazer)."""
            return _chamar(lambda: nucleo.adicionar_linhas(sessao(projeto), obra, tabela, linhas, fonte=fonte))

        @app.tool(annotations=escrita)
        def ler_desenho_no_plugin(arquivo: str, nome: str = None, cercas: bool = True, cadsuite: bool = False, combinada: bool = False,
                                  por_tracado: bool = False, projeto: str = None) -> dict:
            """Lê um DWG/DXF deste computador com o LEITOR DO PLUGIN do nanoCAD (Pernambuco: identificador de cercas, CADSUITE…) e cria uma obra
            nova com Cabos, Demais Ativos e vínculos. Exige o nanoCAD aberto com o plugin conectado (mesmo usuário); o plugin abre o desenho sozinho.
            Espera até ~50 s; se ainda estiver lendo, use ver_pedido_plugin."""
            return _chamar(lambda: nucleo.ler_desenho_no_plugin(sessao(projeto), arquivo, nome, cercas, cadsuite, combinada, por_tracado))

        @app.tool(annotations=leitura)
        def ver_pedido_plugin(pedido: int, projeto: str = None) -> dict:
            """Situação de um pedido de leitura ao plugin (pendente, lendo, concluido com a obra criada, ou erro com a mensagem)."""
            return _chamar(lambda: nucleo.ver_pedido_plugin(sessao(projeto), pedido))

        @app.tool(annotations=escrita)
        def vincular(obra: str, cabo: str, estruturas: list[str], modo: str = "substituir", projeto: str = None) -> dict:
            """Liga o cabo C<n> às estruturas O<n>/O<n>.<k> (modo substituir | acrescentar) ou desliga (remover). Um vão liga nas estruturas dos 2 postes das pontas."""
            return _chamar(lambda: nucleo.vincular(sessao(projeto), obra, cabo, estruturas, modo, fonte=fonte))

        @app.tool(annotations=escrita)
        def vincular_automaticamente(obra: str, projeto: str = None) -> dict:
            """Vínculo automático do projeto pela geometria do desenho (obra vinda do plugin/Leitor), só nos cabos ainda sem vínculo."""
            return _chamar(lambda: nucleo.vincular_automaticamente(sessao(projeto), obra, fonte=fonte))

        @app.tool(annotations=escrita)
        def editar_linhas(obra: str, edicoes: list[dict], projeto: str = None) -> dict:
            """Várias edições numa chamada só (bem mais rápido que editar_linha repetido): edicoes = [{"id_linha": "C13", "ativo": "...", "operacao": "I"}].
            Até 60; um passo de desfazer."""
            return _chamar(lambda: nucleo.editar_linhas(sessao(projeto), obra, edicoes, fonte=fonte))

        @app.tool(annotations=escrita)
        def vincular_varios(obra: str, vinculos: list[dict], projeto: str = None) -> dict:
            """Vários vínculos numa chamada só: vinculos = [{"cabo": "C13", "estruturas": ["O8", "O101"], "modo": "substituir"}]. Até 60; um passo de desfazer.
            Prefira esta a vincular repetido."""
            return _chamar(lambda: nucleo.vincular_varios(sessao(projeto), obra, vinculos, fonte=fonte))

        @app.tool(annotations=escrita)
        def editar_linha(obra: str, id_linha: str, ativo: str = None, operacao: str = None, projeto: str = None) -> dict:
            """Troca o ativo e/ou a operação de uma linha (C<n>/O<n>). Devolve o antes e o depois."""
            return _chamar(lambda: nucleo.editar_linha(sessao(projeto), obra, id_linha, ativo, operacao, fonte=fonte))

        @app.tool(annotations=apaga)
        def remover_linhas(obra: str, ids: list[str], projeto: str = None) -> dict:
            """Remove até 10 linhas (C<n>/O<n>). Os ids seguintes mudam: abra a obra de novo antes de outra edição."""
            return _chamar(lambda: nucleo.remover_linhas(sessao(projeto), obra, ids, fonte=fonte))

        @app.tool(annotations=escrita)
        def lancar_cava(obra: str, municipio: str = None, projeto: str = None) -> dict:
            """Escreve ou atualiza a linha da cava em rocha (ex.: 4-CAVA_ROCHA) em Demais Ativos, pela conta da ICP."""
            return _chamar(lambda: nucleo.lancar_cava(sessao(projeto), obra, municipio, fonte=fonte))

        @app.tool(annotations=apaga)
        def desfazer(obra: str, projeto: str = None) -> dict:
            """Volta a obra para antes da última alteração feita pelo agente."""
            return _chamar(lambda: nucleo.desfazer(sessao(projeto), obra, fonte=fonte))

        @app.tool(annotations=apaga)
        def publicar_mudanca_base(nome: str, assinatura: str, linhas: list[dict] = None, acrescentar: list[dict] = None, remover: list[dict] = None,
                                  renomear_de: str = None, projeto: str = None) -> dict:
            """(Admin) Grava na base OFICIAL do projeto a mudança vista na prévia. SÓ depois que o usuário aprovar a prévia, com os MESMOS
            `acrescentar`/`remover` (ou as mesmas `linhas`) e a assinatura dela."""
            def fazer():
                s = sessao(projeto)
                ls = linhas if linhas else nucleo.linhas_com_ajuste(s, nome, acrescentar, remover, fonte=fonte)
                return nucleo.publicar_mudanca_base(s, nome, ls, assinatura, renomear_de, fonte=fonte)
            return _chamar(fazer)

        @app.tool(annotations=apaga)
        def desfazer_mudanca_base(nome: str, projeto: str = None) -> dict:
            """(Admin) Volta o ativo à versão anterior à última publicação (chamar de novo refaz)."""
            return _chamar(lambda: nucleo.desfazer_mudanca_base(sessao(projeto), nome, fonte=fonte))

        @app.tool(annotations=apaga)
        def publicar_regra_vinculo(acao: str, assinatura: str, numero: int = None, regra: dict = None, projeto: str = None) -> dict:
            """(Admin) Grava a mudança da prévia na vinculação do projeto. SÓ depois que o usuário aprovar, com a mesma acao/numero/regra e a assinatura."""
            return _chamar(lambda: nucleo.publicar_regra_vinculo(sessao(projeto), acao, assinatura, numero, regra, fonte=fonte))

        @app.tool(annotations=apaga)
        def desfazer_regra_vinculo(projeto: str = None) -> dict:
            """(Admin) Volta a vinculação do projeto à versão anterior à última publicação pelo agente (de novo, refaz)."""
            return _chamar(lambda: nucleo.desfazer_regra_vinculo(sessao(projeto), fonte=fonte))

        @app.tool(annotations=escrita)
        def exportar(obra: str, pasta: str, caminho_icp: str = None, municipio: str = None, nota: str = None, projeto: str = None) -> dict:
            """Grava numa pasta deste computador o relatório de orçamento (.xlsx) e, com caminho_icp, a ICP preenchida (.xlsb). Não envia nada."""
            return _chamar(lambda: nucleo.exportar(sessao(projeto), obra, pasta, caminho_icp, municipio, nota, fonte=fonte))

    @app.prompt()
    def orcar_obra(obra: str, municipio: str = "", caminho_icp: str = "", pasta: str = "") -> str:
        """Roteiro completo do agente para orçar uma obra (etapa 3)."""
        return PROMPT_ORCAR.format(obra=obra, municipio=municipio or "o dos dados do projeto", caminho_icp=caminho_icp or "a informada pelo usuário",
                                   pasta=pasta or "a informada pelo usuário")

    return app
