// Plugin/Comandos.cs — comandos do plugin no nanoCAD. Tudo que mexe no desenho passa por aqui (contexto de comando).
//   ORCACORE / OC tela inicial: Construir do zero / Ler projeto / Continuar obra salva
//   ORC_LER        lê o desenho inteiro pelas regras (layer + cor)       ORC_RELER     o mesmo, do zero (descarta ajustes)
//   ORC_ATUALIZAR  relê mantendo os ajustes                              ORC_CONTINUAR abre a obra salva (DWG / .obra.json)
//   ORC_CONSTRUIR  obra vazia para montar à mão                          ORC_POSTE / ORC_VAO  apontar poste/vão + anotação
//   ORC_VINCULAR   refaz os vínculos automáticos                         ORC_EDITAR    pop-up do vão/poste (número ou clique)
//   ORC_VINCULOS   tabela de vínculos                                    ORC_ATIVOS    ativos com parâmetros
//   ORC_SALVAR     grava no DWG e em <desenho>.obra.json                 ORC_PAINEL    reabre o painel
//   ORC_MARCAS     liga/desliga números e vínculos na tela               ORC_ZOOM      localiza um elemento
//   ORC_REGRAS     recarrega as regras (pasta "regras" ao lado da DLL)   ORC_AJUDA     esta lista
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using HostMgd.ApplicationServices;
using HostMgd.EditorInput;
using OrcamentoNanoCAD.Nucleo;
using OrcamentoNanoCAD.UI;
using Teigha.DatabaseServices;
using Teigha.Geometry;
using Teigha.Runtime;
using Application = HostMgd.ApplicationServices.Application;

namespace OrcamentoNanoCAD
{
    public partial class Comandos
    {
        // ── utilidades ──
        private static Sessao Sessao() { return Aplicacao.Sessao(Aplicacao.Doc(), true); }

        private static void Rodar(string nome, Action<Sessao> acao)
        {
            Sessao s = null;
            Aplicacao.Log("comando " + nome);
            try
            {
                s = Sessao();
                if (s == null) return;
                acao(s);
            }
            catch (System.Exception e)
            {
                Aplicacao.Log("[" + nome + "] " + e);
                Aplicacao.Msg("[" + nome + "] erro: " + e.Message + " (detalhes em " + Aplicacao.ArquivoLog + ")");
            }
        }

        private static bool PrecisaObra(Sessao s)
        {
            if (s.Obra != null) return true;
            Aplicacao.Msg("Nenhuma obra aberta neste desenho. Use ORCACORE (ou ORC_LER / ORC_CONSTRUIR / ORC_CONTINUAR).");
            return false;
        }

        private static bool Confirmar(Editor ed, string pergunta)
        {
            PromptKeywordOptions o = new PromptKeywordOptions("\n" + pergunta + " [Sim/Não]", "Sim Não");
            o.Keywords.Default = "Não";
            o.AllowNone = true;
            PromptResult r = ed.GetKeywords(o);
            return r.Status == PromptStatus.OK && r.StringResult == "Sim";
        }

        private static void Mudou(Sessao s, bool modificou)
        {
            if (modificou) s.Modificada = true;
            s.Revisao++;                      // o Sincronizador confere de novo com a base da aplicação
            s.Atualizar();
        }

        private static string Agora() { return DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture); }

        // ── início ──
        [CommandMethod("OC")]
        public void AtalhoOrcacore() { Orcacore(); }

        [CommandMethod("ORCAMENTO")]
        public void Orcamento() { Orcacore(); }

        [CommandMethod("ORCACORE")]
        public void Orcacore()
        {
            Rodar("ORCACORE", s =>
            {
                PersistenciaDwg.ObraSalva salva = PersistenciaDwg.Procurar(s);
                using (TelaInicio t = new TelaInicio(s, salva))
                {
                    if (Application.ShowModalDialog(t) != DialogResult.OK || t.Escolha == Escolha.Nada) return;
                    if (t.Escolha == Escolha.Intercambio) { AbrirIntercambio(); return; }
                    if (t.Escolha == Escolha.Painel) { PainelObra.Abrir(s); return; }
                    if (t.Escolha == Escolha.Continuar) { Continuar(s, salva); return; }
                    RegrasProjeto regras = RegrasFrescas(t.Regras, t.Projeto);
                    if (regras == null) return;
                    if (t.Escolha == Escolha.Leitura) { ConfigurarLeitura(s, regras); return; }
                    if (t.Escolha == Escolha.Ler) Ler(s, false, regras.Codigo, null, regras, t.LerCadSuite, t.LerCombinada, t.IdentificarCerca, t.LerPorTracado);
                    else if (t.Escolha == Escolha.Construir) { s.Regras = regras; Construir(s, regras.Codigo); }
                }
            });
        }

        private static RegrasProjeto RegrasFrescas(RegrasProjeto escolhidas, string codigo)
        {
            RegrasProjeto baixadas = null;
            Func<string, RegrasProjeto> baixar = null;
            if (Conexao.Logado)
                baixar = projeto =>
                {
                    try { return baixadas = Conexao.BaixarRegras(projeto); }
                    catch (ErroAplicacao e)
                    {
                        Aplicacao.Msg("Não deu para baixar as regras do projeto " + projeto + ": " + e.Message);
                        return null;
                    }
                };

            RegrasProjeto r = CatalogoRegras.Resolver(codigo, escolhidas, baixar, Aplicacao.RegrasParaEscolher);
            if (r == null)
                Aplicacao.Msg("Regras indisponíveis para o projeto " + codigo + ". Conecte ao OrçaCore ou carregue o pacote desse projeto.");
            else if (r == baixadas)
                Aplicacao.Msg("Regras do projeto " + r.Nome + " baixadas da aplicação" + (r.LeituraDaAplicacao ? " (com a configuração de leitura do projeto)." : "."));
            else if (r.DaAplicacao)
                Aplicacao.Msg("Usando a última cópia das regras da aplicação para " + r.Nome + ".");
            else if (r.Codigo == CatalogoRegras.Paraiba && r.Origem == "embutida")
                Aplicacao.Msg("Usando as regras de fábrica de Paraíba (027). Conecte ao OrçaCore para carregar as regras salvas do projeto.");
            return r;
        }

        private static JObj LerComMotorDxf(Sessao s, string codigo, out string nomeFonte, IList<Ponto> regiao = null)
        {
            nomeFonte = Path.ChangeExtension(Path.GetFileName(s.Arquivo), ".dxf");
            if (string.IsNullOrEmpty(nomeFonte)) nomeFonte = "Desenho.dxf";
            if (string.IsNullOrEmpty(codigo) || !Conexao.Logado)
            {
                Aplicacao.Msg("Para ler com o mesmo motor do DXF, entre pelo ORC_CONECTAR e selecione o projeto cadastrado.");
                return null;
            }

            string nome = nomeFonte;
            try
            {
                return FonteDxfAtiva.Usar(s.Arquivo, DxfDoDesenho.ArquivoAtual, caminho => DxfDoDesenho.Exportar(s.Doc.Database, caminho),
                    (caminho, temporario) =>
                    {
                        string origem = temporario ? "desenho ativo → DXF temporário" : "DXF original";
                        Aplicacao.Msg("Lendo " + nome + " (" + origem + ") com o motor DXF do OrçaCore (projeto " + codigo + ")…");
                        return Conexao.Cliente.LerDxf(codigo, caminho, regiao);
                    },
                    erro => Aplicacao.Log("Limpeza do DXF temporário: " + erro.Message));
            }
            catch (ErroAplicacao erro)
            {
                Aplicacao.Msg(erro.Status == 404
                    ? "Leitura DXF indisponível. Confira o projeto e a versão do OrçaCore conectado."
                    : "Não foi possível usar o motor DXF: " + erro.Message);
                return null;
            }
        }

        private static Obra MontarLeituraDxf(Sessao s, RegrasProjeto regras, JObj leitura, JObj associacoes,
            out DesenhoBruto bruto, out Desenho desenho, out List<TextoLido> textos, bool identificarCerca = false)
        {
            bruto = new DesenhoBruto { Arquivo = s.Arquivo };
            try
            {
                bruto = ExtratorDesenho.Ler(s.Doc, cadsuite: regras.Codigo == "081", conferirVisibilidade: regras.Codigo == "081");
                desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
                textos = LeitorProjeto.TextosDoDxf(leitura, desenho);
                if (regras.Codigo == "081") textos = LeituraPernambuco.Preparar(bruto, desenho, regras, textos, identificarCerca: identificarCerca);
                Obra resultado = LeitorProjeto.Ler(desenho, regras, associacoes, textos);
                resultado.IdentificarCerca = regras.Codigo == "081" && identificarCerca;
                if (regras.Codigo == "081") LeituraPernambuco.Consolidar(resultado, regras);
                return resultado;
            }
            catch (System.Exception erro)
            {
                Aplicacao.Log("Geometria da leitura DXF: " + erro);
                Aplicacao.Msg("A geometria do desenho não pôde ser associada. As linhas do Leitor DXF serão mantidas.");
                bruto.Avisos.Add("Geometria não associada: " + erro.Message);
                desenho = new Desenho { Arquivo = s.Arquivo };
                textos = LeitorProjeto.TextosDoDxf(leitura, desenho);
                if (regras.Codigo == "081") textos = LeituraPernambuco.Preparar(bruto, desenho, regras, textos, identificarCerca: identificarCerca);
                Obra resultado = LeitorProjeto.Ler(desenho, regras, associacoes, textos);
                resultado.IdentificarCerca = regras.Codigo == "081" && identificarCerca;
                if (regras.Codigo == "081") LeituraPernambuco.Consolidar(resultado, regras);
                return resultado;
            }
        }

        private static void Ler(Sessao s, bool manterAjustes, string projeto, JObj escolhas = null, RegrasProjeto selecionadas = null,
            bool? cadsuite = null, bool? combinado = null, bool? identificarCerca = null, bool? porTracado = null)
        {
            string codigo = projeto ?? (s.Obra != null && !string.IsNullOrEmpty(s.Obra.Projeto) ? s.Obra.Projeto : s.Regras.Codigo);
            RegrasProjeto regras = selecionadas ?? s.Regras;
            if (regras.Codigo != codigo) regras = RegrasFrescas(regras, codigo);
            if (regras == null) return;
            Obra antiga = s.Obra;
            bool normalizarCercas = codigo == "081" && (identificarCerca ?? (antiga != null && antiga.IdentificarCerca));
            bool estruturada = cadsuite ?? (antiga != null && antiga.LeituraCadSuite);
            bool hibrida = estruturada && codigo == "081" && (combinado ?? (antiga != null && antiga.LeituraCombinada));
            bool conferirTracado = hibrida && (porTracado ?? (antiga != null && antiga.LeituraPorTracado));
            JObj associacoes = escolhas ?? (manterAjustes && antiga != null ? antiga.Associacoes : null);
            DesenhoBruto bruto;
            Desenho d;
            List<TextoLido> textos;
            Obra nova;
            if (estruturada)
            {
                bruto = ExtratorDesenho.Ler(s.Doc, true, codigo == "081", conferirTracado);
                d = MontadorDesenho.Montar(bruto, regras.Leitura);
                string fonte = null;
                JObj leitura = hibrida ? LerComMotorDxf(s, codigo, out fonte) : null;
                if (hibrida && leitura == null) return;
                textos = hibrida ? LeitorProjeto.TextosDoDxf(leitura, d) : null;
                nova = LeituraCadSuite.Ler(bruto, d, regras, associacoes, textos, normalizarCercas, conferirTracado);
                if (hibrida)
                {
                    nova.FonteDxf = fonte;
                    nova.HashLeitor = leitura.Str("regras_leitor");
                    Aplicacao.Msg(conferirTracado ? "Pernambuco (081) · CADSUITE, Leitor DXF, cor e tipo de linha."
                        : "Pernambuco (081) · identificação CADSUITE e conferência pelo Leitor DXF do OrçaCore.");
                }
                s.MarcasVisiveis = true;
                Aplicacao.Msg("Leitura CADSUITE (XData) · complemento e vínculo pelas regras locais de " + regras.Nome + ".");
                if (!bruto.Entidades.Any(e => e.CadSuite != null))
                    Aplicacao.Msg("Nenhum XData CADSUITE encontrado. Foram usadas as regras do projeto para o desenho inteiro.");
            }
            else
            {
                string fonte;
                JObj leitura = LerComMotorDxf(s, codigo, out fonte);
                if (leitura == null) return;
                nova = MontarLeituraDxf(s, regras, leitura, associacoes, out bruto, out d, out textos, normalizarCercas);
                nova.FonteDxf = fonte;
                nova.HashLeitor = leitura.Str("regras_leitor");
                Aplicacao.Msg("Leitura DXF do OrçaCore · projeto " + codigo + " · regras " + nova.HashLeitor
                              + " · " + textos.Count + " anotações processadas.");
            }
            s.Regras = regras;
            s.UltimoBruto = bruto;
            s.UltimoDesenho = d;
            nova.Projeto = codigo;
            if (nova.RevisaoEmPontos) s.MarcasVisiveis = true;
            if (manterAjustes && antiga != null)
            {
                nova.NumeroObra = antiga.NumeroObra;
                nova.Nome = antiga.Nome;
                Construtor.ReaplicarAjustes(nova, antiga, s.Regras);
                nova.SalvoEm = antiga.SalvoEm;
                nova.SemRegras = antiga.SemRegras;
                nova.PontosMapa.AddRange(antiga.PontosMapa);
                nova.CabosMapa.AddRange(antiga.CabosMapa);
            }
            s.Obra = nova;
            Aplicacao.Msg("ORC_LER " + Relatorios.Resumo(nova) + " (" + d.Textos.Count + " textos, " + d.Postes.Count + " postes no desenho, " + d.Linhas.Count
                          + " linhas; " + nova.Ignorados.Count + " textos ignorados pelas regras)");
            foreach (string sug in Diagnostico.SugestoesDeRede(d, nova, s.Regras.Leitura).Concat(Diagnostico.SugestoesDeBlocos(bruto, nova, s.Regras.Leitura)))
                Aplicacao.Msg("💡 " + sug);
            if (d.Postes.Count == 0 || nova.Vaos.Count == 0)
                Aplicacao.Msg("⚠ " + (d.Postes.Count == 0 ? "Nenhum bloco de poste achado. " : "") + (nova.Vaos.Count == 0 ? "Nenhuma rede achada. " : "")
                              + "Confira em ⚙ Leitura (ORC_LEITURA) as layers da rede e o nome do bloco de poste deste desenho; ORC_DIAGNOSTICO mostra o que foi lido.");
            foreach (string a in bruto.Avisos.Take(5)) Aplicacao.Log("leitura: " + a);
            Mudou(s, true);
            PainelObra.Abrir(s);
        }

        private static void Construir(Sessao s, string projeto)
        {
            s.Obra = Construtor.NovaObra(s.Doc.Name, s.Regras);
            s.UltimaRegiao = null;
            s.LoteAnotacoes = s.ConteudoAnotacoes = null;
            if (!string.IsNullOrEmpty(projeto)) s.Obra.Projeto = projeto;
            Mudou(s, true);
            PainelObra.Abrir(s);
            EscolherModoManual(s, true);                                  // TASK-038: regras de um projeto ou sem regras
            Aplicacao.Msg("Montar manualmente: selecione postes (ORC_PONTO_MAPA) e cabos (ORC_CABO_MAPA) no painel, ou leia por região.");
        }

        private static void Continuar(Sessao s, PersistenciaDwg.ObraSalva salva)
        {
            if (salva == null) { Aplicacao.Msg("Não há obra salva neste desenho."); return; }
            JObj env = Json.Ler(salva.Json) as JObj ?? new JObj();
            string codigo = (env.Str("projeto") ?? "").Trim();
            string nome = (env.Obj("cad") ?? new JObj()).Str("regras");
            RegrasProjeto escolhidas = Aplicacao.RegrasParaEscolher().FirstOrDefault(x => x.Nome == nome
                && (codigo.Length == 0 || x.Codigo == codigo));
            if (codigo.Length == 0 && escolhidas != null) codigo = escolhidas.Codigo;
            RegrasProjeto r = RegrasFrescas(escolhidas, codigo);
            if (r == null) return;
            Obra o = ObraArquivo.Ler(salva.Json, r);
            s.Regras = r;
            s.Obra = o;
            s.Modificada = false;
            Aplicacao.Msg("Obra salva aberta (" + salva.Onde + "): " + Relatorios.Resumo(o));
            Mudou(s, false);
            PainelObra.Abrir(s);
        }

        [CommandMethod("ORC_LER")]
        public void CmdLer() { Rodar("ORC_LER", s => Ler(s, false, null)); }

        /// <summary>TASK-323: lê o pedido do agente do OrçaCore (aberto por AgentePedidos) e devolve a obra lida.</summary>
        [CommandMethod("ORC_AGENTE_LER")]
        public void CmdAgenteLer()
        {
            PedidoAgente p = AgentePedidos.EmLeitura();
            if (p == null) { Aplicacao.Msg("Nenhum pedido do agente para ler."); return; }
            JObj resposta = null;
            Rodar("ORC_AGENTE_LER", s =>
            {
                Obra antiga = s.Obra;
                Ler(s, false, p.Projeto, cadsuite: p.CadSuite, combinado: p.Combinada, identificarCerca: p.Cercas, porTracado: p.PorTracado);
                if (s.Obra == null || ReferenceEquals(s.Obra, antiga) || s.Obra.Projeto != p.Projeto)
                {
                    resposta = PedidoAgente.Resposta(false, "A leitura não terminou no nanoCAD (veja a linha de comando: regras, conexão ou DXF).");
                    return;
                }
                if (!string.IsNullOrEmpty(p.Nome)) s.Obra.Nome = p.Nome;
                resposta = PedidoAgente.Resposta(true, "Lido pelo plugin " + ObraArquivo.VersaoPlugin, ObraArquivo.Envelope(s.Obra, DateTime.UtcNow),
                    Relatorios.Resumo(s.Obra));
            });
            AgentePedidos.Terminar(p, resposta ?? PedidoAgente.Resposta(false, "Erro na leitura do plugin (detalhes no log do plugin)."));
        }

        [CommandMethod("ORC_LER_CADSUITE")]
        public void CmdLerCadSuite()
        {
            Rodar("ORC_LER_CADSUITE", s =>
            {
                if (s.Obra != null && s.Modificada && !Confirmar(s.Doc.Editor, "Substituir a leitura e descartar as mudanças não salvas?")) return;
                Ler(s, false, null, cadsuite: true, combinado: false);
            });
        }

        [CommandMethod("ORC_RELER")]
        public void CmdReler()
        {
            Rodar("ORC_RELER", s =>
            {
                if (s.Obra != null && (s.Modificada || s.Obra.Conferidos.Count > 0 || s.Obra.Associacoes.Count > 0 || s.Obra.Elementos.Any(e => e.OperacaoAjustada || e.Manual || e.Excluido || e.AtivoEditado)) && !Confirmar(s.Doc.Editor, "Reler do zero descarta os ajustes feitos. Continuar?")) return;
                Ler(s, false, null);
            });
        }

        [CommandMethod("ORC_ATUALIZAR")]
        public void CmdAtualizar() { Rodar("ORC_ATUALIZAR", s => Ler(s, true, null)); }

        [CommandMethod("ORC_CONTINUAR")]
        public void CmdContinuar() { Rodar("ORC_CONTINUAR", s => Continuar(s, PersistenciaDwg.Procurar(s))); }

        [CommandMethod("ORC_CONSTRUIR")]
        public void CmdConstruir() { Rodar("ORC_CONSTRUIR", s => Construir(s, null)); }

        [CommandMethod("ORC_PAINEL")]
        public void CmdPainel() { Rodar("ORC_PAINEL", s => { if (PrecisaObra(s)) PainelObra.Abrir(s); }); }

        // ── construir do zero ──
        /// <summary>Entidades → desenho montado com a configuração de leitura das regras (textos já com cor e parágrafos).</summary>
        private static Desenho Montar(Sessao s, IEnumerable<ObjectId> ids)
        {
            DesenhoBruto b = ExtratorDesenho.LerSelecao(s.Doc, ids);
            foreach (string a in b.Avisos) Aplicacao.Log("seleção: " + a);
            return MontadorDesenho.Montar(b, s.Regras.Leitura);
        }

        private static List<TextoDesenho> SelecionarTextos(Sessao s, string mensagem)
        {
            Editor ed = s.Doc.Editor;
            PromptSelectionOptions o = new PromptSelectionOptions { MessageForAdding = mensagem };
            // TEXT, MTEXT e linha de chamada múltipla (MLEADER = "MULTILEADER" no filtro)
            SelectionFilter f = new SelectionFilter(new[] { new TypedValue((int)DxfCode.Start, "TEXT,MTEXT,MULTILEADER") });
            PromptSelectionResult r = ed.GetSelection(o, f);
            if (r.Status != PromptStatus.OK) return new List<TextoDesenho>();
            List<TextoDesenho> textos = Montar(s, r.Value.GetObjectIds()).Textos.Where(t => t.Tipo != "BLOCO" && t.Tipo != "BLOCO_DEF").ToList();
            Aplicacao.Msg(textos.Count == 0 ? "Nenhum texto selecionado." : "Anotação: " + string.Join(" / ", textos.Select(t => t.Texto).ToArray()));
            return textos;
        }

        /// <summary>TASK-021: todos os textos do desenho (para achar o comprimento perto do rótulo do cabo). Lido só quando falta o comprimento.</summary>
        private static List<TextoDesenho> TextosDoDesenho(Sessao s)
        {
            try
            {
                DesenhoBruto b = ExtratorDesenho.Ler(s.Doc);
                return MontadorDesenho.Montar(b, s.Regras.Leitura).Textos.Where(t => t.Tipo != "BLOCO" && t.Tipo != "BLOCO_DEF").ToList();
            }
            catch (System.Exception e) { Aplicacao.Log("textos do desenho: " + e.Message); return new List<TextoDesenho>(); }
        }

        private static bool PrepararConstrucao(Sessao s)
        {
            if (s.Obra == null) { s.Obra = Construtor.NovaObra(s.Doc.Name, s.Regras); PainelObra.Abrir(s); }
            else if (s.Obra.Modo != "construir") Aplicacao.Msg("Acrescentando à obra lida (os elementos novos ficam marcados como manuais).");
            return true;
        }

        [CommandMethod("ORC_REGRAS_MONTAGEM")]
        public void CmdRegrasMontagem()
        {
            Rodar("ORC_REGRAS_MONTAGEM", s =>
            {
                if (!PrecisaObra(s) || s.Obra.Modo != "construir" || s.Obra.Elementos.Any()) return;
                PromptResult r = s.Doc.Editor.GetString(new PromptStringOptions("\nCódigo do projeto para a montagem: ") { AllowSpaces = false });
                if (r.Status != PromptStatus.OK || string.IsNullOrEmpty((r.StringResult ?? "").Trim())) return;
                RegrasProjeto regras = RegrasFrescas(s.Regras, r.StringResult.Trim());
                if (regras == null) return;
                s.Regras = regras;
                s.Obra.Projeto = regras.Codigo;
                s.Obra.NomeRegras = regras.Nome;
                Mudou(s, true);
            });
        }

        [CommandMethod("ORC_SELECIONAR_CABOS")]
        public void CmdSelecionarCabos()
        {
            Rodar("ORC_SELECIONAR_CABOS", s =>
            {
                if (!PrecisaObra(s) || s.Obra.Modo != "construir" || s.EnviandoAnotacoes) return;
                var textos = SelecionarTextos(s, "\nSelecione as linhas de cabo e pressione Enter: ");
                var cabos = MontagemManual.CabosSelecionados(textos, s.Regras, () => TextosDoDesenho(s));
                foreach (TextoLido tl in cabos)
                {
                    if (s.Obra.Avulsos.Any(a => a.Entidade == "CABO" && a.TextoHandle == tl.T.Handle &&
                            a.ParteTexto == tl.T.Parte && a.TextoOriginal == tl.T.Texto)) continue;
                    Avulso avulso = Construtor.NovaLinha(s.Obra, true, tl.R.Ativo, tl.R.Operacao, s.Regras);
                    LeitorProjeto.Anotar(avulso, tl);
                }
                Mudou(s, true);
            });
        }

        [CommandMethod("ORC_REGIAO")]
        public void CmdRegiao()
        {
            Rodar("ORC_REGIAO", s =>
            {
                if (!PrecisaObra(s) || (s.Obra.Modo != "construir" && !s.Obra.RevisaoEmPontos) || s.EnviandoAnotacoes) return;
                var vertices = new List<Ponto>();
                var contorno = new Marcas();
                try
                {
                    Editor ed = s.Doc.Editor;
                    while (vertices.Count < 64)
                    {
                        var op = new PromptPointOptions("\nClique no vértice da região (Enter = concluir, Esc = cancelar): ") { AllowNone = true };
                        PromptPointResult r = ed.GetPoint(op);
                        if (r.Status == PromptStatus.None) break;
                        if (r.Status != PromptStatus.OK) return;
                        Point3d v = r.Value.TransformBy(ed.CurrentUserCoordinateSystem);
                        if (vertices.Count > 0 && vertices[vertices.Count - 1].Dist(new Ponto(v.X, v.Y)) <= 1e-8) continue;
                        vertices.Add(new Ponto(v.X, v.Y));
                        contorno.ContornoRegiao(vertices, Math.Max(0.01, s.Obra.AlturaTexto / 4.0));
                    }
                    if (vertices.Count > 3 && vertices[0].Dist(vertices[vertices.Count - 1]) <= 1e-8)
                        vertices.RemoveAt(vertices.Count - 1);
                    double area = 0;
                    if (vertices.Count >= 3)
                    {
                        Ponto origem = vertices[0];
                        for (int i = 1; i + 1 < vertices.Count; i++)
                            area += (vertices[i].X - origem.X) * (vertices[i + 1].Y - origem.Y) -
                                    (vertices[i].Y - origem.Y) * (vertices[i + 1].X - origem.X);
                    }
                    if (vertices.Count < 3 || Math.Abs(area) <= 1e-8)
                    {
                        Aplicacao.Msg("Escolha pelo menos três vértices que formem uma região.");
                        return;
                    }
                    string fonte;
                    JObj leitura = LerComMotorDxf(s, s.Obra.Projeto, out fonte, vertices);
                    if (leitura == null) return;
                    bool conferirTracado = s.Obra.LeituraPorTracado;
                    DesenhoBruto bruto = ExtratorDesenho.Ler(s.Doc, cadsuite: s.Obra.RevisaoEmPontos,
                        conferirVisibilidade: s.Obra.RevisaoEmPontos, tiposDeLinha: conferirTracado);
                    Desenho desenho = MontadorDesenho.Montar(bruto, s.Regras.Leitura);
                    MontagemManual.Recortar(desenho, vertices, s.Regras.Leitura);
                    List<TextoLido> textos = LeitorProjeto.TextosDoDxf(leitura, desenho);
                    if (conferirTracado) LeituraTracadoPernambuco.ConfigurarRede(desenho, s.Regras.Leitura);
                    if (s.Obra.RevisaoEmPontos) textos = LeituraPernambuco.Preparar(bruto, desenho, s.Regras, textos,
                        identificarCerca: s.Obra.IdentificarCerca, porTracado: conferirTracado);
                    Obra lote = LeitorProjeto.Ler(desenho, s.Regras, null, textos, true);
                    if (conferirTracado) LeituraTracadoPernambuco.Conferir(lote, bruto, desenho);
                    if (s.Obra.RevisaoEmPontos) LeituraPernambuco.Consolidar(lote, s.Regras);
                    MontagemManual.Incorporar(s.Obra, lote, s.Regras);
                    Aplicacao.Msg("Região lida com as regras de " + s.Regras.Nome + " · " + textos.Count + " textos para revisão.");
                    s.UltimaRegiao = vertices;
                    Mudou(s, true);
                }
                finally { contorno.Limpar(); s.Atualizar(); }
            });
        }

        [CommandMethod("ORC_LIMPAR_MONTAGEM")]
        public void CmdLimparMontagem()
        {
            Rodar("ORC_LIMPAR_MONTAGEM", s =>
            {
                if (!PrecisaObra(s) || (s.Obra.Modo != "construir" && !s.Obra.RevisaoEmPontos) || s.EnviandoAnotacoes) return;
                if ((s.Obra.Elementos.Any() || s.Obra.PontosMapa.Count > 0 || s.Obra.CabosMapa.Count > 0) && !Confirmar(s.Doc.Editor, "Limpar a montagem deste desenho?")) return;
                Obra anterior = s.Obra;
                s.Obra = Construtor.NovaObra(s.Doc.Name, s.Regras);
                s.Obra.Projeto = anterior.Projeto;
                s.Obra.Nome = anterior.Nome;
                s.Obra.NumeroObra = anterior.NumeroObra;
                s.Obra.SemRegras = anterior.SemRegras;
                s.Obra.IdentificarCerca = anterior.IdentificarCerca;
                s.Obra.Modo = anterior.Modo;
                s.Obra.LeituraCadSuite = anterior.LeituraCadSuite;
                s.Obra.LeituraCombinada = anterior.LeituraCombinada;
                s.Obra.LeituraPorTracado = anterior.LeituraPorTracado;
                s.UltimoBruto = null;
                s.UltimoDesenho = null;
                s.UltimaRegiao = null;
                s.LoteAnotacoes = s.ConteudoAnotacoes = null;
                s.Destacar(null, null);
                Mudou(s, true);
                Aplicacao.Msg("Montagem limpa. Selecione uma região, um poste ou um vão para começar.");
            });
        }

        [CommandMethod("ORC_POSTE")]
        public void CmdPoste()
        {
            Rodar("ORC_POSTE", s =>
            {
                if (s.EnviandoAnotacoes) return;
                PrepararConstrucao(s);
                Editor ed = s.Doc.Editor;
                while (true)
                {
                    // o poste pode ser bloco OU círculo (projetos sem padrão); clicar direto num texto = poste só com a anotação
                    PromptEntityOptions o = new PromptEntityOptions("\nSelecione o POSTE — bloco ou círculo (Enter = sem símbolo, Esc = terminar): ");
                    o.AllowNone = true;
                    PromptEntityResult r = ed.GetEntity(o);
                    if (r.Status == PromptStatus.Cancel || r.Status == PromptStatus.Error) break;
                    PosteDesenho bloco = null;
                    List<TextoDesenho> textos = new List<TextoDesenho>();
                    if (r.Status == PromptStatus.OK)
                    {
                        DesenhoBruto b = ExtratorDesenho.LerSelecao(s.Doc, new[] { r.ObjectId });
                        EntidadeBruta e = b.Entidades.FirstOrDefault();
                        if (e != null && (e.Tipo == "INSERT" || e.Tipo == "CIRCLE"))
                            bloco = new PosteDesenho { Handle = e.Handle, X = e.X, Y = e.Y, Bloco = e.Tipo == "CIRCLE" ? "(círculo)" : (e.Bloco ?? ""), Layer = e.Layer };
                        else if (e != null && (e.Tipo == "TEXT" || e.Tipo == "MTEXT" || e.Tipo == "MLEADER"))
                            textos = MontadorDesenho.Montar(b, s.Regras.Leitura).Textos;
                        else { Aplicacao.Msg("Isso não é bloco, círculo nem texto. Tente de novo."); continue; }
                    }
                    if (textos.Count == 0) textos = SelecionarTextos(s, "\nSelecione a(s) anotação(ões) do poste e Enter: ");
                    if (bloco == null && textos.Count == 0) break;
                    Poste p = s.Obra.Modo == "construir" ? MontagemManual.AdicionarPoste(s.Obra, bloco, textos, s.Regras) :
                        Construtor.AdicionarPoste(s.Obra, bloco, textos, s.Regras);
                    Aplicacao.Msg(p.Numero + ": " + (p.TemAnotacao ? p.AtivoLido : "(sem anotação)") + " [" + p.Operacao + "]"
                                  + (p.Estado != Estados.Ok ? " — " + string.Join("; ", p.Mensagens.ToArray()) : ""));
                    Mudou(s, true);
                }
            });
        }

        private static int PedirPoste(Editor ed, string msg, Obra obra, Poste sugerido, out Poste escolhido)
        {
            escolhido = sugerido;
            PromptStringOptions o = new PromptStringOptions(msg + (sugerido != null ? " <" + sugerido.Numero + ">: " : " (Enter = sem poste): "));
            o.AllowSpaces = false;
            PromptResult r = ed.GetString(o);
            if (r.Status != PromptStatus.OK) return -1;
            string t = (r.StringResult ?? "").Trim().ToUpperInvariant();
            if (t.Length == 0) return 0;
            if (t == "-") { escolhido = null; return 0; }
            escolhido = obra.PostePorNumero(t.StartsWith("P") ? t : "P" + t);
            if (escolhido == null) { Aplicacao.Msg("Poste " + t + " não existe na obra."); return -1; }
            return 0;
        }

        [CommandMethod("ORC_VAO")]
        public void CmdVao()
        {
            Rodar("ORC_VAO", s =>
            {
                if (s.EnviandoAnotacoes) return;
                PrepararConstrucao(s);
                Editor ed = s.Doc.Editor;
                while (true)
                {
                    PromptEntityOptions o = new PromptEntityOptions("\nSelecione a LINHA do vão — linha ou polilinha (Esc/Enter = terminar): ");
                    o.AllowNone = true;
                    PromptEntityResult r = ed.GetEntity(o);
                    if (r.Status != PromptStatus.OK) break;
                    LinhaDesenho linha = Montar(s, new[] { r.ObjectId }).Linhas.FirstOrDefault(l => !l.Leader);
                    if (linha == null || linha.Pontos.Count < 2) { Aplicacao.Msg("Isso não é linha nem polilinha. Tente de novo."); continue; }
                    List<TextoDesenho> textos = SelecionarTextos(s, "\nSelecione a anotação do vão e Enter: ");
                    Poste a, b;
                    Construtor.SugerirPostes(s.Obra, linha.Pontos, 4 * s.Obra.AlturaTexto, out a, out b);
                    // o plugin sugere os postes das pontas; o usuário confirma (Enter) ou troca (número, ou "-" para nenhum)
                    if (PedirPoste(ed, "\nPoste da ponta A", s.Obra, a, out a) < 0) break;
                    if (PedirPoste(ed, "\nPoste da ponta B", s.Obra, b, out b) < 0) break;
                    if (s.Obra.Modo == "construir")
                    {
                        Vao v = MontagemManual.AdicionarVao(s.Obra, linha, textos, a, b, s.Regras, () => TextosDoDesenho(s));
                        Aplicacao.Msg(v.Numero + ": " + (v.TemAnotacao ? v.Ativo : "(sem anotação)") + " " + (v.PosteA ?? "—") + " → " + (v.PosteB ?? "—"));
                    }
                    else
                        foreach (Vao v in Construtor.AdicionarVaos(s.Obra, linha, textos, a, b, s.Regras, () => TextosDoDesenho(s)))      // TASK-030: um vão por cabo selecionado
                            Aplicacao.Msg(v.Numero + ": " + (v.TemAnotacao ? v.Ativo : "(sem anotação)") + " " + (v.PosteA ?? "—") + " → " + (v.PosteB ?? "—"));
                    Mudou(s, true);
                }
            });
        }

        [CommandMethod("ORC_VINCULAR")]
        public void CmdVincular()
        {
            Rodar("ORC_VINCULAR", s =>
            {
                if (!PrecisaObra(s)) return;
                Construtor.Recalcular(s.Obra, s.Regras);
                Aplicacao.Msg("Vínculos refeitos (os manuais foram mantidos). " + Relatorios.Resumo(s.Obra));
                Mudou(s, true);
            });
        }

        // ── localizar / pop-up ──
        private static Elemento PedirElemento(Sessao s, string prompt)
        {
            Editor ed = s.Doc.Editor;
            PromptStringOptions o = new PromptStringOptions("\n" + prompt + " (P1, V2…) ou Enter para clicar no desenho: ");
            o.AllowSpaces = false;
            PromptResult r = ed.GetString(o);
            if (r.Status != PromptStatus.OK && r.Status != PromptStatus.None) return null;
            string n = (r.StringResult ?? "").Trim().ToUpperInvariant();
            if (n.StartsWith("H:"))
            {
                // linha de "Ignorados"/diagnóstico: um texto pelo handle
                string hh = n.Substring(2);
                Elemento porH = s.Obra.PorHandle(hh);
                if (porH != null) return porH;
                TextoIgnorado t = s.Obra.Ignorados.FirstOrDefault(x => string.Equals(x.Handle, hh, StringComparison.OrdinalIgnoreCase));
                TextoDesenho td = t == null && s.UltimoDesenho != null ? s.UltimoDesenho.Textos.FirstOrDefault(x => string.Equals(x.Handle, hh, StringComparison.OrdinalIgnoreCase)) : null;
                if (t != null) ZoomPontos(s, new List<Ponto> { new Ponto(t.X, t.Y) });
                else if (td != null) ZoomPontos(s, new List<Ponto> { new Ponto(td.X, td.Y) });
                else Aplicacao.Msg("Texto " + hh + " não encontrado.");
                return null;
            }
            if (n.Length > 0)
            {
                Elemento e = s.Obra.Elementos.FirstOrDefault(x => string.Equals(x.Numero,n,StringComparison.OrdinalIgnoreCase));
                if (e == null) Aplicacao.Msg(n + " não existe na obra.");
                return e;
            }
            PromptEntityResult pe = ed.GetEntity("\nClique no poste, no vão ou na anotação: ");
            if (pe.Status != PromptStatus.OK) return null;
            string h;
            using (Transaction tr = s.Doc.Database.TransactionManager.StartTransaction())
            {
                h = tr.GetObject(pe.ObjectId, OpenMode.ForRead).Handle.ToString();
                tr.Commit();
            }
            // a mesma linha pode ter vários vãos: vale o trecho mais perto do clique
            Ponto clique = new Ponto(pe.PickedPoint.X, pe.PickedPoint.Y);
            Vao vao = s.Obra.Vaos.Where(v => v.LinhaHandle == h && v.Pontos.Count > 1)
                .OrderBy(v => Geometria.Projetar(clique, v.Pontos).Distancia).FirstOrDefault();
            Elemento el = (Elemento)vao ?? s.Obra.PorHandle(h);
            if (el == null) Aplicacao.Msg("Esse objeto não faz parte da obra.");
            return el;
        }

        private static void Zoom(Sessao s, Elemento e)
        {
            List<Ponto> pts = new List<Ponto>();
            Poste p = e as Poste;
            Vao v = e as Vao;
            if (p != null) pts.Add(p.Ponto);
            if (v != null) pts.AddRange(v.Pontos);
            if (e.TextoX.HasValue) pts.Add(new Ponto(e.TextoX.Value, e.TextoY.Value));
            if (e.GuiaUsada != null) pts.AddRange(e.GuiaUsada);
            if (pts.Count == 0) return;
            ZoomPontos(s, pts);
            s.Destacar(e, null);
        }

        private static void ZoomPontos(Sessao s, List<Ponto> pts)
        {
            double h = Math.Max(s.Obra != null ? s.Obra.AlturaTexto : 1, 1e-3);
            double minX = pts.Min(q => q.X), maxX = pts.Max(q => q.X), minY = pts.Min(q => q.Y), maxY = pts.Max(q => q.Y);
            double margem = h * 12;
            if (Compat.Tentar("zoom pela API", () => ZoomVista(s.Doc.Editor, minX - margem, minY - margem, maxX + margem, maxY + margem))) return;
            // sem a vista pela API (nanoCAD 5): o próprio comando ZOOM com janela
            System.Globalization.CultureInfo ci = System.Globalization.CultureInfo.InvariantCulture;
            s.Doc.SendStringToExecute("_.ZOOM _W " + (minX - margem).ToString(ci) + "," + (minY - margem).ToString(ci) + " "
                                      + (maxX + margem).ToString(ci) + "," + (maxY + margem).ToString(ci) + "\n", true, false, false);
        }

        private static void ZoomVista(Editor ed, double x1, double y1, double x2, double y2)
        {
            double minX = x1, minY = y1, maxX = x2, maxY = y2, margem = 0;
            ViewTableRecord vista = ed.GetCurrentView();
            double largura = maxX - minX + 2 * margem, altura = maxY - minY + 2 * margem;
            double razao = vista.Width / Math.Max(vista.Height, 1e-9);
            if (largura / altura > razao) altura = largura / razao; else largura = altura * razao;
            // 0.19.2: CenterPoint é em coordenadas da VISTA (DCS), medidas a partir do Target — depois de um PAN o Target já não é a origem do desenho e
            // o centro em coordenadas do desenho mandava a tela «para o meio do nada». O centro passa a ser o Target (WCS) e o CenterPoint zera.
            vista.Target = new Point3d((minX + maxX) / 2, (minY + maxY) / 2, vista.Target.Z);
            vista.CenterPoint = new Point2d(0, 0);
            vista.Width = largura;
            vista.Height = altura;
            ed.SetCurrentView(vista);
        }

        [CommandMethod("ORC_ZOOM")]
        public void CmdZoom()
        {
            Rodar("ORC_ZOOM", s =>
            {
                if (!PrecisaObra(s)) return;
                Elemento e = PedirElemento(s, "Localizar");
                if (e != null) Zoom(s, e);
            });
        }

        [CommandMethod("ORC_REASSOCIAR")]
        public void CmdReassociar()
        {
            Rodar("ORC_REASSOCIAR", s =>
            {
                if (!PrecisaObra(s)) return;
                Elemento origem = PedirElemento(s,"Anotação para reassociar");
                if (origem == null || origem.Candidatos.Count < 2) return;
                Elemento destino = PedirElemento(s,"Escolha o destino indicado no painel");
                if (destino == null) return;
                string alvo = Auditoria.Alvo(destino);
                if (!origem.Candidatos.Contains(alvo)) { Aplicacao.Msg("Escolha um dos candidatos da anotação."); return; }
                string chave = Auditoria.Origem(origem.TextoHandle,origem.ParteTexto,origem.TextoOriginal);
                JObj escolhas = new JObj();
                foreach (var kv in s.Obra.Associacoes) escolhas.Set(kv.Key,kv.Value);
                escolhas.Set(chave,alvo);
                Ler(s,true,null,escolhas);
            });
        }

        internal static void AplicarLote(Sessao s, List<Elemento> itens, string operacao, bool alterarLayer)
        {
            if (s.Doc != Aplicacao.Doc() || s.EnviandoAnotacoes || !s.Regras.Operacoes().Contains(operacao) ||
                itens.Any(e => s.Obra.PorNumero(e.Numero) != e || e.Bloqueada || e.EnviadaNaMontagem)) return;
            try
            {
                if (alterarLayer)
                {
                    string layer = s.Regras.LayerDaOperacao(operacao);
                    if (string.IsNullOrEmpty(layer)) return;
                    var db = s.Doc.Database;
                    using (var trava = s.Doc.LockDocument())
                    using (var tr = db.TransactionManager.StartTransaction())
                    {
                        foreach (string h in itens.Select(e => e.TextoHandle).Distinct())
                        {
                            var id = db.GetObjectId(false,new Handle(Convert.ToInt64(h,16)),0);
                            if (id.IsNull || id.IsErased) throw new InvalidOperationException("Texto ausente no desenho: " + h);
                            DefinirLayer(db,tr,id,layer);
                        }
                        tr.Commit();
                    }
                    foreach (Elemento e in itens) e.LayerAplicada = layer;
                }
                foreach (Elemento e in itens) e.Operacao = operacao;
                Construtor.Recalcular(s.Obra,s.Regras);
                Mudou(s,true);
            }
            catch (System.Exception ex) { Aplicacao.Msg("Falha no lote: " + ex.Message); }
        }

        [CommandMethod("ORC_EDITAR")]
        public void CmdEditar()
        {
            Rodar("ORC_EDITAR", s =>
            {
                if (!PrecisaObra(s) || s.EnviandoAnotacoes) return;
                Elemento e = PedirElemento(s, "Ajustar");
                if (e == null) return;
                EditarElemento(s, e);
            });
        }

        private static void EditarElemento(Sessao s, Elemento e)
        {
            if (e.Bloqueada || e.EnviadaNaMontagem)
            {
                Aplicacao.Msg("A anotação está bloqueada ou já foi enviada. Consulte o editor da montagem.");
                return;
            }
            Zoom(s, e);
            Poste p = e as Poste;
            if (s.Obra.RevisaoEmPontos && p != null && !p.Excluido)
            {
                EditarPontoLido(s, p);
                return;
            }
            Vao v = e as Vao;
            if (s.Obra.RevisaoEmPontos && v != null && !v.Excluido)
            {
                EditarVaoLido(s, v);
                return;
            }
            using (TelaElemento t = new TelaElemento(s.Obra, e, s.Regras, s.Obra.Modo == "construir" || e.Manual))
            {
                if (Application.ShowModalDialog(t) != DialogResult.OK || t.Acao == AcaoPopup.Nada) { s.Atualizar(); return; }
                AplicarPopup(s, e, t);
            }
        }

        private static void EditarPontoLido(Sessao s, Poste ponto, List<CampoMapa> adicionais = null)
        {
            Poste raiz = s.Obra.PostePorNumero(ponto.IrmaoDe ?? ponto.Numero) ?? ponto;
            var grupo = s.Obra.GrupoDoPoste(raiz).Where(p => !p.Excluido && p.TemAnotacao && !p.Bloqueada && !p.EnviadaNaMontagem).ToList();
            var campos = grupo.Select((p, i) => new CampoMapa { L = i + 1, Operacao = p.Operacao,
                Texto = p.AtivoLido, Origem = "leitura", Entidade = p.Entidade }).ToList();
            if (adicionais != null)
            {
                foreach (CampoMapa c in adicionais)
                {
                    if (campos.Any(x => x.Operacao == c.Operacao && x.Texto == c.Texto)) continue;
                    c.L = campos.Count + 1;
                    campos.Add(c);
                }
            }
            using (var t = new TelaCamposMapa("Ponto " + raiz.Numero + " · revisar anotações", false, campos, "", "",
                0, null, s.Regras.Nome, true, editarIdentificacao: false,
                verVinculos: () => RevisarVinculos(s, raiz.Numero, true)))
            {
                DialogResult acao = Application.ShowModalDialog(t);
                if (acao == DialogResult.OK || acao == DialogResult.Abort)
                {
                    LeituraPernambuco.EditarPonto(s.Obra, raiz, grupo, acao == DialogResult.OK ? t.Campos : new List<CampoMapa>(), s.Regras);
                    Mudou(s, true);
                }
                else s.Atualizar();
            }
        }

        private static void RevisarVinculos(Sessao s, string numero, bool poste)
        {
            var rede = new RedeRevisao(s.Obra, s.Regras);
            using (var tela = new TelaVinculosRede(rede, numero, poste))
            {
                if (Application.ShowModalDialog(tela) != DialogResult.OK || !tela.Aplicar(s.Obra.AjustesVinculo)) return;
                Mudou(s, true);
            }
        }

        private static void EditarVaoLido(Sessao s, Vao v)
        {
            var campos = new List<CampoMapa> { new CampoMapa { Texto = MapaManual.SemMetragem(v.AtivoLido),
                Operacao = v.Operacao, Entidade = "CABO", Origem = "leitura" } };
            string aviso = string.Join("\n", v.MensagensFixas.ToArray());
            using (var t = new TelaCamposMapa("Vão " + v.Numero + " · " + v.Tipo, true, campos, "", "",
                MapaManual.Comprimento(v.Pontos), v.Metros, aviso, true, v.MetrosLidos,
                verVinculos: () => RevisarVinculos(s, v.Numero, false)))
            {
                DialogResult acao = Application.ShowModalDialog(t);
                if (acao == DialogResult.Abort) Construtor.Excluir(s.Obra, v, s.Regras);
                else if (acao == DialogResult.OK) EditarCamposVao(s, v, t.Campos, t.Metros);
                else { s.Atualizar(); return; }
                Mudou(s, true);
            }
        }

        private static void EditarCamposVao(Sessao s, Vao original, List<CampoMapa> campos, double? metros)
        {
            for (int i = 0; i < campos.Count; i++)
            {
                CampoMapa campo = campos[i];
                Vao v = original;
                if (i > 0)
                {
                    string numero;
                    int ordem = 1;
                    string raiz = original.IrmaoDe ?? original.Numero;
                    do { numero = raiz + "." + ordem++; } while (s.Obra.PorNumero(numero) != null);
                    v = new Vao { Numero = numero, IrmaoDe = raiz, Manual = true, Tipo = original.Tipo,
                        LinhaHandle = original.LinhaHandle, Pontos = original.Pontos, Trecho = original.Trecho,
                        LinhaLayer = original.LinhaLayer, LinhaCor = original.LinhaCor, PosteA = original.PosteA,
                        PosteB = original.PosteB, Entidade = "CABO", OperacaoLida = campo.Operacao };
                    s.Obra.Vaos.Add(v);
                }
                double? comprimento = campo.Metros ?? metros;
                string ativo = comprimento.HasValue ? Anotacoes.ComMetros(campo.Texto, comprimento.Value) : campo.Texto;
                if (ativo != v.AtivoLido)
                {
                    if (!v.Manual && v.AtivoDoDesenho == null) v.AtivoDoDesenho = v.AtivoLido;
                    if (v.AtivoDoDesenho == ativo) v.AtivoDoDesenho = null;
                    Construtor.AplicarAtivo(v, ativo);
                }
                if (v.Operacao == "F" || campo.Operacao == "F") v.Congelada = campo.Operacao == "F";
                v.Operacao = campo.Operacao;
            }
            Construtor.Recalcular(s.Obra, s.Regras);
        }

        private static void AplicarPopup(Sessao s, Elemento e, TelaElemento t)
        {
            Vao v = e as Vao;
            Poste p = e as Poste;
            if (t.Acao == AcaoPopup.Excluir)
            {
                bool manual = e.Manual;
                Construtor.Excluir(s.Obra, e, s.Regras);
                Aplicacao.Msg(e.Numero + " excluído da obra (o desenho não foi alterado)."
                              + (manual ? "" : " Fica em Ignorados: duplo clique → Restaurar à obra."));
                Mudou(s, true);
                return;
            }
            if (t.Acao == AcaoPopup.Restaurar)
            {
                Construtor.Restaurar(s.Obra, e, s.Regras);
                Aplicacao.Msg(e.Numero + " voltou para a obra.");
                Mudou(s, true);
                return;
            }
            if (t.Acao == AcaoPopup.VoltarAoLido)
            {
                string opAntes = e.Operacao;
                Construtor.VoltarAoLido(s.Obra, e, s.Regras);
                if (opAntes != e.Operacao) TrocarLayerDoTexto(s, e, true);
                Mudou(s, true);
                return;
            }
            string antes = e.Operacao;
            if (t.AtivoNovo != null)
            {
                Construtor.TrocarAtivo(s.Obra, e, t.AtivoNovo, s.Regras);
                Aplicacao.Msg(e.Numero + ": ativo corrigido para " + e.AtivoLido + (e.AtivoEditado ? " (o desenho continua com " + e.AtivoDoDesenho + ")" : ""));
            }
            if (v != null)
            {
                Construtor.AjustarVao(s.Obra, v, t.Operacao, t.Metros, s.Regras);
                if (t.VinculoA != -2) AjustarVinculo(s, v, true, t.VinculoA);
                if (t.VinculoB != -2) AjustarVinculo(s, v, false, t.VinculoB);
            }
            else if (p != null) Construtor.AjustarPoste(s.Obra, p, t.Operacao, s.Regras);
            else { e.Operacao = t.Operacao; Construtor.Recalcular(s.Obra, s.Regras); }
            if (t.AlterarLayer && antes != e.Operacao) TrocarLayerDoTexto(s, e, false);
            Mudou(s, true);
        }

        private static void AjustarVinculo(Sessao s, Vao v, bool pontaA, int k)
        {
            if (k < 0)
            {
                if (pontaA) v.VinculoA = null; else v.VinculoB = null;
                Construtor.Recalcular(s.Obra, s.Regras);
                return;
            }
            string motivo = Construtor.VincularManual(s.Obra, v, pontaA, k, s.Regras);
            if (motivo != null) Aplicacao.Msg("Vínculo não feito: " + motivo);
        }

        /// <summary>Muda a layer da anotação para a layer da operação (pelas regras). Com `paraALida`, volta à layer lida.</summary>
        private static void TrocarLayerDoTexto(Sessao s, Elemento e, bool paraALida)
        {
            if (string.IsNullOrEmpty(e.TextoHandle)) return;
            string layer = paraALida ? e.TextoLayer : s.Regras.LayerDaOperacao(e.Operacao);
            if (string.IsNullOrEmpty(layer)) { Aplicacao.Msg("As regras não têm layer para a operação " + e.Operacao + "; o texto ficou na layer atual."); return; }
            Database db = s.Doc.Database;
            using (DocumentLock trava = s.Doc.LockDocument())
            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                ObjectId id = db.GetObjectId(false, new Handle(Convert.ToInt64(e.TextoHandle, 16)), 0);
                if (id.IsNull || id.IsErased) { Aplicacao.Msg("A anotação de " + e.Numero + " não está mais no desenho."); return; }
                string de = DefinirLayer(db,tr,id,layer);
                tr.Commit();
                e.LayerAplicada = layer;
                if (!paraALida) Aplicacao.Msg("Anotação de " + e.Numero + ": layer " + de + " → " + layer + ".");
            }
        }

        internal static string DefinirLayer(Database db, Transaction tr, ObjectId id, string layer)
        {
            LayerTable lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            if (!lt.Has(layer))
            {
                lt.UpgradeOpen();
                LayerTableRecord nova = new LayerTableRecord { Name = layer };
                lt.Add(nova);
                tr.AddNewlyCreatedDBObject(nova, true);
            }
            Entity ent = (Entity)tr.GetObject(id, OpenMode.ForWrite);
            string de = ent.Layer;
            ent.Layer = layer;
            return de;
        }

        // ── tabelas ──
        private static TelaTabela _vinculos, _ativos;

        private static void AbrirTabela(ref TelaTabela tela, Func<TelaTabela> criar)
        {
            if (tela != null && !tela.IsDisposed) tela.Close();
            tela = criar();
            Visual.MostrarNaoModal(tela);
        }

        [CommandMethod("ORC_VINCULOS")]
        public void CmdVinculos()
        {
            Rodar("ORC_VINCULOS", s =>
            {
                if (!PrecisaObra(s)) return;
                AbrirTabela(ref _vinculos, () => new TelaTabela("🔗 Vínculos — vãos ⇄ postes ⇄ estruturas", Relatorios.ColunasVinculos,
                    () => Relatorios.Vinculos(s.Obra, s.Regras),
                    "Clique numa linha para localizar o vão; duplo clique abre o pop-up. ✋ = vínculo feito à mão. R e *R não entram no vínculo."));
            });
        }

        [CommandMethod("ORC_ATIVOS")]
        public void CmdAtivos()
        {
            Rodar("ORC_ATIVOS", s =>
            {
                if (!PrecisaObra(s)) return;
                AbrirTabela(ref _ativos, () => new TelaTabela("📦 Ativos gerados — com parâmetros preenchidos", Relatorios.ColunasAtivos,
                    () => Relatorios.Ativos(s.Obra),
                    "Amarelo = parâmetro pendente (\"?\") ou fora do padrão. O cálculo do orçamento continua na aplicação (Carregar Obra / modo autônomo)."));
            });
        }

        // ── salvar ──
        [CommandMethod("ORC_SALVAR")]
        public void CmdSalvar()
        {
            Rodar("ORC_SALVAR", s =>
            {
                if (!PrecisaObra(s)) return;
                SalvarProjeto(s);
            });
        }

        /// <summary>TASK-020: grava a obra no DWG e o PROJETO DE TRABALHO "<desenho>.obra" na pasta do desenho (formato do OrçaCore; SAP,
        /// resultado e o resto do que o programa guardou ficam). Se as linhas do projeto foram alteradas no OrçaCore, pergunta antes.
        /// Devolve o caminho do projeto (null = não gravou o arquivo).</summary>
        private static string SalvarProjeto(Sessao s)
        {
            string arq = s.ArquivoObra;
            JObj existente = ProjetoArquivo.LerArquivo(arq);
            string conflito = ProjetoArquivo.Conflito(existente);
            if (conflito != null && MessageBox.Show(conflito + "\n\nGravar as linhas do desenho no projeto? (SAP, resultado, nome e número do projeto continuam.)",
                                                    "OrçaCore — salvar projeto", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
            {
                Aplicacao.Msg("Projeto não gravado (as linhas do OrçaCore foram mantidas).");
                return null;
            }
            if (existente != null && s.Obra.NumeroObra == null) ProjetoArquivo.LerTrabalho(existente, s.Obra);
            if (arq != null && s.Obra.NumeroObra == null)
            {
                using (TelaProjeto t = new TelaProjeto(s.Obra, arq))
                {
                    if (Application.ShowModalDialog(t) != DialogResult.OK)
                    {
                        Aplicacao.Msg("Salvamento cancelado.");
                        return null;
                    }
                    s.Obra.Nome = t.Nome;
                    s.Obra.NumeroObra = t.Numero;
                }
            }
            s.Obra.SalvoEm = Agora();
            if (string.IsNullOrEmpty(s.Obra.Desenho) || s.DesenhoSalvo) s.Obra.Desenho = s.Doc.Name;
            JObj env = ProjetoArquivo.Montar(s.Obra, existente, DateTime.UtcNow);
            string json = Json.Escrever(env, true);
            PersistenciaDwg.GravarNoDwg(s.Doc, json);
            if (arq != null) ProjetoArquivo.GravarAtomico(arq, json + "\n");
            s.Modificada = false;
            s.Atualizar();
            if (arq == null)
            {
                Aplicacao.Msg("Obra salva no DWG. O desenho ainda não tem arquivo: salve o DWG e salve de novo para gerar o projeto .obra.");
                return null;
            }
            Aplicacao.Msg("Projeto salvo em " + arq + " (abra no OrçaCore em 📁 Projeto → Abrir, ou use 🌐). Salve o DWG para guardar a cópia interna.");
            return arq;
        }

        [CommandMethod("ORC_PROJETO")]
        public void CmdProjeto()
        {
            Rodar("ORC_PROJETO", s =>
            {
                if (!PrecisaObra(s)) return;
                if (s.Obra.NumeroObra == null) { JObj ex = ProjetoArquivo.LerArquivo(s.ArquivoObra); if (ex != null) ProjetoArquivo.LerTrabalho(ex, s.Obra); }
                using (TelaProjeto t = new TelaProjeto(s.Obra, s.ArquivoObra))
                {
                    if (Application.ShowModalDialog(t) != DialogResult.OK) return;
                    s.Obra.Nome = t.Nome;
                    s.Obra.NumeroObra = t.Numero;
                    Aplicacao.Msg("Projeto: " + t.Nome + " · obra nº " + (t.Numero.Length > 0 ? t.Numero : "(sem número)") + ". Vale ao salvar.");
                    Mudou(s, true);
                }
            });
        }

        // ── outros ──
        [CommandMethod("ORC_MARCAS")]
        public void CmdMarcas()
        {
            Rodar("ORC_MARCAS", s =>
            {
                s.MarcasVisiveis = !s.MarcasVisiveis;
                if (!s.MarcasVisiveis) s.Marcas.Limpar();
                s.Atualizar();
                Aplicacao.Msg("Números e vínculos na tela: " + (s.MarcasVisiveis ? "ligados" : "desligados") + ".");
            });
        }

        [CommandMethod("ORC_REGRAS")]
        public void CmdRegras()
        {
            Rodar("ORC_REGRAS", s =>
            {
                Aplicacao.RecarregarRegras();
                foreach (RegrasProjeto r in Aplicacao.Regras)
                    Aplicacao.Msg("  " + r.Nome + " [" + (r.Codigo.Length > 0 ? r.Codigo : "sem código") + "] — " + r.Processamento.Count + "+" + r.Classificacao.Count
                                  + " regras do leitor, " + r.Vinculo.Cabos.Count + "+" + r.Vinculo.Estruturas.Count + " de vínculo (" + r.Origem + ")");
                if (!s.Regras.DaAplicacao)
                    s.Regras = Aplicacao.Regras.FirstOrDefault(x => x.Codigo == s.Regras.Codigo) ?? s.Regras;
                Aplicacao.Msg("Pasta para regras próprias: " + Path.Combine(Path.Combine(Aplicacao.PastaDaDll, "regras"), "<codigo>") + " (processamento.json, classificacao.json, vinculacao.json, nome.txt)");
            });
        }

        // ── ligação com a aplicação ──
        [CommandMethod("ORC_CONECTAR")]
        public void CmdConectar()
        {
            Rodar("ORC_CONECTAR", s =>
            {
                using (TelaConexao t = new TelaConexao()) Application.ShowModalDialog(t);
                Sincronizador.Agora();
                UI.PainelObra.AtualizarStatusConexao();
            });
        }

        // ── TASK-017: linha nova sem apontar no desenho ──
        [CommandMethod("ORC_NOVO_CABO")]
        public void CmdNovoCabo() { Rodar("ORC_NOVO_CABO", s => NovaLinha(s, true)); }

        [CommandMethod("ORC_NOVO_OUTROS")]
        public void CmdNovoOutros() { Rodar("ORC_NOVO_OUTROS", s => NovaLinha(s, false)); }

        private static void NovaLinha(Sessao s, bool cabo)
        {
            if (s.EnviandoAnotacoes) return;
            if (s.Obra == null) PrepararConstrucao(s);
            string ativo = "", operacao = null;
            Construtor.LeituraDeTexto lido = null;
            var cabosLidos = new List<Construtor.LeituraDeTexto>();
            var confirmadas = new List<Action>();
            while (true)
            {
                string numero = cabosLidos.Count > 1 ? (confirmadas.Count + 1) + " de " + cabosLidos.Count : null;
                using (TelaNovaLinha t = new TelaNovaLinha(s.Obra.Projeto, s.Regras, cabo, ativo, operacao, lido, numero))
                {
                    DialogResult r = Application.ShowModalDialog(t);
                    if (t.SelecionarTexto)
                    {
                        cabo = t.Cabo; ativo = t.Ativo; operacao = t.Operacao;
                        List<TextoDesenho> textos = SelecionarTextos(s, "\nSelecione o texto (TEXT/MTEXT) e Enter: ");
                        if (textos.Count == 0) continue;
                        var textoLido = cabo ? null : Construtor.LerTextoParaLinha(textos, s.Regras);
                        if (textoLido == null || textoLido.Cabo == true)
                        {
                            cabosLidos = Construtor.LerCabosDeTextos(textos, s.Regras, () => TextosDoDesenho(s));
                            if (cabosLidos.Count == 0) { Aplicacao.Msg("Selecione pelo menos uma linha com o rótulo do cabo."); continue; }
                            textoLido = cabosLidos[0];
                        }
                        lido = textoLido;
                        ativo = lido.Ativo; operacao = lido.Operacao; cabo = lido.Cabo ?? cabo;
                        continue;
                    }
                    if (r != DialogResult.OK) return;
                    Construtor.LeituraDeTexto origem = lido;
                    bool caboConfirmado = t.Cabo;
                    string ativoConfirmado = t.Ativo, operacaoConfirmada = t.Operacao;
                    confirmadas.Add(() =>
                    {
                        Avulso a = Construtor.NovaLinha(s.Obra, caboConfirmado, ativoConfirmado, operacaoConfirmada, s.Regras);
                        Construtor.LigarTexto(a, origem);
                        Aplicacao.Msg(a.Numero + ": " + a.AtivoLido + " [" + a.Operacao + "]");
                    });
                    if (confirmadas.Count < cabosLidos.Count)
                    {
                        lido = cabosLidos[confirmadas.Count];
                        ativo = lido.Ativo; operacao = lido.Operacao; cabo = true;
                        continue;
                    }
                    foreach (Action adicionar in confirmadas) adicionar();
                    Mudou(s, true);
                    return;
                }
            }
        }

        [CommandMethod("ORC_ATUALIZAR_PLUGIN")]
        public void CmdAtualizarPlugin()
        {
            Rodar("ORC_ATUALIZAR_PLUGIN", s => AtualizacaoPlugin.Conferir(true));
        }

        [CommandMethod("ORC_VOLTAR_VERSAO")]
        public void CmdVoltarVersao()
        {
            Rodar("ORC_VOLTAR_VERSAO", s => AtualizacaoPlugin.Voltar());
        }

        [CommandMethod("ORC_SINCRONIZAR")]
        public void CmdSincronizar()
        {
            Rodar("ORC_SINCRONIZAR", s =>
            {
                if (!Conexao.Logado) { Aplicacao.Msg("Sem ligação com a aplicação. Use ORC_CONECTAR."); return; }
                string projeto = s.Obra != null && !string.IsNullOrEmpty(s.Obra.Projeto) ? s.Obra.Projeto : (s.Regras != null ? s.Regras.Codigo : "");
                if (string.IsNullOrEmpty(projeto)) { Aplicacao.Msg("Informe o código do projeto (ORCACORE)."); return; }
                try
                {
                    RegrasProjeto novas = Conexao.BaixarRegras(projeto);
                    if (s.Obra != null) Sincronizador.TrocarRegras(s, novas); else s.Regras = novas;
                    Aplicacao.Msg("Regras do projeto " + projeto + " baixadas da aplicação: " + novas.Processamento.Count + "+" + novas.Classificacao.Count
                                  + " do leitor, " + novas.Vinculo.Cabos.Count + "+" + novas.Vinculo.Estruturas.Count + " de vínculo.");
                    if (s.Obra != null)
                    {
                        ConferenciaBase c = Conexao.Cliente.Conferir(projeto, ObraArquivo.Dados(s.Obra));
                        c.Aplicar(s.Obra, s.Regras, c.Versao.ProjetoNome);
                        s.RevisaoConferida = s.Revisao;
                        s.VersaoConferida = c.Versao;
                        s.UltimaConferencia = DateTime.Now;
                        s.ConferenciaPendencias = c.ComPendencia;
                        Aplicacao.Msg(c.NaoEncontrados.Count == 0 ? "Base de orçamento: todos os ativos da obra estão cadastrados."
                            : "Fora da base de orçamento (" + c.NaoEncontrados.Count + "): " + string.Join(", ", c.NaoEncontrados.Take(30).ToArray())
                              + (c.NaoEncontrados.Count > 30 ? "…" : "") + ". Veja Conferir no painel.");
                        s.Atualizar();
                    }
                }
                catch (ErroAplicacao e) { Aplicacao.Msg("Não sincronizou: " + e.Message); }
                Sincronizador.Agora();
            });
        }

        // ── navegação, leitura, diagnóstico, abrir na aplicação (TASK-004/006/008/010) ──
        [CommandMethod("ORC_FECHAR")]
        public void CmdFechar()
        {
            Rodar("ORC_FECHAR", s =>
            {
                if (s.Obra == null) { PainelObra.Esconder(); s.LimparMarcasDaRevisao(); return; }
                if (s.Modificada && !Confirmar(s.Doc.Editor, "A obra tem mudanças não salvas. Fechar mesmo assim?")) return;
                s.AnaliseCores = false;
                s.Obra = null;
                s.Modificada = false;
                PainelObra.Esconder();
                s.LimparMarcasDaRevisao();
                Aplicacao.Msg("Obra fechada (o desenho não foi alterado). ORCACORE abre a tela inicial.");
            });
        }

        private static void ListasDoDesenho(Sessao s, out List<string> layers, out List<string> blocos)
        {
            DesenhoBruto b = s.UltimoBruto;
            if (b == null) { try { b = ExtratorDesenho.Ler(s.Doc); s.UltimoBruto = b; } catch (System.Exception) { b = new DesenhoBruto(); } }
            layers = b.Layers.Keys.ToList();
            blocos = b.Entidades.Where(e => e.Tipo == "INSERT").Select(e => e.Bloco ?? "").Distinct().ToList();
        }

        private static void ConfigurarLeitura(Sessao s, RegrasProjeto regras)
        {
            List<string> layers, blocos;
            ListasDoDesenho(s, out layers, out blocos);
            using (TelaLeitura t = new TelaLeitura(regras, layers, blocos))
            {
                if (Application.ShowModalDialog(t) != DialogResult.OK || t.Resultado == null) return;
                regras.Leitura = t.Resultado;
                ConfigsLocais.Salvar(regras.Codigo, t.Resultado);         // cópia neste computador (vale sem a aplicação)
                string onde = "neste computador";
                if (regras.DaAplicacao && Conexao.Logado)
                {
                    try
                    {
                        string aviso = Conexao.Cliente.SalvarLeitura(regras.Codigo, t.Resultado);
                        regras.LeituraDaAplicacao = true;
                        onde = "na aplicação (vale em todos os computadores)" + (string.IsNullOrEmpty(aviso) ? "" : " — " + aviso);
                    }
                    catch (ErroAplicacao e) { onde = "só neste computador (a aplicação recusou: " + e.Message + ")"; }
                }
                Aplicacao.Msg("Configuração de leitura de " + regras.Nome + " salva " + onde + ".");
            }
            if (s.Obra != null && s.Obra.Projeto != regras.Codigo) return;
            s.Regras = regras;
            if (s.Obra != null && s.Obra.Modo == "ler") Ler(s, true, null);
            else if (s.Obra == null && Confirmar(s.Doc.Editor, "Ler o projeto agora com essa configuração?")) Ler(s, false, null);
        }

        [CommandMethod("ORC_LEITURA")]
        public void CmdLeitura() { Rodar("ORC_LEITURA", s => ConfigurarLeitura(s, s.Regras)); }

        private static TelaTabela _diag;

        [CommandMethod("ORC_DIAGNOSTICO")]
        public void CmdDiagnostico()
        {
            Rodar("ORC_DIAGNOSTICO", s =>
            {
                string codigo = s.Obra != null ? s.Obra.Projeto : s.Regras.Codigo;
                string fonte;
                JObj leitura = LerComMotorDxf(s, codigo, out fonte);
                if (leitura == null) return;
                DesenhoBruto b;
                Desenho d;
                List<TextoLido> textos;
                Obra o = MontarLeituraDxf(s, s.Regras, leitura, null, out b, out d, out textos, s.Obra != null && s.Obra.IdentificarCerca);
                JObj diag = Diagnostico.Gerar(b, d, o, s.Regras, DateTime.Now, textos)
                    .Set("projeto", codigo).Set("motor_leitor", "OrçaCore DXF")
                    .Set("fonte_dxf", fonte).Set("regras_leitor", leitura.Str("regras_leitor"));
                string arq = s.DesenhoSalvo ? Path.ChangeExtension(s.Doc.Name, null) + ".diagnostico.json" : Path.Combine(Conexao.Pasta, "diagnostico.json");
                Directory.CreateDirectory(Path.GetDirectoryName(arq));
                File.WriteAllText(arq, Json.Escrever(diag, true), new System.Text.UTF8Encoding(false));
                foreach (string l in Diagnostico.Linhas(diag)) Aplicacao.Msg(l);
                Aplicacao.Msg("Diagnóstico gravado em " + arq + " — mande esse arquivo para conferir a leitura deste desenho.");
                AbrirTabela(ref _diag, () => new TelaTabela("🩺 Diagnóstico — o que o plugin leu em cada texto", Relatorios.ColunasDiagnostico,
                    () => Relatorios.TextosDoDiagnostico(diag),
                    string.Join("  ·  ", Diagnostico.Linhas(diag).ToArray()) + "\nArquivo: " + arq));
            });
        }

        [CommandMethod("ORC_ABRIR_APP")]
        public void CmdAbrirApp()
        {
            Rodar("ORC_ABRIR_APP", s =>
            {
                if (!PrecisaObra(s)) return;
                if (string.IsNullOrEmpty(s.Obra.Projeto)) { Aplicacao.Msg("A obra não tem o código do projeto (ORCACORE → Projeto na aplicação)."); return; }
                // TASK-020: grava o projeto <desenho>.obra e o abre no OrçaCore deste computador. Nada vai para o banco da aplicação.
                if (!s.DesenhoSalvo) { Aplicacao.Msg("Salve o DWG primeiro: o projeto do OrçaCore fica na pasta do desenho (<desenho>.obra)."); return; }
                string caminho = SalvarProjeto(s);
                if (caminho == null) return;
                ProgramaNoComputador.AbrirProjeto(s.Doc.Name, caminho);
            });
        }

        [CommandMethod("ORC_AJUDA")]
        public void CmdAjuda()
        {
            Aplicacao.Msg("OrçaCore para nanoCAD " + ObraArquivo.VersaoPlugin + " — desenvolvido por Gabriel Sales — comandos:\n"
                + "  ORCACORE / OC início (Construir do zero / Ler projeto / Continuar obra salva)\n"
                + "  ORC_LER  ORC_LER_CADSUITE  ORC_RELER  ORC_ATUALIZAR  ORC_CONTINUAR  ORC_CONSTRUIR\n"
                + "  ORC_POSTE  ORC_VAO  ORC_VINCULAR  ORC_EDITAR  ORC_ZOOM\n"
                + "  ORC_NOTA_COMPLETA   selecionar texto, balão, X e guia para cadastrar no poste ou cabo\n"
                + "  ORC_VINCULOS  ORC_ATIVOS  ORC_SALVAR  ORC_PAINEL  ORC_MARCAS  ORC_REGRAS\n"
                + "  ORC_CONECTAR   ligar à aplicação (localhost/online): regras e base de orçamento ao vivo\n"
                + "  ORC_SINCRONIZAR baixar agora as regras da aplicação e conferir a obra com a base\n"
                + "  ORC_NOVO_CABO  ORC_NOVO_OUTROS  linha nova: digitada (com o autocompletar da base) ou lida de um TEXT/MTEXT escolhido no desenho\n"
                + "  ORC_SALVAR     grava o projeto <desenho>.obra (o mesmo arquivo do 📁 Projeto do OrçaCore) e a cópia no DWG\n"
                + "  ORC_PROJETO    nome e número de obra do projeto (o número vai para o REC)\n"
                + "  ORC_ABRIR_APP  salva e abre o projeto no OrçaCore deste computador (aberto ou fechado)\n"
                + "  ORC_LEITURA    configurar layers da rede, bloco de poste e guias · ORC_DIAGNOSTICO o que foi lido\n"
                + "  ORC_FECHAR     fechar a obra · log: " + Aplicacao.ArquivoLog + "\n"
                + "  ORC_NOTA / ORC_EDITAR_NOTA / ORC_MOVER_NOTA   notas no DWG\n"
                + "  ORC_AJUDA_DESENHO   comandos de intercâmbio de desenhos (menu ORCACORE → Intercâmbio de desenhos)\n"
                + "  ORC_AUDITAR_LAYERS / ORC_ATUALIZAR_GUIAS   auditoria de MTEXT e guias\n"
                + "  ORC_ATUALIZAR_PLUGIN conferir agora se há versão nova · ORC_VOLTAR_VERSAO voltar para a anterior\n"
                + "  Plugin " + ObraArquivo.VersaoPlugin + ": " + AtualizacaoPlugin.Status + "\n"
                + "  " + Sincronizador.Status);
        }
    }
}
