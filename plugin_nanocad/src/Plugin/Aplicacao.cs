// Plugin/Aplicacao.cs — entrada do plugin no nanoCAD: carga (APPLOAD/NETLOAD), regras disponíveis e a sessão de cada desenho.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using HostMgd.ApplicationServices;
using HostMgd.EditorInput;
using OrcamentoNanoCAD.Nucleo;
using Teigha.Runtime;

[assembly: ExtensionApplication(typeof(OrcamentoNanoCAD.Aplicacao))]

namespace OrcamentoNanoCAD
{
    public class Aplicacao : IExtensionApplication
    {
        public void Initialize()
        {
            try
            {
                Editor ed = Ed();
                if (ed != null)
                    ed.WriteMessage("\nOrçaCore para nanoCAD " + ObraArquivo.VersaoPlugin + " carregado (desenvolvido por Gabriel Sales). Comando: ORCACORE ou OC (ajuda: ORC_AJUDA).\n");
            }
            catch (System.Exception) { /* sem documento aberto: tudo bem */ }
            try { PrepararTela(); }
            catch (System.Exception e) { Log("tela: " + e.Message); }
            try { AtualizacaoPlugin.Iniciar(); }
            catch (System.Exception e) { Log("atualização: " + e); }
            try { Compat.Tentar("atualização automática das guias", GuiasDeNota.Iniciar); }
            catch (System.Exception e) { Log("guias de notas: " + e.Message); }
            try { Sincronizador.Iniciar(); }
            catch (System.Exception e) { Msg("Ligação com a aplicação indisponível: " + e.Message); }
            try { AgentePedidos.Iniciar(); }                                 // TASK-323: pedidos de leitura do agente do OrçaCore
            catch (System.Exception e) { Log("pedidos do agente: " + e.Message); }
        }

        public void Terminate() { }

        public static Document Doc() { return Application.DocumentManager.MdiActiveDocument; }

        public static Editor Ed()
        {
            Document d = Doc();
            return d == null ? null : d.Editor;
        }

        // ── 0.16.5 (TASK-039): voltar para a thread da tela depois de um trabalho em segundo plano (conversa com o OrçaCore) ──
        private static System.Windows.Forms.Control _tela;

        private static void PrepararTela()
        {
            if (_tela != null) return;
            var c = new System.Windows.Forms.Control();
            IntPtr h = c.Handle;                                  // cria a janela invisível NESTA thread (a do nanoCAD)
            _tela = c;
        }

        /// <summary>Roda `acao` na thread da tela do nanoCAD (para escrever na linha de comando, mexer no painel…).</summary>
        public static void NaTela(Action acao)
        {
            System.Windows.Forms.Control c = _tela;
            if (c != null && c.IsHandleCreated && !c.IsDisposed)
            {
                try { if (c.InvokeRequired) { c.BeginInvoke(acao); return; } }
                catch (InvalidOperationException) { }
            }
            try { acao(); } catch (System.Exception e) { Log("na tela: " + e.Message); }
        }

        public static void Msg(string texto)
        {
            Log(texto);
            Editor ed = Ed();
            if (ed != null) ed.WriteMessage("\n" + texto);
        }

        // ── log (TASK-004): cada comando, mensagem e erro, para o usuário mandar quando algo não funciona ──
        public static string ArquivoLog { get { return Path.Combine(Conexao.Pasta, "log.txt"); } }
        private static readonly object _travaLog = new object();

        public static void Log(string texto)
        {
            try
            {
                lock (_travaLog)
                {
                    Directory.CreateDirectory(Conexao.Pasta);
                    FileInfo f = new FileInfo(ArquivoLog);
                    if (f.Exists && f.Length > 1024 * 1024) File.Copy(ArquivoLog, ArquivoLog + ".1", true);
                    if (f.Exists && f.Length > 1024 * 1024) File.Delete(ArquivoLog);
                    File.AppendAllText(ArquivoLog, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + texto + Environment.NewLine, Encoding.UTF8);
                }
            }
            catch (System.Exception) { }
        }

        // ── regras ──
        private static List<RegrasProjeto> _regras;

        public static string PastaDaDll
        {
            get { return Path.GetDirectoryName(typeof(Aplicacao).Assembly.Location) ?? ""; }
        }

        private static string LerRecurso(string nome)
        {
            using (Stream s = typeof(Aplicacao).Assembly.GetManifestResourceStream(nome))
            {
                if (s == null) return null;
                using (StreamReader r = new StreamReader(s, Encoding.UTF8)) return r.ReadToEnd();
            }
        }

        private static string LerSeExiste(string pasta, string arquivo)
        {
            string c = Path.Combine(pasta, arquivo);
            return File.Exists(c) ? File.ReadAllText(c, Encoding.UTF8) : null;
        }

        /// <summary>Regras de uma pasta "regras\&lt;codigo&gt;\" ao lado da DLL (processamento.json, classificacao.json, vinculacao.json, nome.txt).</summary>
        private static List<RegrasProjeto> RegrasExternas()
        {
            List<RegrasProjeto> l = new List<RegrasProjeto>();
            string raiz = Path.Combine(PastaDaDll, "regras");
            if (!Directory.Exists(raiz)) return l;
            foreach (string pasta in Directory.GetDirectories(raiz))
            {
                try
                {
                    string proc = LerSeExiste(pasta, "processamento.json");
                    if (proc == null) continue;
                    string codigo = Path.GetFileName(pasta);
                    string nome = LerSeExiste(pasta, "nome.txt");
                    l.Add(RegrasProjeto.Montar(codigo, string.IsNullOrEmpty(nome) ? codigo + " (pasta regras)" : nome.Trim(), pasta, proc,
                        LerSeExiste(pasta, "classificacao.json"), LerSeExiste(pasta, "vinculacao.json")));
                }
                catch (System.Exception e) { Msg("Regras ignoradas em " + pasta + ": " + e.Message); }
            }
            return l;
        }

        public static List<RegrasProjeto> Regras
        {
            get
            {
                if (_regras == null)
                {
                    _regras = CatalogoRegras.Carregar(LerRecurso, RegrasExternas());
                    foreach (RegrasProjeto r in _regras) ConfigsLocais.Aplicar(r);
                }
                return _regras;
            }
        }

        public static void RecarregarRegras() { _regras = null; }

        /// <summary>Regras para a tela inicial: as baixadas da aplicação (cache) primeiro, depois as embutidas / da pasta.</summary>
        public static List<RegrasProjeto> RegrasParaEscolher()
        {
            List<RegrasProjeto> l = new List<RegrasProjeto>();
            if (Conexao.Logado)
            {
                List<RegrasProjeto> cache = Conexao.RegrasEmCache();
                // TASK-015: todos os projetos cadastrados na aplicação; os que ainda não foram baixados entram como "a baixar"
                foreach (ProjetoAplicacao p in Conexao.ProjetosEmCache())
                {
                    RegrasProjeto r = cache.FirstOrDefault(x => x.Codigo == p.Codigo);
                    if (r != null) { r.Nome = p.Rotulo; l.Add(r); cache.Remove(r); }
                    else l.Add(new RegrasProjeto { Codigo = p.Codigo, Nome = p.Rotulo, Origem = "a baixar da aplicação", DaAplicacao = true });
                }
                l.AddRange(cache);
            }
            l.AddRange(Regras);
            return l;
        }

        // ── sessão por desenho ──
        private const string ChaveSessao = "OrcamentoNanoCAD.Sessao";
        private static readonly Dictionary<Document, Sessao> _sessoes = new Dictionary<Document, Sessao>();

        public static Sessao Sessao(Document doc, bool criar)
        {
            if (doc == null) return null;
            Sessao s = Compat.Tentar("dados do desenho (UserData)", () => doc.UserData.ContainsKey(ChaveSessao) ? doc.UserData[ChaveSessao] as Sessao : null, null);
            if (s == null) lock (_sessoes) _sessoes.TryGetValue(doc, out s);      // nanoCAD sem UserData: guarda aqui
            if (s == null && criar)
            {
                s = new Sessao(doc);
                Sessao nova = s;
                if (!Compat.Tentar("dados do desenho (UserData)", () => { doc.UserData[ChaveSessao] = nova; }))
                    lock (_sessoes) _sessoes[doc] = s;
            }
            return s;
        }
    }

    /// <summary>Estado do plugin num desenho: a obra montada, as regras escolhidas e as marcas na tela.</summary>
    public class Sessao
    {
        public readonly Document Doc;
        public Obra Obra;
        public RegrasProjeto Regras;
        public bool Modificada;
        public List<Ponto> UltimaRegiao;
        public bool EnviandoAnotacoes;
        public string LoteAnotacoes, ConteudoAnotacoes;
        /// <summary>TASK-058: linhas marcadas para «Adicionar marcadas ao OrçaCore» (chave da linha do painel) e a obra a que pertencem.</summary>
        public readonly HashSet<string> MarcadasEnvio = new HashSet<string>();
        public Obra ObraDasMarcas;
        public bool MarcasVisiveis = true;
        public bool FaixasPorOperacao;
        public readonly Marcas Marcas = new Marcas();
        public bool AnaliseCores;
        /// <summary>0.19.0: validação por cor dos textos (opção do painel; só visual, nada é gravado no DWG).</summary>
        public bool ValidacaoCor;
        internal List<TextoDesenho> TextosDoComando;      // 0.19.1: textos do desenho lidos uma vez por comando de seleção (comprimento anotado do cabo)
        internal readonly ValidacaoPorCor CoresTextos = new ValidacaoPorCor();
        internal string AssinaturaCor;
        /// <summary>Anotações já usadas na montagem (handle → partes), para colorir pela operação sem reler o desenho a cada mudança.</summary>
        public readonly Dictionary<string, List<TextoDesenho>> TextosMapa = new Dictionary<string, List<TextoDesenho>>();
        public void GuardarTextos(IEnumerable<TextoDesenho> textos)
        {
            foreach (IGrouping<string, TextoDesenho> g in (textos ?? Enumerable.Empty<TextoDesenho>()).Where(t => !string.IsNullOrEmpty(t.Handle)).GroupBy(t => t.Handle))
                TextosMapa[g.Key] = g.ToList();
        }
        private readonly Marcas _destaque = new Marcas();
        public readonly Marcas MarcasMapa = new Marcas();          // 0.16.3: o que já foi coletado no modo mapa (só com o painel aberto)
        /// <summary>0.16.4: destaca (amarelo) o trecho do cabo escolhido enquanto se selecionam as anotações.</summary>
        public void DestacarTrecho(List<Ponto> pontos)
        {
            try { _destaque.Limpar(); _destaque.Trecho(pontos); }
            catch (System.Exception ex) { Aplicacao.Log("Destaque do trecho: " + ex.Message); }
        }
        public void DestacarMapa(string numero)
        {
            try
            {
                _destaque.Limpar();
                if (Obra == null || string.IsNullOrEmpty(numero) || (FaixasPorOperacao && !MarcasVisiveis)) return;
                if (FaixasPorOperacao)
                {
                    PrepararFaixas();
                    if (_destaque.FaixasDoMapa(Obra, numero, UltimoDesenho, UltimoBruto)) return;
                }
                _destaque.DestacarMapa(Obra, numero);
            }
            catch (System.Exception ex) { Aplicacao.Log("Destaque do mapa: " + ex.Message); }
        }
        public void Destacar(Elemento e, TextoIgnorado t)
        {
            try
            {
                _destaque.Limpar();
                if (FaixasPorOperacao && !MarcasVisiveis) return;
                if (t != null) _destaque.MarcarTexto(new Ponto(t.X,t.Y), Obra.AlturaTexto,"Fora",2);
                if (e == null) return;
                if (FaixasPorOperacao)
                {
                    PrepararFaixas();
                    if (_destaque.FaixasDaLeitura(Obra, e, UltimoDesenho, UltimoBruto)) return;
                }
                _destaque.Destacar(Obra,e);
                foreach (Elemento outro in Obra.Elementos.Where(x => x != e && x.IrmaoDe == null && e.Candidatos.Contains(Auditoria.Alvo(x))))
                    _destaque.Destacar(Obra,outro);
                if (e.Mensagens.Any(x => x.Contains("repetida")))
                {
                    Elemento primeiro = Obra.Elementos.FirstOrDefault(x => x != e && (x.IrmaoDe ?? x.Numero) == (e.IrmaoDe ?? e.Numero) && x.AtivoLido == e.AtivoLido && x.Operacao == e.Operacao);
                    if (primeiro != null) _destaque.Destacar(Obra,primeiro);
                }
            }
            catch (System.Exception ex) { Aplicacao.Log("Destaque: " + ex.Message); }
        }
        public DesenhoBruto UltimoBruto;       // o último DWG lido, cru (refaz a obra quando regras/configuração mudam, sem reler o DWG)
        public Desenho UltimoDesenho;

        private void PrepararFaixas()
        {
            if (UltimoBruto != null && UltimoDesenho != null) return;
            UltimoBruto = ExtratorDesenho.Ler(Doc, cadsuite: true, conferirVisibilidade: true);
            UltimoDesenho = MontadorDesenho.Montar(UltimoBruto, Regras.Leitura);
        }
        // ligação com a aplicação (Sincronizador): cada mudança na obra sobe a revisão; a conferência com a base vale para uma revisão
        public int Revisao;
        public int RevisaoConferida = -1;
        public VersaoAplicacao VersaoAplicacao;
        public VersaoAplicacao VersaoConferida;
        public DateTime? UltimaConferencia;
        public int ConferenciaPendencias;

        public Sessao(Document doc)
        {
            Doc = doc;
            Regras = Aplicacao.Regras.FirstOrDefault();
        }

        public string Arquivo { get { return Doc.Name ?? ""; } }

        public bool DesenhoSalvo
        {
            get
            {
                string n = Doc.Name ?? "";
                return n.Length > 0 && Path.IsPathRooted(n) && File.Exists(n);
            }
        }

        /// <summary>TASK-020: o projeto de trabalho do OrçaCore, "<desenho>.obra" na pasta do desenho.</summary>
        public string ArquivoObra { get { return DesenhoSalvo ? ProjetoArquivo.Caminho(Arquivo) : null; } }
        /// <summary>O arquivo das versões anteriores ("<desenho>.obra.json"): ainda é lido no Continuar.</summary>
        public string ArquivoObraAntigo { get { return DesenhoSalvo ? ObraArquivo.NomeDoArquivo(Arquivo) : null; } }

        internal void LimparMarcasDaRevisao()
        {
            foreach (Marcas marcas in new[] { _destaque, MarcasMapa, Marcas })
            {
                try { marcas.Limpar(Doc.Editor); }
                catch (System.Exception e) { Aplicacao.Log("Limpar marcas da revisão: " + e.Message); }
            }
            try { Comandos.DesligarValidacaoCor(this); }
            catch (System.Exception e) { Aplicacao.Log("Restaurar cores da revisão: " + e.Message); }
        }

        /// <summary>Depois de qualquer mudança: marcas e painel em dia.</summary>
        public void Atualizar()
        {
            if (Obra != null) Obra.RegrasDaRede = Regras;
            if (Obra == null || !UI.PainelObra.VisivelPara(this)) return;
            try { if (MarcasVisiveis && (!FaixasPorOperacao || AnaliseCores))
                {
                    Marcas.Mostrar(Obra, Regras, AnaliseCores);
                    if (Obra.Modo == "construir" || Obra.RevisaoEmPontos) Marcas.RegiaoFechada(UltimaRegiao, Math.Max(0.01, Obra.AlturaTexto / 4.0));
                }
                else Marcas.Limpar();
                if (MarcasVisiveis && !FaixasPorOperacao && (Obra.Modo == "construir" || Obra.RevisaoEmPontos) && (Obra.PontosMapa.Count + Obra.CabosMapa.Count) > 0) MarcasMapa.MostrarMapa(Obra);
                else MarcasMapa.Limpar(); }
            catch (System.Exception e) { Aplicacao.Msg("Marcas na tela indisponíveis: " + e.Message); }
            Comandos.AplicarValidacaoCor(this);
            UI.PainelObra.AtualizarSeAberto(this);
        }
    }
}
