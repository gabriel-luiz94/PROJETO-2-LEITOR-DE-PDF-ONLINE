// Nucleo/Modelo.cs — o que o plugin lê do desenho (Desenho*) e a obra que ele monta (Obra, Poste, Vao).
// Nada aqui depende do nanoCAD: a camada do CAD só preenche `Desenho` e desenha/mostra a `Obra`.
using System;
using System.Collections.Generic;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    // ── entrada: o desenho como o CAD entrega ──
    public class TextoDesenho
    {
        internal bool CercaIdentificada;
        public string AlvoLeitura;    // handle confirmado pela guia da nota estruturada
        public string Handle;         // handle da entidade (TEXT, MTEXT, ATTRIB); parágrafos do mesmo MTEXT repetem o handle
        public int Parte;             // nº do parágrafo dentro do MTEXT (0 para TEXT)
        public string Texto;
        public string Cor = "#000000";
        public string Layer = "";
        public double X, Y;
        public double Altura;
        public string Tipo = "TEXT";  // TEXT | MTEXT | ATTRIB | MLEADER | BLOCO ("[BLOCO: nome]") | BLOCO_DEF (texto da definição do bloco)
        public double[] Caixa;        // contorno [minX, minY, maxX, maxY], quando o CAD informa
        public List<List<Ponto>> Guias = new List<List<Ponto>>();   // linhas de chamada do próprio texto (MLEADER)

        /// <summary>Distância de um ponto ao texto: ao contorno, quando há; senão ao ponto de inserção.</summary>
        public double Distancia(Ponto p)
        {
            if (Caixa == null) return p.Dist(new Ponto(X, Y));
            double dx = Math.Max(Math.Max(Caixa[0] - p.X, 0), p.X - Caixa[2]);
            double dy = Math.Max(Math.Max(Caixa[1] - p.Y, 0), p.Y - Caixa[3]);
            return Math.Sqrt(dx * dx + dy * dy);
        }

        /// <summary>Pontos do texto de onde a busca parte: o centro do contorno (ou a inserção).</summary>
        public Ponto Centro { get { return Caixa == null ? new Ponto(X, Y) : new Ponto((Caixa[0] + Caixa[2]) / 2, (Caixa[1] + Caixa[3]) / 2); } }
    }

    /// <summary>Texto que as regras do leitor descartaram (operação 0 / entidade 0) — fica visível em "Ignorados" para conferir.</summary>
    public class TextoIgnorado
    {
        public string Handle, Texto, Layer, Cor, Motivo, Tipo;
        public int Parte;
        public double X, Y;
    }

    public class PosteDesenho
    {
        internal bool AncoraCadSuite;
        public string NomePonto;
        public string Handle;
        public double X, Y;
        public string Bloco;
        public string Layer;
    }

    public class LinhaDesenho
    {
        internal string RedeDaAnotacao;
        internal string RedePeloTracado;
        public string Handle;
        public string Layer = "";
        public string Cor = "#000000";
        public List<Ponto> Pontos = new List<Ponto>();
        public bool Leader;
    }

    public class Desenho
    {
        public string Arquivo;        // caminho do DWG (pode ser vazio: desenho novo)
        public List<TextoDesenho> Textos = new List<TextoDesenho>();
        public List<PosteDesenho> Postes = new List<PosteDesenho>();
        public List<LinhaDesenho> Linhas = new List<LinhaDesenho>();
    }

    // ── saída: a obra ──
    public static class Estados
    {
        public const string Ok = "OK";
        public const string Conferir = "CONFERIR";
        public const string Erro = "ERRO";

        public static string Pior(string a, string b)
        {
            if (a == Erro || b == Erro) return Erro;
            if (a == Conferir || b == Conferir) return Conferir;
            return Ok;
        }
    }

    /// <summary>Ponta de vão ligada a uma estrutura de um poste (K = posição da estrutura na anotação do poste, 0 = a 1ª).</summary>
    public class Vinculo
    {
        public string Poste;
        public string Estrutura;
        public int K;
        public bool Manual;
    }

    public abstract class Elemento
    {
        public string Numero;
        public string TextoHandle;    // anotação associada
        public int ParteTexto;
        public int? OrdemLeitor;
        public TextoDesenho OrigemMetros;
        public List<string> Candidatos = new List<string>();
        public string TextoOriginal = "";
        public string TextoLayer = "";
        public string LayerAplicada;
        public string LayerAtual { get { return LayerAplicada ?? TextoLayer; } }
        public string TextoCor = "";
        public double? TextoX, TextoY;
        public string Entidade = "0";
        public string AtivoLido = ""; // ativo como o motor do leitor montou
        internal string MarcaOperacao;
        internal bool ContraparteReaplicacao;
        public string OperacaoLida = "";
        public string Operacao = "";  // pode ser ajustada no pop-up
        public bool Manual;           // montado em "Construir do zero" ou com anotação trocada à mão
        public string Estado = Estados.Ok;
        public List<string> Mensagens = new List<string>();
        public List<string> MensagensFixas = new List<string>();   // da leitura (não mudam na conferência)
        public List<Ponto> GuiaUsada;                               // linha guia que ligou a anotação a este elemento (para mostrar na tela)
        public string IrmaoDe;                                      // 2ª+ anotação do mesmo vão/poste (V7b é irmão de V7): mesma geometria
        public List<string> ForaDaBase = new List<string>();       // ativos desta linha que a aplicação não achou na Base de Orçamento
        public List<string> MensagensBase = new List<string>();    // ... e as mensagens (vêm de /api/plugin/conferir)

        public string AtivoDoDesenho;                               // TASK-017: ativo como veio do desenho, quando o usuário corrigiu (null = não corrigido)
        public bool Comentario, Congelada, Bloqueada;
        public bool EnviadaNaMontagem;
        public bool ForaDosCalculos { get { return Congelada || Comentario; } }
        public List<string> FontesMontagem = new List<string>();
        public bool Excluido;                                       // TASK-017: tirado da obra pelo usuário (fica no desenho; não volta ao Atualizar)
        public bool AtivoEditado { get { return AtivoDoDesenho != null; } }

        public bool TemAnotacao { get { return !string.IsNullOrEmpty(AtivoLido); } }
        public bool OperacaoAjustada { get { return Operacao != OperacaoLida; } }

        public void Marcar(string estado, string msg)
        {
            Estado = Estados.Pior(Estado, estado);
            if (!string.IsNullOrEmpty(msg) && !Mensagens.Contains(msg)) Mensagens.Add(msg);
        }
    }

    public class Poste : Elemento
    {
        public string NomePonto;
        public string Handle;         // bloco do poste (vazio se o poste foi criado só pela anotação)
        public List<string> OutrosHandles = new List<string>();   // outros blocos no mesmo lugar (troca de poste: o que sai + o que entra)
        public string Placa;          // número/placa do poste lido do desenho (ex.: B039571)
        public double X, Y;
        public string Bloco = "";
        public PosteLido Lido = new PosteLido();
        // parâmetros calculados de cada estrutura (mesma ordem de Lido.Estruturas)
        public List<List<KeyValuePair<string, string>>> ParametrosEstruturas = new List<List<KeyValuePair<string, string>>>();
        public List<int> CabosPorEstrutura = new List<int>();
        public List<string> AvisosParametros = new List<string>();
        public Ponto Ponto { get { return new Ponto(X, Y); } }
    }

    public class Vao : Elemento
    {
        public string LinhaHandle;
        public int Trecho;            // a mesma linha da rede pode virar vários vãos (um por par de postes)
        public List<Ponto> Pontos = new List<Ponto>();
        public string Tipo = "";      // MT | BT (pela cor + layer da rede)
        public string LinhaLayer = "";
        public string LinhaCor = "";
        public string PosteA, PosteB; // números (P1…) ou null = ponta sem poste
        public Poste PosteObjA, PosteObjB;
        public double? MetrosLidos;
        public double? Metros;        // pode ser ajustado no pop-up
        public CaboLido Cabo;
        public InfoCabo InfoCabo;
        public Vinculo VinculoA, VinculoB;
        internal bool RevisaoVinculos, SemEstruturaA, SemEstruturaB, TopologiaRevisada;
        public string MotivoVinculo;  // por que a última tentativa de vínculo automático falhou

        /// <summary>Ativo que vai para a obra (com o comprimento ajustado, se houver).</summary>
        public string Ativo
        {
            get
            {
                if (!TemAnotacao) return "";
                if (Metros.HasValue && (!MetrosLidos.HasValue || Math.Abs(Metros.Value - MetrosLidos.Value) > 1e-9))
                    return Anotacoes.ComMetros(AtivoLido, Metros.Value);
                return AtivoLido;
            }
        }

        public bool ParticipaVinculo { get { return TemAnotacao && !Excluido && !ForaDosCalculos && RegrasVinculo.ParticipaVinculo(Operacao); } }

        public IEnumerable<Vinculo> Vinculos
        {
            get
            {
                if (VinculoA != null) yield return VinculoA;
                if (VinculoB != null) yield return VinculoB;
            }
        }
    }

    /// <summary>Texto lido que não é cabo nem poste (vai para Outros como está, sem vínculo).</summary>
    public class Avulso : Elemento
    {
        public Elemento PertoDe;      // segunda anotação perto de um poste/vão que já tem a sua
        public bool PontoDaAnotacao; // ativo independente, no mapa a coordenada é a do texto
    }

    public class Obra
    {
        internal RegrasProjeto RegrasDaRede;
        internal JObj AjustesVinculo = new JObj();
        public JObj Conferidos = new JObj();
        public JObj Associacoes = new JObj();
        public JObj LeituraAnterior;
        public string Nome = "obra";
        public string NumeroObra;     // TASK-020: número de obra do projeto de trabalho (REC); null = ainda não informado (fica o do arquivo)
        public string Projeto = "081";
        public string NomeRegras = "";
        public string FonteDxf, HashLeitor;
        public bool LeituraCadSuite;
        public bool LeituraCombinada;
        public bool LeituraPorTracado;
        public bool IdentificarCerca;
        public bool RevisaoEmPontos { get { return Projeto == "081" && Modo == "ler"; } }
        public string Desenho = "";
        public string Modo = "ler";   // ler | construir
        public string SalvoEm;        // data/hora (local) do último salvar
        public double AlturaTexto = 1; // altura típica dos textos do desenho (tamanho das marcas P1/V1 na tela)
        public List<Poste> Postes = new List<Poste>();
        public List<Vao> Vaos = new List<Vao>();
        public List<Avulso> Avulsos = new List<Avulso>();
        public List<TextoIgnorado> Ignorados = new List<TextoIgnorado>();   // só na memória (não vai para o arquivo)
        // TASK-038: montagem manual no formato do mapa do OrçaCore (ponto = «@nome - comentário» + campos com operação; cabo = linha/trecho + campos)
        public List<PontoMapa> PontosMapa = new List<PontoMapa>();
        public List<CaboMapa> CabosMapa = new List<CaboMapa>();
        public bool? SemRegras;                                              // null = ainda não escolheu; true = texto como está; false = regras do projeto
        public int RedesSemPoste;                                            // linhas nas layers de rede que não passam por poste (descartadas)

        public Poste PostePorNumero(string n) { return n == null ? null : Postes.FirstOrDefault(p => p.Numero == n); }

        /// <summary>O poste e os irmãos dele (outras anotações no mesmo poste).</summary>
        public List<Poste> GrupoDoPoste(Poste p)
        {
            if (p == null) return new List<Poste>();
            string raiz = p.IrmaoDe ?? p.Numero;
            return Postes.Where(x => x.Numero == raiz || x.IrmaoDe == raiz).ToList();
        }
        public Vao VaoPorNumero(string n) { return Vaos.FirstOrDefault(v => v.Numero == n); }

        public Elemento PorNumero(string n)
        {
            if (string.IsNullOrEmpty(n)) return null;
            Elemento e = PostePorNumero(n);
            if (e != null) return e;
            e = VaoPorNumero(n);
            if (e != null) return e;
            return Avulsos.FirstOrDefault(a => a.Numero == n);
        }

        public IEnumerable<Elemento> Elementos
        {
            get
            {
                foreach (Poste p in Postes) yield return p;
                foreach (Vao v in Vaos) yield return v;
                foreach (Avulso a in Avulsos) yield return a;
            }
        }

        public Elemento PorHandle(string handle)
        {
            if (string.IsNullOrEmpty(handle)) return null;
            foreach (Poste p in Postes) if (p.Handle == handle || p.TextoHandle == handle || p.OutrosHandles.Contains(handle)) return p;
            foreach (Vao v in Vaos) if (v.LinhaHandle == handle || v.TextoHandle == handle || (v.LinhaHandle ?? "").Split('+').Contains(handle)) return v;
            foreach (Avulso a in Avulsos) if (a.TextoHandle == handle) return a;
            return null;
        }
    }
}
