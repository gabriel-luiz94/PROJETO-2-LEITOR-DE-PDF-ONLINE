using System;
using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Teigha.Colors;
using Teigha.DatabaseServices;
using Teigha.Geometry;

namespace OrcamentoNanoCAD
{
    public partial class Marcas
    {
        private sealed class FaixaNota
        {
            public TextoDesenho Texto;
            public string Operacao;
            public double[] Caixa;
        }

        // Os códigos são exibidos junto da cor, inclusive quando a linha está em LV.
        private static short CorDaFaixa(string op)
        {
            return op == "X" ? Vermelho : op == "?" ? Laranja : op == null ? Cinza : CorDaOperacao(op);
        }

        internal bool FaixasDaLeitura(Obra obra, Elemento selecionado, Desenho desenho, DesenhoBruto bruto)
        {
            string raiz = selecionado.IrmaoDe ?? selecionado.Numero;
            var grupo = obra.Elementos.Where(e => e.GetType() == selecionado.GetType() && !e.Excluido &&
                (e.IrmaoDe ?? e.Numero) == raiz).ToList();
            var porHandle = desenho.Textos.Where(t => t.Tipo == "TEXT" || t.Tipo == "MTEXT" || t.Tipo == "MLEADER")
                .ToLookup(t => t.Handle, StringComparer.OrdinalIgnoreCase);
            var faixas = new Dictionary<TextoDesenho, FaixaNota>();
            var pecas = PecasDaNota(bruto, grupo.SelectMany(Fontes).Concat(grupo.Select(e => e.OrigemMetros == null ? null : e.OrigemMetros.Handle)));
            foreach (Elemento e in grupo)
            {
                foreach (string fonte in Fontes(e))
                {
                    int parte = e.ParteTexto;
                    string handle = fonte;
                    int i = fonte.LastIndexOf(':');
                    if (i > 0 && int.TryParse(fonte.Substring(i + 1), out parte)) handle = fonte.Substring(0, i);
                    else parte = e.ParteTexto;
                    TextoDesenho t = porHandle[handle].FirstOrDefault(p => p.Parte == parte);
                    if (t == null) continue;
                    string op = e.Operacao ?? "";
                    if (op.TrimStart('*') == "M" && !string.Equals(handle, e.TextoHandle, StringComparison.OrdinalIgnoreCase))
                    {
                        string marca;
                        NotaCompleta.Operacoes(new DesenhoBruto { Entidades = pecas }, new[] { t },
                            LeituraPernambuco.PosicoesDasLinhas(porHandle[handle])).TryGetValue(t, out marca);
                        if (marca == "R") op = "X";
                    }
                    if (!faixas.ContainsKey(t)) faixas.Add(t, new FaixaNota { Texto = t, Operacao = op, Caixa = CaixaDaParte(t, porHandle[handle].Count()) });
                    else if (faixas[t].Operacao != op) faixas[t].Operacao = "?";
                }
            }
            if (faixas.Count == 0) return false;
            var medidas = pecas.Where(p => Construtor.EhComprimento(p.Texto)).SelectMany(p => porHandle[p.Handle])
                .Concat(grupo.Where(e => e.OrigemMetros != null).SelectMany(e => porHandle[e.OrigemMetros.Handle]));
            foreach (TextoDesenho t in medidas)
                if (!faixas.ContainsKey(t)) faixas.Add(t, new FaixaNota { Texto = t, Caixa = CaixaDaParte(t, porHandle[t.Handle].Count()) });

            Vao vao = selecionado as Vao;
            Poste poste = selecionado as Poste;
            Ponto? ponto = poste != null && !string.IsNullOrEmpty(poste.Handle) ? (Ponto?)poste.Ponto : null;
            string etiqueta = vao == null || string.IsNullOrEmpty(vao.Tipo) ? raiz : raiz + " · " + vao.Tipo;
            return MostrarFaixas(etiqueta, obra.AlturaTexto, faixas.Values.ToList(), pecas, grupo.Select(e => e.GuiaUsada),
                ponto, vao == null ? null : vao.Pontos);
        }

        internal bool FaixasDoMapa(Obra obra, string numero, Desenho desenho, DesenhoBruto bruto)
        {
            PontoMapa poste = obra.PontosMapa.FirstOrDefault(x => x.Numero == numero);
            CaboMapa cabo = obra.CabosMapa.FirstOrDefault(x => x.Numero == numero);
            if (poste == null && cabo == null) return false;
            List<string> handles = poste != null ? poste.Textos : cabo.Textos;
            var ids = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
            var textos = desenho.Textos.Where(t => ids.Contains(t.Handle) && (t.Tipo == "TEXT" || t.Tipo == "MTEXT" || t.Tipo == "MLEADER")).ToList();
            var ops = MapaManual.OperacoesDosTextos(textos, poste != null ? poste.Campos : cabo.Campos);
            var faixas = textos.GroupBy(t => t.Handle).SelectMany(g => g.Select(t => new FaixaNota { Texto = t,
                Caixa = CaixaDaParte(t, g.Count()), Operacao = ops.ContainsKey(t.Handle) ? ops[t.Handle] : null })).ToList();
            Ponto? ponto = poste != null && !string.IsNullOrEmpty(poste.Handle) ? (Ponto?)new Ponto(poste.X, poste.Y) : null;
            return MostrarFaixas(poste != null ? poste.NomeFinal : numero, obra.AlturaTexto, faixas, PecasDaNota(bruto, handles),
                Enumerable.Empty<List<Ponto>>(), ponto, cabo == null ? null : cabo.Pontos);
        }

        private static IEnumerable<string> Fontes(Elemento e)
        {
            return new[] { e.TextoHandle }.Concat(e.FontesMontagem).Where(h => !string.IsNullOrEmpty(h));
        }

        private static List<EntidadeBruta> PecasDaNota(DesenhoBruto bruto, IEnumerable<string> fontes)
        {
            var ids = new HashSet<string>(fontes.Where(h => !string.IsNullOrEmpty(h)).Select(h => h.Split(':')[0]), StringComparer.OrdinalIgnoreCase);
            var guids = new HashSet<string>(bruto.Entidades.Where(e => ids.Contains(e.Handle)).Select(e => LeituraCadSuite.Campo(e, "GUID")).Where(g => g.Length != 0), StringComparer.OrdinalIgnoreCase);
            var alvos = new HashSet<string>(bruto.Entidades.Where(e => ids.Contains(e.Handle) && LeituraCadSuite.Campo(e, "GUID") == "")
                .Select(e => LeituraCadSuite.Campo(e, "HANDLE")).Where(g => g.Length != 0), StringComparer.OrdinalIgnoreCase);
            return bruto.Entidades.Where(e => !e.Invisivel && (ids.Contains(e.Handle) || ids.Contains(e.NotaDaGuia) ||
                guids.Contains(LeituraCadSuite.Campo(e, "GUID")) || alvos.Contains(LeituraCadSuite.Campo(e, "HANDLE")))).ToList();
        }

        private static double[] CaixaDaParte(TextoDesenho t, int partes)
        {
            var caixa = (double[])MapaManual.CaixasDosTextos(new[] { t })[0].Clone();
            if (t.Tipo == "MTEXT" && partes > 1)
            {
                double altura = (caixa[3] - caixa[1]) / partes;
                caixa[3] -= Math.Min(t.Parte, partes - 1) * altura;
                caixa[1] = caixa[3] - altura;
            }
            return caixa;
        }

        private static IEnumerable<FaixaNota> FaixasContinuas(List<FaixaNota> faixas)
        {
            foreach (var texto in faixas.GroupBy(f => f.Texto.Handle))
            {
                FaixaNota faixa = null;
                int anterior = -2;
                foreach (FaixaNota parte in texto.OrderBy(f => f.Texto.Parte))
                {
                    if (faixa != null && anterior + 1 == parte.Texto.Parte && faixa.Operacao == parte.Operacao)
                        faixa.Caixa[1] = Math.Min(faixa.Caixa[1], parte.Caixa[1]);
                    else
                    {
                        if (faixa != null) yield return faixa;
                        faixa = new FaixaNota { Operacao = parte.Operacao, Caixa = (double[])parte.Caixa.Clone() };
                    }
                    anterior = parte.Texto.Parte;
                }
                if (faixa != null) yield return faixa;
            }
        }

        private bool MostrarFaixas(string etiqueta, double altura, List<FaixaNota> faixas, List<EntidadeBruta> pecas,
            IEnumerable<List<Ponto>> guiasLidas, Ponto? poste, List<Ponto> vao)
        {
            if (faixas.Count == 0) return false;
            double h = Math.Max(altura, 0.01);
            var caixa = new[] { faixas.Min(f => f.Caixa[0]) - h * 0.35, faixas.Min(f => f.Caixa[1]) - h * 0.35,
                faixas.Max(f => f.Caixa[2]) + h * 0.35, faixas.Max(f => f.Caixa[3]) + h * 0.35 };
            foreach (FaixaNota faixa in FaixasContinuas(faixas).Where(f => !string.IsNullOrEmpty(f.Operacao)))
            {
                short cor = CorDaFaixa(faixa.Operacao);
                double[] f = faixa.Caixa;
                FundoDaFaixa(f, cor);
                Add(new Line(new Point3d(f[0] - h * 0.12, f[1], 0), new Point3d(f[0] - h * 0.12, f[3], 0)), cor);
                Rotulo(faixa.Operacao, new Point3d(caixa[2] + h * 0.42, (f[1] + f[3]) / 2 - h * 0.25, 0), h * 0.56, cor);
            }
            var a = new Point3d(caixa[0], caixa[1], 0);
            var b = new Point3d(caixa[2], caixa[1], 0);
            var c = new Point3d(caixa[2], caixa[3], 0);
            var d = new Point3d(caixa[0], caixa[3], 0);
            Tracejado(a, b, h * 1.2, Ciano); Tracejado(b, c, h * 1.2, Ciano);
            Tracejado(c, d, h * 1.2, Ciano); Tracejado(d, a, h * 1.2, Ciano);
            if (poste.HasValue) etiqueta += " · Poste";
            Rotulo(etiqueta, new Point3d(caixa[0] + h * 0.25, caixa[3] + h * 0.5, 0), h * 0.75, Ciano);

            bool temVao = vao != null && vao.Count > 1;
            if (poste.HasValue)
            {
                Circulo(poste.Value.X, poste.Value.Y, h, Ciano);
                Circulo(poste.Value.X, poste.Value.Y, h * 1.6, Ciano);
            }
            if (temVao)
            {
                Caminho(vao, Ciano);
                Circulo(vao[0].X, vao[0].Y, h * 0.5, Ciano);
                Ponto fim = vao[vao.Count - 1];
                Circulo(fim.X, fim.Y, h * 0.5, Ciano);
            }
            if (!poste.HasValue && !temVao) return true;
            Func<Ponto, double> distancia = p => poste.HasValue ? p.Dist(poste.Value) : Geometria.Projetar(p, vao).Distancia;
            var guias = guiasLidas.Concat(faixas.SelectMany(f => f.Texto.Guias))
                .Concat(pecas.Where(e => e.NotaDaGuia != null || LeituraCadSuite.Campo(e, "PAPEL") == "LINHA" ||
                    LeituraCadSuite.Campo(e, "PAPEL") == "GUIA").Select(e => e.Pontos));
            var guia = guias.Where(g => g != null && g.Count >= 2).Select(g => distancia(g[0]) < distancia(g[g.Count - 1]) ? g.AsEnumerable().Reverse().ToList() : g)
                .Where(g => distancia(g[g.Count - 1]) <= h * 2 && faixas.Any(f => f.Texto.Distancia(g[0]) <= h * 3))
                .OrderBy(g => distancia(g[g.Count - 1])).FirstOrDefault();
            if (guia != null)
            {
                Caminho(guia, Ciano);
                Point3d ponta = P(guia[guia.Count - 1]);
                Vector3d delta = ponta - P(guia[guia.Count - 2]);
                double comprimento = delta.Length;
                if (comprimento > 1e-8)
                {
                    double tamanho = Math.Min(h * 0.8, comprimento * 0.4);
                    Vector3d direcao = delta / comprimento;
                    Point3d baseSeta = ponta - direcao * tamanho;
                    Vector3d lado = new Vector3d(-direcao.Y, direcao.X, 0) * (tamanho * 0.45);
                    Add(new Line(ponta, baseSeta + lado), Ciano);
                    Add(new Line(ponta, baseSeta - lado), Ciano);
                }
            }
            return true;
        }

        private void FundoDaFaixa(double[] f, short cor)
        {
#if !SEM_TRANSIENTES
            if (_vetores || Compat.Falta(RecursoTransientes)) return;
            Compat.Tentar("faixas translúcidas da revisão", () =>
            {
                var fundo = new Solid(new Point3d(f[0], f[1], 0), new Point3d(f[2], f[1], 0),
                    new Point3d(f[0], f[3], 0), new Point3d(f[2], f[3], 0));
                try { fundo.Transparency = new Transparency(42); }
                catch { fundo.Dispose(); throw; }
                Add(fundo, cor);
            });
#endif
        }
    }
}
