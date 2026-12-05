using System;
using System.Collections.Generic;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    /// <summary>Reconhece as marcas gráficas do «Estruturar nota» do OrçaView na seleção manual.</summary>
    internal static class NotaCompleta
    {
        public static bool EhPeca(EntidadeBruta e)
        {
            switch (e.Tipo)
            {
                case "TEXT": case "MTEXT": case "MLEADER": case "LEADER":
                case "LINE": case "LWPOLYLINE": case "POLYLINE": return true;
                default: return false;
            }
        }

        private static double[] Caixa(IEnumerable<Ponto> pontos)
        {
            return new[] { pontos.Min(p => p.X), pontos.Min(p => p.Y), pontos.Max(p => p.X), pontos.Max(p => p.Y) };
        }

        private static bool Contem(double[] caixa, Ponto p)
        {
            return p.X >= caixa[0] && p.X <= caixa[2] && p.Y >= caixa[1] && p.Y <= caixa[3];
        }

        private static double ProdutoVetorial(double ax, double ay, double bx, double by)
        {
            return ax * by - ay * bx;
        }

        private static bool FormaX(IList<Ponto> a, IList<Ponto> b)
        {
            double dx = a[1].X - a[0].X, dy = a[1].Y - a[0].Y;
            double ex = b[1].X - b[0].X, ey = b[1].Y - b[0].Y;
            if (dx * dy * ex * ey >= 0) return false;
            double det = ProdutoVetorial(dx, dy, ex, ey);
            if (Math.Abs(det) < 1e-9) return false;
            double qx = b[0].X - a[0].X, qy = b[0].Y - a[0].Y;
            double t = ProdutoVetorial(qx, qy, ex, ey) / det;
            double u = ProdutoVetorial(qx, qy, dx, dy) / det;
            return t >= 0.15 && t <= 0.85 && u >= 0.15 && u <= 0.85;
        }

        public static Dictionary<TextoDesenho, string> Operacoes(DesenhoBruto nota, IList<TextoDesenho> textos,
            Func<TextoDesenho, Ponto> posicao = null, HashSet<TextoDesenho> bolaoSimples = null)
        {
            var saida = new Dictionary<TextoDesenho, string>();
            if (nota == null || textos.Count == 0) return saida;
            var baloes = nota.Entidades.Where(e => (e.Tipo == "LWPOLYLINE" || e.Tipo == "POLYLINE")
                    && e.Pontos.Count >= 4 && e.Pontos[0].Dist(e.Pontos[e.Pontos.Count - 1]) < 1e-8)
                .Select(e => Caixa(e.Pontos)).OrderBy(c => (c[2] - c[0]) * (c[3] - c[1])).ToList();
            var linhas = nota.Entidades.Where(e => e.NotaDaGuia == null && e.Pontos.Count == 2
                    && (e.Tipo == "LINE" || e.Tipo == "LWPOLYLINE" || e.Tipo == "POLYLINE"))
                .Select(e => e.Pontos).ToList();
            var cruzes = new List<double[]>();
            for (int i = 0; i < linhas.Count; i++)
                for (int j = i + 1; j < linhas.Count; j++)
                    if (FormaX(linhas[i], linhas[j]))
                        cruzes.Add(Caixa(linhas[i].Concat(linhas[j])));

            var partes = textos.Where(t => !string.IsNullOrEmpty(t.Handle)).ToLookup(t => t.Handle);
            foreach (TextoDesenho texto in textos)
            {
                Ponto p = texto.Centro;
                int total = partes[texto.Handle].Count();
                // O CAD fornece uma caixa para o MTEXT inteiro; distribui os parágrafos nessa caixa.
                if (posicao != null) p = posicao(texto);
                else if (total > 1 && texto.Caixa != null)
                    p.Y = texto.Caixa[3] - (texto.Parte + 0.5) * (texto.Caixa[3] - texto.Caixa[1]) / total;

                if (cruzes.Any(c => Contem(c, p)))
                {
                    saida[texto] = "R";
                    continue;
                }

                double[] balao = baloes.FirstOrDefault(c => Contem(c, p));
                if (balao == null) continue;
                double h = texto.Altura > 0 ? texto.Altura : 1;
                var divisoria = linhas.FirstOrDefault(l =>
                    Math.Abs(l[1].Y - l[0].Y) < h * 0.15 &&
                    l[0].Y > balao[1] && l[0].Y < balao[3] &&
                    Math.Min(l[0].X, l[1].X) <= balao[0] + h &&
                    Math.Max(l[0].X, l[1].X) >= balao[2] - h &&
                    Math.Min(l[0].X, l[1].X) >= balao[0] - h &&
                    Math.Max(l[0].X, l[1].X) <= balao[2] + h);
                saida[texto] = divisoria != null && p.Y < divisoria[0].Y ? "M" : "I";
                if (divisoria == null && bolaoSimples != null) bolaoSimples.Add(texto);
            }

            return saida;
        }
    }
}
