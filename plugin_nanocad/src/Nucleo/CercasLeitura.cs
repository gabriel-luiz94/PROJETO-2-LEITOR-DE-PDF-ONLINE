using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OrcamentoNanoCAD.Nucleo
{
    internal static class CercasLeitura
    {
        private static readonly Regex Tipo = new Regex(@"^ATR-CERCA-(?:PL|TR|POR)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Fios = new Regex(@"^[1-9][0-9]*\s*F(?:\s*[A-Z]{1,3})?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static void Juntar(Desenho desenho, List<TextoLido> oficiais)
        {
            var pares = desenho.Textos.Where(t => t.Tipo == "MTEXT" && !string.IsNullOrEmpty(t.Handle))
                .GroupBy(t => t.Handle, StringComparer.OrdinalIgnoreCase)
                .Where(g => g.Count() == 2).Select(g => g.OrderBy(t => t.Parte).ToArray())
                .Where(p => p[1].Parte == p[0].Parte + 1 && Tipo.IsMatch(Limpo(p[0].Texto)) && Fios.IsMatch(Limpo(p[1].Texto)))
                .ToList();
            foreach (TextoLido lido in oficiais ?? Enumerable.Empty<TextoLido>())
            {
                if (!string.IsNullOrEmpty(lido.T.Handle)) continue;
                var candidatos = pares.SelectMany(p => p).Where(t => Limpo(t.Texto) == Limpo(lido.T.Texto) &&
                    string.Equals(t.Layer, lido.T.Layer, StringComparison.OrdinalIgnoreCase) &&
                    new Ponto(t.X, t.Y).Dist(new Ponto(lido.T.X, lido.T.Y)) <= Math.Max(0.01, t.Altura * 2)).Take(2).ToList();
                if (candidatos.Count == 1) lido.T = candidatos[0];
            }
            foreach (TextoDesenho[] par in pares)
            {
                TextoDesenho tipo = par[0], fios = par[1];
                tipo.Texto = Limpo(tipo.Texto) + "-" + Regex.Replace(Limpo(fios.Texto), @"\s+", "");
                tipo.CercaIdentificada = true;
                desenho.Textos.Remove(fios);
                if (oficiais == null) continue;

                var linhas = oficiais.Where(l => string.Equals(l.T.Handle, tipo.Handle, StringComparison.OrdinalIgnoreCase)).ToList();
                TextoLido principal = linhas.FirstOrDefault(l => l.T.Parte == tipo.Parte);
                if (principal == null) { principal = new TextoLido { R = new ResultadoLeitor() }; oficiais.Add(principal); }
                oficiais.RemoveAll(l => l != principal && linhas.Contains(l));
                principal.T = tipo;
                principal.R.Ativo = tipo.Texto;
                principal.R.Entidade = "ESTRUTURA";
                if (MapaManual.NormalizarOperacao(principal.R.Operacao) == null)
                    principal.R.Operacao = LeituraCadSuite.OperacaoDaLayer(tipo.Layer) ?? "F";
            }
        }

        private static string Limpo(string texto)
        {
            return MotorLeitor.LimparTexto(texto ?? "").Trim().ToUpperInvariant();
        }
    }
}
