using System;
using System.Collections.Generic;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    internal static class PostesCopiadosCadSuite
    {
        internal const string GuiaPendente = "GUID CADSUITE compartilhado por postes em posições diferentes. Confira a guia para identificar o poste desta nota.";
        internal static bool EhSimbolo(EntidadeBruta e)
        {
            string papel = LeituraCadSuite.Campo(e, "PAPEL");
            return (e.Tipo == "INSERT" && papel == "POSTE") || (e.Tipo == "CIRCLE" && papel == "PONTO_POSTE");
        }

        internal static List<List<EntidadeBruta>> Separar(List<EntidadeBruta> grupo, ILookup<string, TextoDesenho> textos,
            IEnumerable<LinhaDesenho> linhas, ConfigLeitura regras, double altura, List<TextoIgnorado> pendentes)
        {
            double tolerancia = Math.Max(0.02, Math.Min(0.5, altura * 0.5));
            var pontos = new List<List<EntidadeBruta>>();
            foreach (EntidadeBruta simbolo in grupo.Where(EhSimbolo).OrderBy(e => e.Tipo != "INSERT"))
            {
                List<EntidadeBruta> mesmo = pontos.FirstOrDefault(p => Posicao(p[0]).Dist(Posicao(simbolo)) <= tolerancia);
                if (mesmo == null) pontos.Add(new List<EntidadeBruta> { simbolo });
                else mesmo.Add(simbolo);
            }
            if (pontos.Count < 2) return new List<List<EntidadeBruta>> { grupo };

            var guias = grupo.Where(e => !e.Invisivel && e.Pontos.Count >= 2)
                .Select(e => e.Pontos).Concat(linhas.Where(l => l.Leader ||
                    (regras.PodeSerGuia(l.Layer) && regras.ClassificarRede(l.Layer, l.Cor) == null)).Select(l => l.Pontos))
                .Where(l => l.Count >= 2 && l[0].Dist(l[l.Count - 1]) > tolerancia).Distinct().ToList();
            var notas = grupo.Where(e => e.Tipo == "TEXT" || e.Tipo == "MTEXT" || e.Tipo == "MLEADER")
                .Where(e => !e.Invisivel && textos[e.Handle].Any()).ToList();
            var ambiguas = new HashSet<EntidadeBruta>();
            var atribuidas = new Dictionary<EntidadeBruta, List<EntidadeBruta>>();
            foreach (EntidadeBruta nota in notas)
            {
                TextoDesenho texto = textos[nota.Handle].First();
                var guiasDaNota = guias.Concat(textos[nota.Handle].SelectMany(t => t.Guias))
                    .Where(g => g.Count >= 2 && (texto.Distancia(g[0]) <= altura * 1.25 ||
                        texto.Distancia(g[g.Count - 1]) <= altura * 1.25)).ToList();
                var destinosGuia = pontos.Where(p => guiasDaNota.Any(g => Liga(g, texto, p, altura, tolerancia))).Take(2).ToList();
                if (destinosGuia.Count == 1) atribuidas.Add(nota, destinosGuia[0]);
                if (destinosGuia.Count > 1) ambiguas.Add(nota);
                if (destinosGuia.Count != 0) continue;

                var destino = pontos.Where(p => p.Any(e => textos[nota.Handle].Any(t =>
                    !string.IsNullOrEmpty(t.AlvoLeitura) && string.Equals(t.AlvoLeitura, e.Handle, StringComparison.OrdinalIgnoreCase)))).Take(2).ToList();
                if (destino.Count == 1) atribuidas.Add(nota, destino[0]);
                if (destino.Count > 1) ambiguas.Add(nota);
            }

            // Uma etiqueta e os demais parágrafos podem ficar ao lado da nota que recebe a guia.
            var referencias = atribuidas.ToList();
            foreach (EntidadeBruta nota in notas.Where(e => !atribuidas.ContainsKey(e)))
            {
                var proximos = referencias.Select(r => new { Ponto = r.Value, D = Posicao(nota).Dist(Posicao(r.Key)) })
                    .GroupBy(r => r.Ponto).Select(g => new { Ponto = g.Key, D = g.Min(x => x.D) })
                    .Where(r => r.D <= 3 * altura).OrderBy(r => r.D).Take(2).ToList();
                if (!ambiguas.Contains(nota) && proximos.Count > 0 && (proximos.Count == 1 || proximos[1].D - proximos[0].D > tolerancia))
                    atribuidas.Add(nota, proximos[0].Ponto);
                else
                    foreach (TextoDesenho t in textos[nota.Handle])
                        pendentes.Add(new TextoIgnorado { Handle = t.Handle, Parte = t.Parte, Texto = t.Texto, X = t.X, Y = t.Y,
                            Layer = t.Layer, Cor = t.Cor, Tipo = t.Tipo,
                            Motivo = GuiaPendente });
            }
            foreach (var par in atribuidas) par.Value.Add(par.Key);
            foreach (EntidadeBruta peca in grupo.Where(e => !e.Invisivel && e.Pontos.Count >= 2 &&
                e.Tipo != "MTEXT" && e.Tipo != "TEXT" && e.Tipo != "MLEADER" && !EhSimbolo(e)))
            {
                var vizinhas = atribuidas.Select(x => new { Ponto = x.Value, D = Geometria.Projetar(textos[x.Key.Handle].First().Centro, peca.Pontos).Distancia })
                    .GroupBy(x => x.Ponto).Select(g => new { Ponto = g.Key, D = g.Min(x => x.D) })
                    .Where(x => x.D <= 4 * altura).OrderBy(x => x.D).Take(2).ToList();
                if (vizinhas.Count > 0 && (vizinhas.Count == 1 || vizinhas[1].D - vizinhas[0].D > tolerancia))
                    vizinhas[0].Ponto.Add(peca);
            }
            return pontos;
        }

        private static Ponto Posicao(EntidadeBruta e) { return new Ponto(e.X, e.Y); }

        private static bool Liga(List<Ponto> guia, TextoDesenho texto, List<EntidadeBruta> ponto, double altura, double tolerancia)
        {
            Ponto a = guia[0], b = guia[guia.Count - 1];
            return (texto.Distancia(a) <= altura * 1.25 && ponto.Any(e => Posicao(e).Dist(b) <= tolerancia)) ||
                (texto.Distancia(b) <= altura * 1.25 && ponto.Any(e => Posicao(e).Dist(a) <= tolerancia));
        }
    }
}
