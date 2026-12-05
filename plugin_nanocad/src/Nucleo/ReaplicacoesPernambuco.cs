using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OrcamentoNanoCAD.Nucleo
{
    /// <summary>Reconcilia as duas marcas do reaproveitamento de um ativo. A reinstalação é a linha M da obra.</summary>
    internal static class ReaplicacoesPernambuco
    {
        private sealed class Item<T> where T : Elemento
        {
            public T Linha;
            public string Texto;
            public string Codigo;
            public double? Metros;
            public bool Pareado;
            public string Ponto;
            public string Destino;
        }

        private static IEnumerable<Item<T>> Itens<T>(T linha) where T : Elemento
        {
            Vao v = linha as Vao;
            if (v != null)
            {
                yield return new Item<T> { Linha = linha, Ponto = linha.IrmaoDe ?? linha.Numero, Texto = v.AtivoLido, Codigo = Codigo(MapaManual.SemMetragem(v.AtivoLido)), Metros = v.Metros };
                yield break;
            }
            foreach (string texto in Anotacoes.DividirItens(linha.AtivoLido))
                yield return new Item<T> { Linha = linha, Ponto = linha.IrmaoDe ?? linha.Numero, Texto = texto, Codigo = Codigo(texto) };
        }

        private static string Codigo(string texto)
        {
            return Regex.Replace(MotorLeitor.LimparTexto(texto).ToUpperInvariant(), @"\s+", " ").Trim();
        }

        internal static bool LayerNeutra(string layer)
        {
            string s = (layer ?? "").Trim().ToUpperInvariant();
            return s == "0" || s == "NEUTRA" || s == "NEUTRO";
        }

        private static string Operacao(Elemento linha) { return (linha.Operacao ?? "").TrimStart('*'); }

        private static bool Compativel<T>(Item<T> a, Item<T> b) where T : Elemento
        {
            return a.Codigo == b.Codigo && (!a.Metros.HasValue || !b.Metros.HasValue || Math.Abs(a.Metros.Value - b.Metros.Value) < 0.01);
        }

        private static void RegistrarOrigem(Elemento reaplicando, Elemento riscado)
        {
            if (string.IsNullOrEmpty(riscado.TextoHandle)) return;
            string origem = riscado.TextoHandle + ":" + riscado.ParteTexto;
            if (!reaplicando.FontesMontagem.Contains(origem)) reaplicando.FontesMontagem.Add(origem);
        }

        internal static void Conferir<T>(List<T> linhas) where T : Elemento
        {
            var grupos = linhas.Where(l => l.TemAnotacao).GroupBy(l => l.IrmaoDe ?? l.Numero).ToList();
            var reaplicacoes = grupos.SelectMany(g => g.Where(l => Operacao(l) == "M")).SelectMany(Itens).ToList();
            var reinstalacoes = reaplicacoes.Where(x => x.Linha.MarcaOperacao == "M").ToLookup(x => x.Codigo);
            var riscadoPorPonto = grupos.SelectMany(g => g.Where(l => Operacao(l) == "R" && l.MarcaOperacao == "R"))
                .SelectMany(Itens).ToLookup(x => x.Ponto);

            foreach (var espelho in riscadoPorPonto.SelectMany(g => g)
                .OrderByDescending(x => x.Linha.ContraparteReaplicacao)
                .ThenByDescending(x => (LeituraCadSuite.OperacaoDaLayer(x.Linha.TextoLayer) ?? "").TrimStart('*') == "M")
                .ThenBy(x => x.Linha.TextoY ?? double.MaxValue))
            {
                var par = reinstalacoes[espelho.Codigo].Where(m => !m.Pareado && m.Ponto == espelho.Ponto && Compativel(espelho, m))
                    .OrderByDescending(m => m.Metros == espelho.Metros)
                    .ThenByDescending(m => m.Linha.Operacao.StartsWith("*", StringComparison.Ordinal) == espelho.Linha.Operacao.StartsWith("*", StringComparison.Ordinal))
                    .ThenBy(m => Math.Abs((espelho.Linha.TextoY ?? 0) - (m.Linha.TextoY ?? 0))).FirstOrDefault();
                if (par == null) continue;
                espelho.Pareado = par.Pareado = true;
                RegistrarOrigem(par.Linha, espelho.Linha);
            }

            var origensExternas = riscadoPorPonto.SelectMany(g => g).Where(x => !x.Pareado &&
                (LayerNeutra(x.Linha.TextoLayer) || x.Linha.ContraparteReaplicacao)).ToLookup(x => x.Codigo);
            foreach (var origem in origensExternas.SelectMany(g => g))
            {
                var destinos = reinstalacoes[origem.Codigo].Where(m => !m.Pareado && m.Ponto != origem.Ponto && Compativel(origem, m)).Take(2).ToList();
                if (destinos.Count != 1) continue;
                var destino = destinos[0];
                if (origensExternas[origem.Codigo].Count(x => x.Ponto != destino.Ponto && Compativel(x, destino)) != 1) continue;
                origem.Destino = destino.Ponto;
                destino.Pareado = true;
                RegistrarOrigem(destino.Linha, origem.Linha);
            }

            foreach (var grupo in grupos)
            {
                var riscados = riscadoPorPonto[grupo.Key].ToList();
                if (riscados.Count == 0) continue;
                foreach (var itens in riscados.GroupBy(x => x.Linha))
                {
                    T linha = itens.Key;
                    var restantes = itens.Where(x => !x.Pareado).ToList();
                    if (restantes.Count != itens.Count())
                    {
                        Construtor.AplicarAtivo(linha, string.Join(", ", restantes.Select(x => x.Texto).ToArray()));
                        Poste poste = linha as Poste;
                        if (poste != null) linha.Entidade = poste.Lido.CodigoPoste == null ? "ESTRUTURA" : "POSTE";
                    }
                    var externos = restantes.Where(x => x.Destino != null).ToList();
                    if (externos.Count == 0) continue;
                    T origem = Separar(linhas, linha, restantes.Where(x => x.Destino == null), externos);
                    origem.Operacao = origem.OperacaoLida = "F";
                    origem.Congelada = true;
                    origem.MensagensFixas.Add("Pernambuco: reaplicação em outro local a conferir. Origem lançada como F. Possível destino: " +
                        string.Join(", ", externos.Select(x => x.Destino).Distinct().ToArray()) + ".");
                }

                var vazias = riscados.Select(x => x.Linha).Distinct().Where(l => !l.TemAnotacao).ToList();
                if (vazias.Count == 0) continue;
                T raiz = vazias.FirstOrDefault(l => l.IrmaoDe == null);
                if (raiz != null)
                {
                    T novaRaiz = grupo.First(l => l.TemAnotacao && Operacao(l) == "M");
                    // Mantém o número do objeto e as referências dos vãos ao poste.
                    string anterior = novaRaiz.Numero;
                    novaRaiz.Numero = raiz.Numero;
                    novaRaiz.IrmaoDe = null;
                    Poste poste = novaRaiz as Poste, origem = raiz as Poste;
                    if (poste != null) poste.OutrosHandles.AddRange(origem.OutrosHandles.Where(h => !poste.OutrosHandles.Contains(h)).ToList());
                    int i = linhas.IndexOf(raiz), j = linhas.IndexOf(novaRaiz);
                    linhas[i] = novaRaiz;
                    linhas[j] = raiz;
                    raiz.Numero = anterior;
                }
                foreach (T removida in vazias) linhas.Remove(removida);
            }

            foreach (var grupo in reaplicacoes.GroupBy(x => x.Linha))
            {
                var semOrigem = grupo.Where(x => !x.Pareado).ToList();
                if (semOrigem.Count == 0) continue;
                T retirada = Separar(linhas, grupo.Key, grupo.Where(x => x.Pareado), semOrigem);
                retirada.Operacao = retirada.OperacaoLida = retirada.Operacao.StartsWith("*", StringComparison.Ordinal) ? "*R" : "R";
                retirada.Congelada = false;
                retirada.MensagensFixas.Add("Pernambuco: reaplicação sem a outra anotação confirmada. Classificada como remoção.");
            }
        }

        private static T Separar<T>(List<T> linhas, T linha, IEnumerable<Item<T>> manter, List<Item<T>> mover) where T : Elemento
        {
            var restantes = manter.ToList();
            if (restantes.Count == 0) return linha;
            // Um vão tem um cabo por linha. Só uma nota de poste pode conter itens com destinos diferentes.
            Poste original = (Poste)(Elemento)linha;
            string raiz = original.IrmaoDe ?? original.Numero;
            var nova = new Poste { Numero = MapaManual.ProximoNumero(linhas.Select(p => p.Numero), raiz + "."), IrmaoDe = raiz,
                Handle = original.Handle, Bloco = original.Bloco, X = original.X, Y = original.Y, GuiaUsada = original.GuiaUsada,
                TextoHandle = original.TextoHandle, ParteTexto = original.ParteTexto, TextoOriginal = original.TextoOriginal,
                TextoLayer = original.TextoLayer, TextoCor = original.TextoCor, TextoX = original.TextoX, TextoY = original.TextoY,
                OrdemLeitor = original.OrdemLeitor, MarcaOperacao = original.MarcaOperacao,
                Operacao = original.Operacao, OperacaoLida = original.OperacaoLida };
            nova.MensagensFixas.AddRange(original.MensagensFixas);
            Construtor.AplicarAtivo(original, string.Join(", ", restantes.Select(x => x.Texto).ToArray()));
            original.Entidade = original.Lido.CodigoPoste == null ? "ESTRUTURA" : "POSTE";
            Construtor.AplicarAtivo(nova, string.Join(", ", mover.Select(x => x.Texto).ToArray()));
            nova.Entidade = nova.Lido.CodigoPoste == null ? "ESTRUTURA" : "POSTE";
            linhas.Add((T)(Elemento)nova);
            return (T)(Elemento)nova;
        }
    }
}
