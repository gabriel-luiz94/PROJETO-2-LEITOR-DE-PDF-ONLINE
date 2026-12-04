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
            var reinstalacoes = grupos.SelectMany(g => g.Where(l => Operacao(l) == "M" &&
                (l.MarcaOperacao == "M" || (l.MarcaOperacao == null && (LeituraCadSuite.OperacaoDaLayer(l.TextoLayer) ?? "").TrimStart('*') == "M"))))
                .SelectMany(Itens).ToLookup(x => x.Codigo);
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
                    if (restantes.Count == 0 || !LayerNeutra(linha.TextoLayer)) continue;
                    linha.Operacao = linha.OperacaoLida = "F";
                    linha.Congelada = true;
                    var destinos = restantes.SelectMany(x => reinstalacoes[x.Codigo].Where(m => !m.Pareado && m.Ponto != x.Ponto && Compativel(x, m)))
                        .Select(m => m.Ponto).Distinct().ToList();
                    string sugestao = destinos.Count == 1 ? " Possível destino: " + destinos[0] + "." : "";
                    linha.MensagensFixas.Add("Pernambuco: reaplicação em outro local a conferir. Texto riscado em layer neutra, lançado como F." + sugestao);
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
        }
    }
}
