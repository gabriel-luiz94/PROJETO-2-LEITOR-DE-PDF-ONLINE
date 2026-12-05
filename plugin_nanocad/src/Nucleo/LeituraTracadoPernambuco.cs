using System;
using System.Collections.Generic;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    internal static class LeituraTracadoPernambuco
    {
        internal static void ConfigurarRede(Desenho desenho, ConfigLeitura regras)
        {
            foreach (LinhaDesenho linha in desenho.Linhas.Where(l => !l.Leader))
            {
                string nivel = regras.TipoPelaLayer(linha.Layer) ?? NivelDaLayerDeCabo(linha.Layer);
                // Cor sozinha também aparece no X das notas e na geometria de apoio.
                if (nivel != null && nivel == ConfigLeitura.TipoPelaCor(linha.Cor)) linha.RedePeloTracado = nivel;
            }
        }

        internal static string NivelDaLayerDeCabo(string layer)
        {
            if (string.Equals(layer, "CABO_MT", StringComparison.OrdinalIgnoreCase)) return "MT";
            if (string.Equals(layer, "CABO_BT", StringComparison.OrdinalIgnoreCase)) return "BT";
            return null;
        }

        private static string TipoDeTraco(string tipo)
        {
            string nome = (tipo ?? "").Trim().ToUpperInvariant();
            if (nome == "CONTINUOUS" || nome == "CONTINUO" || nome == "CONTÍNUO") return "contínuo";
            if (nome.StartsWith("DASHED", StringComparison.Ordinal) || nome.StartsWith("TRACEJ", StringComparison.Ordinal)) return "tracejado";
            return null;
        }

        internal static bool EhTracejado(string tipo) { return TipoDeTraco(tipo) == "tracejado"; }

        internal static void Conferir(Obra obra, DesenhoBruto bruto, Desenho desenho)
        {
            var entidades = bruto.Entidades.Where(e => !e.Invisivel && e.Pontos.Count >= 2).ToList();
            var linhas = entidades.ToLookup(e => e.Handle, StringComparer.OrdinalIgnoreCase);
            var textos = desenho.Textos.ToLookup(t => t.Handle, StringComparer.OrdinalIgnoreCase);
            var posicao = LeituraPernambuco.PosicoesDasLinhas(desenho.Textos);
            foreach (var grupo in obra.Vaos.Where(v => v.TemAnotacao && !string.IsNullOrEmpty(v.LinhaHandle)).GroupBy(v => v.IrmaoDe ?? v.Numero))
            {
                string[] ids = grupo.SelectMany(v => v.LinhaHandle.Split('+')).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
                var fontes = ids.Select(h => linhas[h].FirstOrDefault()).ToList();
                if (fontes.Any(e => e == null)) continue;
                var tipos = fontes.Select(e => TipoDeTraco(e.TipoLinha)).Distinct().ToList();
                string traco = tipos.Count == 1 ? tipos[0] : null;
                var niveis = fontes.Select(e => ConfigLeitura.TipoPelaCor(MontadorDesenho.Cor(e.Cor, e.Layer, bruto, null))).Distinct().ToList();
                string nivel = niveis.Count == 1 ? niveis[0] : null;
                bool troca = traco == "tracejado" && !grupo.Any(v => v.MarcaOperacao == "M") && grupo.Any(v => v.MarcaOperacao == "R") &&
                    grupo.Any(v => v.MarcaOperacao == "I" && textos[v.TextoHandle].Where(t => t.Parte == v.ParteTexto)
                        .Any(t => DentroDeBolaoSimples(t, posicao, entidades)));

                foreach (Vao vao in grupo)
                {
                    if (nivel != null && nivel != vao.Tipo)
                        vao.MensagensFixas.Add("Pernambuco: a cor do traçado indica " + nivel + ", mas a leitura indica " + vao.Tipo + ". Confira a rede.");
                    if (troca && (vao.MarcaOperacao == "I" || vao.MarcaOperacao == "R"))
                    {
                        vao.MensagensFixas.Add("Pernambuco: substituição no vão. A linha tracejada tem instalação em bolha sem divisória e remoção dentro do X.");
                        continue;
                    }
                    ConferirOperacao(vao, traco);
                }
            }
        }

        private static void ConferirOperacao(Vao vao, string traco)
        {
            string op = (vao.Operacao ?? "").TrimStart('*');
            if (traco == "contínuo" && op == "I" && vao.MarcaOperacao == null)
            {
                vao.Operacao = vao.OperacaoLida = "F";
                vao.Congelada = true;
                vao.MensagensFixas.Add("Pernambuco: operação I → F por traçado contínuo e ausência de bolha de instalação.");
            }
            else if (traco == "contínuo" && (op == "I" || op == "M"))
                vao.MensagensFixas.Add("Pernambuco: o traçado contínuo diverge da nota de instalação ou reaplicação. Confira a operação.");
            else if (traco == "tracejado" && (op == "F" || op == "R"))
                vao.MensagensFixas.Add("Pernambuco: operação a conferir. O traçado é tracejado e falta a marca de instalação ou reaplicação.");
        }

        private static bool DentroDeBolaoSimples(TextoDesenho t, Func<TextoDesenho, Ponto> posicao, List<EntidadeBruta> entidades)
        {
            double margem = 4 * Math.Max(t.Altura, 0.01);
            var pecas = entidades.Where(e => e.Pontos.Any(p => t.Distancia(p) <= margem)).ToList();
            var simples = new HashSet<TextoDesenho>();
            NotaCompleta.Operacoes(new DesenhoBruto { Entidades = pecas }, new[] { t }, posicao, simples);
            return simples.Contains(t);
        }
    }
}
