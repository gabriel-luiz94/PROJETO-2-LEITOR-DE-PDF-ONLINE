using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    public class NotaCompletaTests
    {
        private static EntidadeBruta Peca(string tipo, params Ponto[] pontos)
        {
            return new EntidadeBruta { Tipo = tipo, Pontos = pontos.ToList() };
        }

        [Fact]
        public void Nota_completa_aplica_as_marcas_a_cada_linha_e_mantem_linhas_de_cabo_distintas()
        {
            var nota = new DesenhoBruto { Entidades = new List<EntidadeBruta> {
                Peca("LWPOLYLINE", new Ponto(0, 0), new Ponto(12, 0), new Ponto(12, 10), new Ponto(0, 10), new Ponto(0, 0)),
                Peca("LINE", new Ponto(0, 5), new Ponto(12, 5)),
                Peca("LINE", new Ponto(0, -1), new Ponto(12, -4)),
                Peca("LINE", new Ponto(0, -4), new Ponto(12, -1)),
            } };
            var textos = new[] {
                new TextoDesenho { Handle = "1", X = 6, Y = 8, Texto = "PB35 25 m" },
                new TextoDesenho { Handle = "2", X = 6, Y = 2, Texto = "PB70 30 m" },
                new TextoDesenho { Handle = "3", X = 6, Y = -2, Texto = "PB35 20 m" },
                new TextoDesenho { Handle = "4", X = 6, Y = -7, Texto = "PB35" },
                new TextoDesenho { Handle = "5", X = 6, Y = -9, Texto = "32 M" },
            };

            var campos = MapaManual.CamposDosTextos(textos, null, "F", true, nota);
            Assert.Equal(new[] { "I", "M", "R", "F" }, campos.Select(c => c.Operacao));
            Assert.Equal(new[] { "PB35", "PB70", "PB35", "PB35" }, campos.Select(c => c.Texto));
            Assert.Equal(new double?[] { 25, 30, 20, null }, campos.Select(c => c.Metros));
            Assert.Equal(32d, MapaManual.MetrosAnotados(textos, null));
            Assert.Equal(new[] { "nota", "nota", "nota", "manual" }, campos.Select(c => c.Origem));
        }

        [Fact]
        public void Operacao_visual_separa_paragrafos_do_mesmo_mtext_ao_redor_da_divisoria()
        {
            var nota = new DesenhoBruto { Entidades = new List<EntidadeBruta> {
                Peca("POLYLINE", new Ponto(0, 0), new Ponto(10, 0), new Ponto(10, 10), new Ponto(0, 10), new Ponto(0, 0)),
                Peca("LINE", new Ponto(0, 5), new Ponto(10, 5)),
            } };
            var textos = new[] {
                new TextoDesenho { Handle = "A", Parte = 0, Caixa = new[] { 1d, 1d, 9d, 9d }, Y = 9, Texto = "N1" },
                new TextoDesenho { Handle = "A", Parte = 1, Caixa = new[] { 1d, 1d, 9d, 9d }, Y = 9, Texto = "N3" },
            };

            var campos = MapaManual.CamposDosTextos(textos, null, "I", false, nota);
            Assert.Equal(new[] { "I", "M" }, campos.Select(c => c.Operacao));
            Assert.Equal(new[] { "N1", "N3" }, campos.Select(c => c.Texto));
        }
    }
}
