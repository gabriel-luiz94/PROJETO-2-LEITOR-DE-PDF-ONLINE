using System;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    public class LeituraCadSuiteTests
    {
        private static EntidadeBruta Poste(string id, string guid, string handle, double x, string tipo = "INSERT")
        {
            return new EntidadeBruta { Tipo = tipo, Handle = handle, X = x, Bloco = "POSTE_DT_E",
                CadSuite = new JObj().Set("ID", id).Set("GUID", guid)
                    .Set("PAPEL", tipo == "INSERT" ? "POSTE" : "PONTO_POSTE")
                    .Set("OPERACAO", "EXISTENTE").Set("DESCRICAO", "11300D").Set("ESTRUTURAS", "11300D, N1") };
        }

        private static EntidadeBruta Nota(string id, string guid, string handle, string layer, string texto, string papel = "ANOTACAO")
        {
            return new EntidadeBruta { Tipo = "MTEXT", Handle = handle, Layer = layer, Texto = texto, Altura = 1,
                CadSuite = new JObj().Set("ID", id).Set("GUID", guid).Set("PAPEL", papel) };
        }

        [Fact]
        public void Prefere_texto_layer_metragem_e_ponta_visiveis_ao_xdata()
        {
            var bruto = new DesenhoBruto { Arquivo = "teste.dwg" };
            bruto.Entidades.AddRange(new[] {
                Poste("P1", "poste-1", "A", 0), Poste("P2", "poste-2", "B", 40, "CIRCLE"),
                Poste("P3", "poste-3", "C", 80),
                Nota("P1", "poste-1", "D", "POSTE_EXISTENTE", "11300D, N3"),
                Nota("P1", "poste-1", "E", "POSTE_INSTALANDO", "B2"),
                Nota("P2", "poste-2", "15", "POSTE_EXISTENTE", "11300D, N1"),
                Nota("", "cabo-1", "F", "REDE_MT_INSTALANDO", "3xS04-13,8kV", "CABO"),
                Nota("", "cabo-1", "10", "REDE_MT_INSTALANDO", "38 m", "CABO"),
            });
            var vao = new EntidadeBruta { Tipo = "LINE", Handle = "11", Layer = "REDE_MT_INSTALANDO",
                CadSuite = new JObj().Set("GUID", "cabo-1").Set("PAPEL", "CABO").Set("ELEMENTO", "VAO")
                    .Set("POSTE1", "P1").Set("POSTE2", "P3").Set("CABO", "3xS1/0-13,8kV").Set("REDE", "BT")
                    .Set("METRAGEM", "42").Set("OPERACAO", "REMOVENDO") };
            vao.Pontos.AddRange(new[] { new Ponto(0, 0), new Ponto(40, 0) });
            bruto.Entidades.Add(vao);
            Obra obra = LeituraCadSuite.Ler(bruto, MontadorDesenho.Montar(bruto, Apoio.Pernambuco.Leitura), Apoio.Pernambuco, null);

            var cabo = Assert.Single(obra.Vaos);
            Assert.Equal("I", cabo.Operacao);
            Assert.Equal("MT", cabo.Tipo);
            Assert.Equal(38d, cabo.Metros);
            Assert.Contains("S04", cabo.Ativo);
            Assert.Equal("P1", cabo.PosteA);
            Assert.Equal("P2", cabo.PosteB);
            Assert.Contains(cabo.MensagensFixas, x => x.Contains("prevaleceu"));
            Assert.Contains("N3", obra.PostePorNumero("P1").AtivoLido);
            Assert.DoesNotContain("N1", obra.PostePorNumero("P1").AtivoLido);
            Assert.Contains(obra.Postes, p => p.IrmaoDe == "P1" && p.AtivoLido == "B2" && p.Operacao == "I");

            var dados = ObraArquivo.Dados(obra);
            var pontas = ((JObj)Assert.Single(dados.Lista("cabos"))).Lista("vinculoPostes");
            Assert.Equal(2, pontas.Count);
            Assert.True(((JObj)dados.Lista("outros")[0]).Bool("congelada", false));
            Assert.True(ObraArquivo.Ler(ObraArquivo.Gerar(obra, DateTime.UtcNow), Apoio.Pernambuco).LeituraCadSuite);
        }

        [Fact]
        public void Desenho_sem_cadsuite_usa_as_regras_do_projeto()
        {
            var bruto = new DesenhoBruto();
            var desenho = new Desenho();
            desenho.Textos.Add(new TextoDesenho { Handle = "D", Texto = "11300D, N3", Layer = "POSTE_INSTALANDO", Cor = "#FFFFFF", X = 0, Y = 0, Altura = 1 });
            Obra esperado = LeitorProjeto.Ler(desenho, Apoio.Pernambuco);
            Obra obtido = LeituraCadSuite.Ler(bruto, desenho, Apoio.Pernambuco, null);
            Assert.NotEmpty(esperado.Elementos);
            Assert.Equal(esperado.Elementos.Select(e => e.AtivoLido), obtido.Elementos.Select(e => e.AtivoLido));
        }
    }
}
