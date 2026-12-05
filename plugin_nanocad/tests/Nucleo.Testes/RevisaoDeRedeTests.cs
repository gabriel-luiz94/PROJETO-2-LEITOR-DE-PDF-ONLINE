using System;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    public class RevisaoDeRedeTests
    {
        private static EntidadeBruta Peca(string id, string tipo, params Ponto[] pontos)
        {
            return new EntidadeBruta { Handle = id, Tipo = tipo, Layer = "REDE_MT", Pontos = pontos.ToList(),
                CadSuite = new JObj().Set("GUID", "vao").Set("PAPEL", "CABO") };
        }

        [Theory]
        [InlineData("INSTALANDO", "F", "ausência do retângulo")]
        [InlineData("REMOVENDO", "F", "fora do X")]
        [InlineData("REAPLICANDO", "I", "área de instalação")]
        [InlineData("INSTALANDO", "M", "abaixo da divisória")]
        [InlineData("INSTALANDO", "R", "dentro do X")]
        public void Geometria_visivel_do_vao_prevalece_e_explicita_o_motivo(string xdata, string esperado, string motivo)
        {
            var bruto = new DesenhoBruto();
            EntidadeBruta trecho = Peca("01", "LINE", new Ponto(0, 0), new Ponto(40, 0));
            trecho.CadSuite.Set("ELEMENTO", "VAO").Set("POSTE1", "P1").Set("POSTE2", "P2").Set("OPERACAO", xdata).Set("REDE", "MT")
                .Set("PROGRAMA", "CADSUITE NEOENERGIA");
            bruto.Entidades.Add(trecho);
            EntidadeBruta texto = Peca("02", "MTEXT");
            texto.Texto = "3xS04-13,8kV";
            texto.X = 15; texto.Y = 8; texto.Altura = 1;
            bruto.Entidades.Add(texto);
            EntidadeBruta medida = Peca("03", "TEXT");
            medida.Texto = "16 m"; medida.X = 15; medida.Y = 3; medida.Altura = 1;
            bruto.Entidades.Add(medida);
            if (xdata != "REMOVENDO")
                bruto.Entidades.Add(Peca("04", "LINE", new Ponto(0, 0), new Ponto(10, 7)));
            if (esperado == "I" || esperado == "M")
            {
                bruto.Entidades.Add(Peca("05", "LWPOLYLINE", new Ponto(10, 5), new Ponto(24, 5), new Ponto(24, 12),
                    new Ponto(10, 12), new Ponto(10, 5)));
                int y = esperado == "I" ? 7 : 9;
                bruto.Entidades.Add(Peca("06", "LINE", new Ponto(10, y), new Ponto(24, y)));
            }
            if (esperado == "R")
            {
                bruto.Entidades.Add(Peca("07", "LINE", new Ponto(10, 7), new Ponto(20, 9)));
                bruto.Entidades.Add(Peca("08", "LINE", new Ponto(10, 9), new Ponto(20, 7)));
            }
            var regras = Apoio.Pernambuco;
            var obra = LeituraCadSuite.Ler(bruto, MontadorDesenho.Montar(bruto, regras.Leitura), regras, null);
            Vao vao = Assert.Single(obra.Vaos);
            Assert.Equal(esperado == "M" ? "R" : esperado, vao.Operacao);
            if (esperado == "M") Assert.Contains(vao.Mensagens, m => m.Contains("sem a outra anotação confirmada"));
            Assert.Equal(16, vao.Metros);
            Assert.Equal(esperado == "F", vao.Congelada);
            Assert.Contains(vao.MensagensFixas, m => m.Contains(motivo));
            Assert.Contains(vao.Mensagens, m => m.Contains(motivo));
        }

        [Fact]
        public void Montagem_exporta_pontas_e_estruturas_e_carrega_revisao_manual()
        {
            var regras = Apoio.Pernambuco;
            Obra obra = Construtor.NovaObra("montagem.dwg", regras);
            obra.PontosMapa.Add(new PontoMapa { Numero = "P1", Handle = "AA", X = 0,
                Campos = { new CampoMapa { Texto = "121000R, N1", Operacao = "I" } } });
            obra.PontosMapa.Add(new PontoMapa { Numero = "P2", Handle = "BB", X = 40,
                Campos = { new CampoMapa { Texto = "121000R, N3", Operacao = "F" } } });
            obra.CabosMapa.Add(new CaboMapa { Numero = "C1", Tipo = "MT", Medido = 40,
                Pontos = { new Ponto(0, 0), new Ponto(40, 0) },
                Campos = { new CampoMapa { Texto = "3xA35P(7,94)-13,8kV", Operacao = "I" } } });
            var rede = new RedeRevisao(obra, regras);
            Assert.Single(rede.Pontas("P2", true));
            var ponta = Assert.Single(rede.Pontas("C1", false), p => !p.A);
            Poste p2 = Assert.Single(rede.Rede.Postes, p => p.IrmaoDe == ponta.Poste);
            Assert.NotEmpty(((JObj)Assert.Single(ObraArquivo.Dados(obra).Lista("cabos"))).Lista("vinculoEstruturas"));
            obra.AjustesVinculo.Set(ponta.Chave, new JObj().Set("poste", ponta.Poste).Set("linha", p2.Numero)
                .Set("k", 0).Set("codigo", "N3"));
            Obra reaberta = ObraArquivo.Ler(ObraArquivo.Gerar(obra, DateTime.UnixEpoch), regras);
            var linha = (JObj)Assert.Single(ObraArquivo.Dados(reaberta).Lista("cabos"));
            Assert.Equal(new[] { 1d, 3d }, linha.Lista("vinculoPostes").Select(Json.ComoNumero).Select(x => x.Value));
            Assert.Contains(linha.Lista("vinculoEstruturas"), x => Json.ComoNumero(x) == 3d);
            Assert.Equal("manual", linha.Str("vinculoOrigem"));

            reaberta.AjustesVinculo.Set(ponta.Chave, new JObj());
            linha = (JObj)Assert.Single(ObraArquivo.Dados(reaberta).Lista("cabos"));
            Assert.Equal(1d, Json.ComoNumero(Assert.Single(linha.Lista("vinculoPostes"))));
            Assert.DoesNotContain(linha.Lista("vinculoEstruturas"), x => Json.ComoNumero(x) == 3d);
            Assert.True(linha.Bool("_mapaTopologia", false));
        }
    }
}
