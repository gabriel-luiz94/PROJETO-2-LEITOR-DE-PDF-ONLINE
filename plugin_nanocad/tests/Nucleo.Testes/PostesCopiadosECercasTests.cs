using System;
using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    public class PostesCopiadosECercasTests
    {
        private static JObj Cad(string papel)
        {
            return new JObj().Set("GUID", "poste-copiado").Set("ID", "P5").Set("PAPEL", papel);
        }

        private static EntidadeBruta Poste(string handle, double x)
        {
            return new EntidadeBruta { Tipo = "INSERT", Handle = handle, X = x, Bloco = "POSTE_DT_E",
                CadSuite = Cad("POSTE").Set("OPERACAO", "EXISTENTE").Set("ESTRUTURAS", "PR") };
        }

        private static EntidadeBruta Nota(string handle, string texto, double x, double y, string papel = "ANOTACAO")
        {
            return new EntidadeBruta { Tipo = "MTEXT", Handle = handle, Texto = texto, X = x, Y = y, Altura = 1,
                Layer = "POSTE_INSTALANDO", CadSuite = Cad(papel) };
        }

        private static EntidadeBruta Guia(string handle, double x, double y, double poste)
        {
            return new EntidadeBruta { Tipo = "LINE", Handle = handle, CadSuite = Cad("GUIA"),
                Pontos = { new Ponto(x, y), new Ponto(poste, 0) } };
        }

        [Fact]
        public void GUID_copiado_separa_postes_e_respeita_guias_com_textos_invertidos_no_desenho()
        {
            var bruto = new DesenhoBruto { Entidades = new List<EntidadeBruta> {
                Poste("10", 0), Poste("20", 40),
                Nota("11", "N1", 26, 10), Guia("12", 26, 10, 0), Nota("13", "P5", 26, 12, "PONTO"),
                Nota("21", "LD", 10, 10), Guia("22", 10, 10, 40), Nota("23", "P23", 10, 12, "PONTO"),
                Nota("30", "PR", 23, 30)
            } };
            var regras = Apoio.Pernambuco;
            Obra obra = LeituraCadSuite.Ler(bruto, MontadorDesenho.Montar(bruto, regras.Leitura), regras, null);

            Assert.Equal("10", obra.PostePorNumero("P5").Handle);
            Assert.Equal("N1", obra.PostePorNumero("P5").AtivoLido);
            Assert.Equal("20", obra.PostePorNumero("P23").Handle);
            Assert.Equal("LD", obra.PostePorNumero("P23").AtivoLido);
            Assert.Contains(obra.Ignorados, t => t.Handle == "30" && t.Motivo.Contains("GUID"));
            Assert.Empty(obra.PostePorNumero("P5").OutrosHandles);
        }

        [Fact]
        public void Copia_sem_etiqueta_recebe_numero_proprio_e_blocos_coincidentes_continuam_juntos()
        {
            var bruto = new DesenhoBruto { Entidades = new List<EntidadeBruta> {
                Poste("10", 0), Poste("11", 0.01), Poste("20", 40),
                Nota("12", "N1", 3, 10), Guia("13", 3, 10, 0),
                Nota("21", "LD", 44, 10), Guia("22", 44, 10, 40)
            } };
            var regras = Apoio.Pernambuco;
            Obra obra = LeituraCadSuite.Ler(bruto, MontadorDesenho.Montar(bruto, regras.Leitura), regras, null);
            Poste original = obra.PostePorNumero("P5");
            Assert.Contains("11", original.OutrosHandles);
            Poste copia = Assert.Single(obra.Postes, p => p.Handle == "20");
            Assert.NotEqual(original.Numero, copia.Numero);
            Assert.Equal("LD", copia.AtivoLido);
        }

        [Theory]
        [InlineData("TR", "5FF")]
        [InlineData("TR", "10FF")]
        [InlineData("PL", "5FL")]
        [InlineData("POR", "12 FL")]
        public void Identificar_cerca_junta_apenas_os_paragrafos_do_mesmo_MTEXT(string tipo, string fios)
        {
            var bruto = new DesenhoBruto { Entidades = new List<EntidadeBruta> {
                Poste("10", 0), Nota("11", "ATR-CERCA-" + tipo + "\\P" + fios, 3, 10),
                Nota("12", "ATR-CERCA-TR", 5, 11), Nota("13", "5FF", 5, 10)
            } };
            var regras = Apoio.Pernambuco;
            Obra desmarcada = LeituraCadSuite.Ler(bruto, MontadorDesenho.Montar(bruto, regras.Leitura), regras, null);
            Assert.DoesNotContain("ATR-CERCA-" + tipo + "-" + fios.Replace(" ", ""), desmarcada.PostePorNumero("P5").AtivoLido);

            Desenho desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            List<TextoLido> oficiais = LeitorProjeto.ClassificarTextos(desenho.Textos, regras);
            Obra marcada = LeituraCadSuite.Ler(bruto, desenho, regras, null, oficiais, identificarCerca: true);
            string codigo = "ATR-CERCA-" + tipo + "-" + fios.Replace(" ", "");
            string ativo = marcada.PostePorNumero("P5").AtivoLido;
            Assert.DoesNotContain(codigo, ativo);
            Assert.Contains("ATR-CERCA-TR", Anotacoes.DividirItens(ativo));
            Assert.Contains("5FF", Anotacoes.DividirItens(ativo));
            Assert.Single(desenho.Textos, t => t.Handle == "11");
            var reaberta = ObraArquivo.Ler(ObraArquivo.Gerar(marcada, DateTime.UnixEpoch), regras);
            Assert.True(reaberta.IdentificarCerca);
            Avulso cerca = Assert.Single(reaberta.Avulsos, a => a.AtivoLido == codigo);
            Assert.Null(cerca.PertoDe);
            Assert.Equal("I", cerca.Operacao);
            JObj linha = Assert.Single(ObraArquivo.Dados(reaberta).Lista("outros").OfType<JObj>(), o => o.Str("ativo") == codigo);
            Assert.True(linha.Bool("_mapaPontoAvulso", false));
            Assert.Equal(3d, linha.Num("_x"));
            Assert.Equal(10d, linha.Num("_y"));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Cerca_sem_XData_continua_avulsa_com_bloco_e_guia_proximos(bool cadSuite)
        {
            var anotacao = Nota("11", @"ATR-CERCA-TR\P10FF", 2, 3);
            anotacao.CadSuite = null;
            var guia = Guia("12", 2, 3, 0);
            guia.CadSuite = null;
            var bruto = new DesenhoBruto { Entidades = { Poste("10", 0), anotacao, guia } };
            var regras = Apoio.Pernambuco;
            Desenho desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            var oficiais = LeitorProjeto.ClassificarTextos(desenho.Textos, regras);
            Obra obra = cadSuite ? LeituraCadSuite.Ler(bruto, desenho, regras, null, oficiais, identificarCerca: true)
                : LeitorProjeto.Ler(desenho, regras, null, LeituraPernambuco.Preparar(bruto, desenho, regras, oficiais, identificarCerca: true));
            Avulso cerca = Assert.Single(obra.Avulsos, a => a.AtivoLido == "ATR-CERCA-TR-10FF");
            Assert.Null(cerca.PertoDe);
            Assert.True(cerca.PontoDaAnotacao);
            Assert.Equal(2d, cerca.TextoX);
            Assert.Equal(3d, cerca.TextoY);
            Assert.DoesNotContain(obra.Postes, p => p.AtivoLido.Contains("ATR-CERCA"));
        }
    }
}
