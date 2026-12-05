using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    public class ReaplicacoesPernambucoTests
    {
        private static Poste Linha(string numero, string raiz, string op, string texto, string layer)
        {
            return new Poste { Numero = numero, IrmaoDe = raiz, Operacao = op, OperacaoLida = op, MarcaOperacao = op,
                AtivoLido = texto, TextoLayer = layer, Lido = Anotacoes.LerPoste(texto) };
        }

        [Fact]
        public void Espelho_em_layer_de_reaplicacao_consumido_uma_vez_e_remocao_independente_preservada()
        {
            var obra = new Obra();
            var espelho = Linha("P7", null, "R", "LD, N3", "ESTRUTURA_REAPLICANDO");
            var retirada = Linha("P7.1", "P7", "R", "LD", "ESTRUTURA_REMOVENDO");
            var reinstala = Linha("P7.2", "P7", "M", "LD", "ESTRUTURA_REAPLICANDO");
            obra.Postes.AddRange(new[] { espelho, retirada, reinstala });
            LeituraPernambuco.Consolidar(obra, Apoio.Pernambuco);
            Assert.Equal("N3, LD", Assert.Single(obra.Postes, p => p.Operacao == "R").AtivoLido);
            Assert.Equal("LD", Assert.Single(obra.Postes, p => p.Operacao == "M").AtivoLido);
            Assert.Equal("P7", obra.PostePorNumero("P7").Numero);
        }

        [Fact]
        public void X_em_layer_neutra_vira_ficticio_e_sinaliza_outro_ponto_sem_apagar_remocao_explicita()
        {
            var obra = new Obra();
            var neutra = Linha("P1", null, "R", "LD", "0");
            var destino = Linha("P2", null, "M", "LD", "ESTRUTURA_REAPLICANDO");
            var retirada = Linha("P3", null, "R", "LD", "ESTRUTURA_REMOVENDO");
            var semDestino = Linha("P4", null, "R", "PR", "NEUTRA");
            var semX = Linha("P5", null, "R", "LD", "0");
            semX.MarcaOperacao = null;
            obra.Postes.AddRange(new[] { neutra, destino, retirada, semDestino, semX });

            LeituraPernambuco.Consolidar(obra, Apoio.Pernambuco);

            Assert.Equal("F", neutra.Operacao);
            Assert.True(neutra.Congelada);
            Assert.Contains(neutra.Mensagens, m => m.Contains("Possível destino: P2"));
            Assert.Equal("M", destino.Operacao);
            Assert.Equal("R", retirada.Operacao);
            Assert.Equal("R", semX.Operacao);
            Assert.Equal("R", semDestino.Operacao);
            Assert.DoesNotContain(semDestino.Mensagens, m => m.Contains("Possível destino"));
        }

        [Fact]
        public void Nota_com_reaplicacao_mista_preserva_o_par_e_separa_o_item_sem_contraparte()
        {
            var obra = new Obra();
            obra.Postes.Add(Linha("P1", null, "R", "LD", "0"));
            obra.Postes.Add(Linha("P2", null, "M", "LD, CFU", "ESTRUTURA_REAPLICANDO"));

            LeituraPernambuco.Consolidar(obra, Apoio.Pernambuco);

            Assert.Equal("F", obra.PostePorNumero("P1").Operacao);
            Assert.Equal("LD", Assert.Single(obra.Postes, p => p.Operacao == "M").AtivoLido);
            Poste retirada = Assert.Single(obra.Postes, p => p.Operacao == "R");
            Assert.Equal("CFU", retirada.AtivoLido);
            Assert.Equal("P2", retirada.IrmaoDe);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Leitura_cadsuite_reconhece_o_x_neutro_e_o_destino_fora_do_ponto(bool combinada)
        {
            var bruto = new DesenhoBruto();
            PosteBruto(bruto, "P1", "11", 0);
            PosteBruto(bruto, "P2", "21", 40);
            bruto.Entidades.Add(new EntidadeBruta { Tipo = "MTEXT", Handle = "12", Texto = "LD", Layer = "0", X = 10, Y = 4, Altura = 1,
                CadSuite = new JObj().Set("GUID", "P1").Set("PAPEL", "ANOTACAO") });
            bruto.Entidades.Add(Peca("13", "P1", new Ponto(8, 3), new Ponto(12, 5)));
            bruto.Entidades.Add(Peca("14", "P1", new Ponto(8, 5), new Ponto(12, 3)));
            bruto.Entidades.Add(new EntidadeBruta { Tipo = "MTEXT", Handle = "22", Texto = "LD", Layer = "POSTE_REAPLICANDO", X = 50, Y = 4, Altura = 1,
                CadSuite = new JObj().Set("GUID", "P2").Set("PAPEL", "ANOTACAO") });
            bruto.Entidades.Add(Peca("23", "P2", new Ponto(48, 3), new Ponto(53, 3), new Ponto(53, 8), new Ponto(48, 8), new Ponto(48, 3)));
            bruto.Entidades.Add(Peca("24", "P2", new Ponto(48, 5), new Ponto(53, 5)));
            var regras = Apoio.Pernambuco;
            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);

            Obra obra = LeituraCadSuite.Ler(bruto, desenho, regras, null,
                combinada ? LeitorProjeto.ClassificarTextos(desenho.Textos, regras) : null);

            Assert.Equal("F", obra.PostePorNumero("P1").Operacao);
            Assert.Contains(obra.PostePorNumero("P1").Mensagens, m => m.Contains("Possível destino: P2"));
            Assert.Equal("M", obra.PostePorNumero("P2").Operacao);
            Assert.DoesNotContain(ObraArquivo.Dados(obra).Lista("outros").OfType<JObj>(), l => l.Str("operacao") == "R");
        }

        private static void PosteBruto(DesenhoBruto bruto, string numero, string handle, double x)
        {
            bruto.Entidades.Add(new EntidadeBruta { Tipo = "INSERT", Handle = handle, Bloco = "POSTE_DT_E", X = x,
                CadSuite = new JObj().Set("ID", numero).Set("GUID", numero).Set("PAPEL", "POSTE").Set("OPERACAO", "EXISTENTE") });
        }

        private static EntidadeBruta Peca(string handle, string guid, params Ponto[] pontos)
        {
            return new EntidadeBruta { Handle = handle, Tipo = pontos.Length > 2 ? "LWPOLYLINE" : "LINE", Pontos = pontos.ToList(),
                CadSuite = new JObj().Set("GUID", guid).Set("PAPEL", "BALAO") };
        }

        [Fact]
        public void Vao_reconcilia_cabos_iguais_sem_confundir_comprimentos()
        {
            var obra = new Obra();
            Vao espelho = Cabo("V8", null, "R", 32);
            Vao reinstala = Cabo("V8.1", "V8", "M", 32);
            Vao retirada = Cabo("V8.2", "V8", "R", 48);
            obra.Vaos.AddRange(new[] { espelho, reinstala, retirada });
            LeituraPernambuco.Consolidar(obra, Apoio.Pernambuco);
            Assert.Same(reinstala, obra.VaoPorNumero("V8"));
            Assert.Same(retirada, Assert.Single(obra.Vaos, v => v.Operacao == "R"));
            Assert.Equal("V8", retirada.IrmaoDe);
            Assert.Contains("V8:0", reinstala.FontesMontagem);
        }

        private static Vao Cabo(string numero, string raiz, string op, double metros)
        {
            string ativo = Anotacoes.ComMetros("3xS04-13,8kV", metros);
            return new Vao { Numero = numero, IrmaoDe = raiz, Operacao = op, MarcaOperacao = op, TextoHandle = numero,
                AtivoLido = ativo, Cabo = Anotacoes.LerCabo(ativo), Metros = metros, MetrosLidos = metros };
        }
    }
}
