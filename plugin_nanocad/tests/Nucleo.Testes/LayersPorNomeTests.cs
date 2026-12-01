using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    /// <summary>TASK-269: layers por nome com curinga ("*INSTALANDO*", "*INSTALANDO*_LV"), como no leitor da aplicação.</summary>
    public class LayersPorNomeTests
    {
        private static JObj Regra(int ordem, string operacao, params string[] layers)
        {
            var r = new JObj();
            r["fase"] = 3.0; r["ordem"] = (double)ordem; r["modo"] = "DEFINIR"; r["operacao"] = operacao; r["parar"] = true;
            r["layer_em"] = layers.Cast<object>().ToList();
            return r;
        }

        private static RegrasProjeto Regras()
        {
            var r = new RegrasProjeto();
            r.Processamento = new List<JObj> {
                Regra(20, "*I", "POSTE_INSTALANDO_LV", "*INSTALANDO*_LV"),       // linha viva antes: *INSTALANDO* também casa com *_LV
                Regra(21, "*R", "POSTE_REMOVENDO_LV", "*REMOVENDO*_LV"),
                Regra(23, "I", "POSTE_INSTALANDO", "*INSTALANDO*"),
                Regra(24, "R", "POSTE_REMOVENDO", "*REMOVENDO*"),
                Regra(25, "M", "POSTE_REAPLICANDO", "*REALOCANDO*", "*REAPLICANDO*") };
            return r;
        }

        [Theory]
        [InlineData("POSTE_INSTALANDO", "I")]
        [InlineData("01_INSTALANDO", "I")]
        [InlineData("rede_instalando_lv", "*I")]
        [InlineData("MT_REMOVENDO", "R")]
        [InlineData("POSTE_REMOVENDO_LV", "*R")]
        [InlineData("BT_REALOCANDO", "M")]
        public void Operacao_pela_layer_com_curinga(string layer, string operacao)
        {
            var mapa = Regras().OperacoesPorLayer();
            Assert.Equal(operacao, mapa[layer]);
            Assert.True(mapa.ContainsKey(layer));
            var item = new ItemLeitor { Layer = layer, Cor = "#ffffff", Texto = "N1" };
            Assert.Equal(operacao, MotorLeitor.Processar(new[] { item }, 0, Regras().Processamento).Operacao);
        }

        [Fact]
        public void Layer_fora_dos_padroes_nao_tem_operacao_e_lista_so_nomes_exatos()
        {
            RegrasProjeto r = Regras();
            var mapa = r.OperacoesPorLayer();
            string op;
            Assert.False(mapa.TryGetValue("TXT_RUAS", out op));
            Assert.DoesNotContain(mapa.Keys, k => k.Contains("*"));
            Assert.Equal("POSTE_INSTALANDO", r.LayerDaOperacao("I"));        // destino de "Mover para layer" é um nome de verdade
            Assert.Equal("POSTE_REMOVENDO_LV", r.LayerDaOperacao("*R"));
        }

        [Fact]
        public void LayerCasa_com_curinga()
        {
            Assert.True(MotorLeitor.LayerCasa(new List<string> { "*INSTALANDO*" }, "01_instalando"));
            Assert.False(MotorLeitor.LayerCasa(new List<string> { "*INSTALANDO*_LV" }, "POSTE_INSTALANDO"));
            Assert.False(MotorLeitor.LayerCasa(new List<string> { "POSTE_INSTALANDO" }, "POSTE_INSTALANDO_LV"));
            Assert.False(MotorLeitor.LayerCasa(new List<string> { "A.B" }, "AXB"));                // o ponto é literal
            Assert.True(MotorLeitor.LayerCasa(new List<string> { "N?_X" }, "N1_X"));
        }
    }
}
