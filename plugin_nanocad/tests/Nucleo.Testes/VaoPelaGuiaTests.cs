using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    /// <summary>0.19.16 — vão pela linha guia quando a linha do vão não está nas layers de rede (desenho do CADSUITE com a rede em layer «0» ou de biblioteca),
    /// aviso com o motivo quando não dá, e o pareamento «rótulo ↔ NN m» pela posição (dois cabos lado a lado).</summary>
    public class VaoPelaGuiaTests
    {
        private const double H = 1.3;
        private static int _n;
        private static string Hd() { return (0x900 + _n++).ToString("X"); }

        private static TextoDesenho T(string texto, double x, double y, string layer = "POSTE_EXISTENTE")
        {
            return new TextoDesenho { Handle = Hd(), Texto = texto, X = x, Y = y, Layer = layer, Altura = H, Tipo = "MTEXT" };
        }
        private static LinhaDesenho L(string layer, params double[] xy) { return LC(layer, "#ff0000", xy); }
        private static LinhaDesenho LC(string layer, string cor, params double[] xy)
        {
            var pts = new List<Ponto>();
            for (int i = 0; i + 1 < xy.Length; i += 2) pts.Add(new Ponto(xy[i], xy[i + 1]));
            return new LinhaDesenho { Handle = Hd(), Layer = layer, Cor = cor, Pontos = pts };
        }
        private static PosteDesenho P(double x, double y) { return new PosteDesenho { Handle = Hd(), X = x, Y = y, Bloco = "POSTE", Layer = "POSTES" }; }

        /// <summary>Dois postes, uma linha de vão na layer indicada entre eles e a nota «3xA185P… NN m» ligada à linha por uma guia.</summary>
        private static Desenho UmVao(string layerDoVao, double comprimentoDaLinha, string medida)
        {
            Desenho d = new Desenho { Arquivo = "teste.dwg" };
            d.Postes.Add(P(0, 0)); d.Postes.Add(P(comprimentoDaLinha, 0));
            d.Linhas.Add(LC(layerDoVao, layerDoVao == "REDE_BT" ? "#00ff00" : "#ff0000", 0, 0, comprimentoDaLinha, 0));
            TextoDesenho rotulo = T("3xA185P(7,94)-13,8kV", comprimentoDaLinha / 2, 9);
            rotulo.Caixa = new[] { comprimentoDaLinha / 2 - 10, 8.0, comprimentoDaLinha / 2 + 10, 9.7 };
            d.Textos.Add(rotulo);
            d.Textos.Add(T(medida, comprimentoDaLinha / 2, 6.4, "0"));
            d.Linhas.Add(L("POSTE_EXISTENTE", comprimentoDaLinha / 2 + 1, 8, comprimentoDaLinha / 2 + 1, 0.2));      // guia: do texto até a linha do vão
            return d;
        }

        [Fact]
        public void XData_HANDLE_e_guardado_pelo_extrator()
        {
            Assert.Contains("HANDLE", LeituraCadSuite.CamposXData);
        }

        [Fact]
        public void Guia_que_termina_em_linha_fora_das_layers_de_rede_vira_vao_para_conferir()
        {
            Obra o = LeitorProjeto.Ler(UmVao("0", 30, "30 m"), Apoio.Pernambuco);
            Assert.Single(o.Vaos);
            Assert.Empty(o.Avulsos);
            Vao v = o.Vaos[0];
            Assert.Equal(2, v.Pontos.Count);
            Assert.Equal("MT", v.Tipo);
            Assert.Contains(v.MensagensFixas, m => m.Contains("vão criado pela linha guia") && m.Contains("layer 0"));
        }

        [Fact]
        public void Linha_que_ja_esta_na_rede_continua_sendo_lida_como_antes_sem_aviso_novo()
        {
            Obra o = LeitorProjeto.Ler(UmVao("REDE_MT", 30, "30 m"), Apoio.Pernambuco);
            Assert.Single(o.Vaos);
            Assert.DoesNotContain(o.Vaos[0].MensagensFixas, m => m.Contains("vão criado pela linha guia"));
        }

        [Fact]
        public void Comprimento_diferente_do_anotado_nao_cria_vao_e_o_aviso_diz_o_motivo()
        {
            Obra o = LeitorProjeto.Ler(UmVao("0", 30, "55 m"), Apoio.Pernambuco);
            Assert.Empty(o.Vaos);
            Assert.Single(o.Avulsos);
            string msg = string.Join(" | ", o.Avulsos[0].MensagensFixas);
            Assert.Contains("sem vão por perto", msg);
            Assert.Contains("Motivo:", msg);
            Assert.Contains("mede 30 m (anotado 55 m)", msg);
        }

        [Fact]
        public void Linha_sem_poste_nas_pontas_nao_vira_vao()
        {
            Desenho d = UmVao("0", 30, "30 m");
            d.Postes.Clear();
            Obra o = LeitorProjeto.Ler(d, Apoio.Pernambuco);
            Assert.Empty(o.Vaos);
            Assert.Contains("nenhuma ponta dela está em poste", string.Join(" | ", o.Avulsos[0].MensagensFixas));
        }

        [Fact]
        public void Nivel_da_nota_diferente_do_da_linha_nao_cria_vao()
        {
            Desenho d = UmVao("REDE_BT", 30, "30 m");           // linha de BT, nota de MT (A185P / kV)
            Obra o = LeitorProjeto.Ler(d, Apoio.Pernambuco);
            Assert.DoesNotContain(o.Vaos, v => v.TemAnotacao);
            Assert.Contains("a nota é de MT e o vão que a guia alcança (layer REDE_BT) é de BT", string.Join(" | ", o.Avulsos.SelectMany(a => a.MensagensFixas)));
        }

        [Fact]
        public void Sem_guia_o_aviso_diz_que_o_texto_nao_tem_linha_guia()
        {
            Desenho d = UmVao("0", 30, "30 m");
            d.Linhas.RemoveAt(d.Linhas.Count - 1);               // tira a guia
            d.Textos[0].Y = 90; d.Textos[0].Caixa = new[] { 5.0, 89, 25, 91 }; d.Textos[1].Y = 87;
            Obra o = LeitorProjeto.Ler(d, Apoio.Pernambuco);
            Assert.Empty(o.Vaos);
            Assert.Contains("o texto não tem linha guia ligada a ele", string.Join(" | ", o.Avulsos[0].MensagensFixas));
        }

        [Fact]
        public void Dois_cabos_lado_a_lado_cada_rotulo_fica_com_a_sua_medida()
        {
            // mesma altura (Y) e medidas logo abaixo: a ordem de leitura (Y decrescente, depois X) intercala rótulo, rótulo, medida, medida
            var textos = new List<TextoDesenho> {
                T("3xA185P(7,94)-13,8kV", 20, 10.0), T("3xA185P(7,94)-13,8kV", 60, 9.9),
                T("47 m", 20, 7.3, "0"), T("30 m", 60, 7.2, "0") };
            List<TextoLido> lidos = LeitorProjeto.ClassificarTextos(textos, Apoio.Pernambuco);
            TextoLido esq = lidos.First(l => l.T.X == 20 && l.T.Texto.StartsWith("3x")), dir = lidos.First(l => l.T.X == 60 && l.T.Texto.StartsWith("3x"));
            Assert.Equal("CABO", esq.R.Entidade); Assert.Equal("CABO", dir.R.Entidade);
            Assert.EndsWith("47 m", esq.R.Ativo); Assert.EndsWith("30 m", dir.R.Ativo);
            Assert.Equal("47 m", esq.Comprimento.Texto); Assert.Equal("30 m", dir.Comprimento.Texto);
        }

        [Fact]
        public void Um_cabo_so_nao_e_mexido_pelo_pareamento_por_posicao()
        {
            var textos = new List<TextoDesenho> { T("3xA185P(7,94)-13,8kV", 20, 10.0), T("47 m", 20, 7.3, "0") };
            TextoLido l = LeitorProjeto.ClassificarTextos(textos, Apoio.Pernambuco).First(x => x.T.Texto.StartsWith("3x"));
            Assert.EndsWith("47 m", l.R.Ativo);
        }
    }
}
