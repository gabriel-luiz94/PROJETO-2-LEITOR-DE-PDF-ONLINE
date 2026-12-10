using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    /// <summary>TASK-058: «Adicionar marcadas ao OrçaCore» envia só as linhas marcadas no painel (mesmo as já enviadas).</summary>
    public class EnvioMarcadasTests
    {
        private static Obra Ler() { return LeitorProjeto.Ler(DesenhoExemplo.Montar(), Apoio.Pernambuco); }

        [Fact]
        public void Marca_um_poste_e_um_vao_e_leva_so_eles()
        {
            Obra obra = Ler();
            List<Elemento> cabos, outros;
            ObraArquivo.ElementosDasLinhas(obra, out cabos, out outros);
            Elemento poste = outros.First(e => e is Poste), vao = cabos.First();
            HashSet<Elemento> els; List<PontoMapa> pts; List<CaboMapa> cbs;
            ObraArquivo.ResolverMarcadas(obra, new[] { poste.Numero, vao.Numero }, out els, out pts, out cbs);
            Assert.Equal(new HashSet<Elemento> { poste, vao }, els);
            Assert.Empty(pts); Assert.Empty(cbs);
        }

        [Fact]
        public void Linha_ja_enviada_tambem_vai_quando_marcada()
        {
            Obra obra = Ler();
            List<Elemento> cabos, outros;
            ObraArquivo.ElementosDasLinhas(obra, out cabos, out outros);
            Elemento e = outros.First();
            e.EnviadaNaMontagem = true;
            HashSet<Elemento> els; List<PontoMapa> pts; List<CaboMapa> cbs;
            ObraArquivo.ResolverMarcadas(obra, new[] { e.Numero }, out els, out pts, out cbs);
            Assert.Contains(e, els);
        }

        [Fact]
        public void Pontos_e_cabos_do_mapa_pela_chave_do_painel()
        {
            Obra obra = Ler();
            obra.PontosMapa.Add(new PontoMapa { Numero = "P1" });
            obra.PontosMapa.Add(new PontoMapa { Numero = "P2" });
            obra.CabosMapa.Add(new CaboMapa { Numero = "C1", Enviado = true });
            HashSet<Elemento> els; List<PontoMapa> pts; List<CaboMapa> cbs;
            ObraArquivo.ResolverMarcadas(obra, new[] { "M:P2", "M:C1", "M:X9", "nao-existe" }, out els, out pts, out cbs);
            Assert.Equal(new[] { "P2" }, pts.Select(p => p.Numero).ToArray());
            Assert.Equal(new[] { "C1" }, cbs.Select(c => c.Numero).ToArray());
            Assert.Empty(els);
        }

        [Fact]
        public void Linha_agrupada_do_ponto_leva_os_postes_irmaos()
        {
            Obra obra = Ler();
            obra.Projeto = "081"; obra.Modo = "ler";                   // Revisar leitura (Pernambuco)
            List<Elemento> cabos, outros;
            ObraArquivo.ElementosDasLinhas(obra, out cabos, out outros);
            var postes = outros.OfType<Poste>().Take(2).ToList();
            postes[1].IrmaoDe = postes[0].Numero;
            HashSet<Elemento> els; List<PontoMapa> pts; List<CaboMapa> cbs;
            ObraArquivo.ResolverMarcadas(obra, new[] { postes[0].Numero }, out els, out pts, out cbs);
            Assert.Contains(postes[0], els);
            Assert.Contains(postes[1], els);
        }

        [Fact]
        public void Elemento_excluido_ou_sem_anotacao_nao_vai()
        {
            Obra obra = Ler();
            List<Elemento> cabos, outros;
            ObraArquivo.ElementosDasLinhas(obra, out cabos, out outros);
            Elemento e = outros.First();
            e.Excluido = true;
            HashSet<Elemento> els; List<PontoMapa> pts; List<CaboMapa> cbs;
            ObraArquivo.ResolverMarcadas(obra, new[] { e.Numero }, out els, out pts, out cbs);
            Assert.Empty(els);
        }
    }
}
