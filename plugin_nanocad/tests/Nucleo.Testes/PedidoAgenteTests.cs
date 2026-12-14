using System.IO;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    /// <summary>TASK-323: pedido do agente do OrçaCore para o plugin ler um desenho.</summary>
    public class PedidoAgenteTests
    {
        [Fact]
        public void Sem_pedido_ou_pedido_sem_id_e_null()
        {
            Assert.Null(PedidoAgente.De((JObj)Json.Ler("{\"pedido\":null}")));
            Assert.Null(PedidoAgente.De((JObj)Json.Ler("{\"pedido\":{\"arquivo\":\"a.dwg\"}}")));
            Assert.Null(PedidoAgente.De(null));
        }

        [Fact]
        public void Le_as_opcoes_e_so_combina_com_cadsuite()
        {
            PedidoAgente p = PedidoAgente.De((JObj)Json.Ler(
                "{\"pedido\":{\"id\":7,\"tipo\":\"ler\",\"projeto\":\"081\",\"arquivo\":\"C:/x/NOTA.dwg\",\"nome\":\" NOTA 1 \",\"cercas\":true,\"combinada\":true,\"por_tracado\":true}}"));
            Assert.Equal(7, p.Id);
            Assert.Equal("081", p.Projeto);
            Assert.Equal("NOTA 1", p.Nome);
            Assert.True(p.Cercas);
            Assert.False(p.CadSuite);
            Assert.False(p.Combinada);                     // combinada só vale com CADSUITE
            Assert.False(p.PorTracado);
            PedidoAgente q = PedidoAgente.De((JObj)Json.Ler("{\"pedido\":{\"id\":8,\"projeto\":\"081\",\"arquivo\":\"a.dxf\",\"cadsuite\":true,\"combinada\":true,\"por_tracado\":true,\"cercas\":false}}"));
            Assert.True(q.CadSuite && q.Combinada && q.PorTracado);
            Assert.False(q.Cercas);
        }

        [Fact]
        public void Problema_recusa_tipo_extensao_e_arquivo_inexistente()
        {
            string dwg = Path.Combine(Path.GetTempPath(), "pedido_agente_teste.dwg");
            File.WriteAllText(dwg, "x");
            try
            {
                PedidoAgente p = new PedidoAgente { Id = 1, Projeto = "081", Arquivo = dwg };
                Assert.Null(p.Problema());
                p.Tipo = "outro"; Assert.Contains("tipo", p.Problema());
                p.Tipo = "ler"; p.Arquivo = "a.pdf"; Assert.Contains(".dwg ou .dxf", p.Problema());
                p.Arquivo = Path.Combine(Path.GetTempPath(), "nao_existe_9.dwg"); Assert.Contains("não encontrado", p.Problema());
                p.Arquivo = dwg; p.Projeto = ""; Assert.Contains("projeto", p.Problema());
            }
            finally { File.Delete(dwg); }
        }

        [Fact]
        public void Cliente_consulta_e_responde_pedido()
        {
            TransporteFalso t = new TransporteFalso();
            t.Rotas["GET /api/plugin/pedidos"] = (c, tok) => TransporteFalso.Ok("{\"pedido\":{\"id\":3,\"projeto\":\"081\",\"arquivo\":\"a.dwg\"}}");
            string enviado = null;
            t.Rotas["POST /api/plugin/pedidos/3/resultado"] = (c, tok) => { enviado = c; return TransporteFalso.Ok("{\"estado\":\"concluido\"}"); };
            ClienteAplicacao cli = new ClienteAplicacao(new ConexaoAplicacao { Url = "127.0.0.1:8000", Token = "T" }, t);
            PedidoAgente p = cli.ProximoPedido();
            Assert.Equal(3, p.Id);
            cli.ResponderPedido(p.Id, PedidoAgente.Resposta(true, "ok", new JObj().Set("formato", "leitor-obra"), "2 postes"));
            JObj o = (JObj)Json.Ler(enviado);
            Assert.True(o.Bool("ok", false));
            Assert.Equal("leitor-obra", o.Obj("obra").Str("formato"));
            Assert.Equal("2 postes", o.Str("resumo"));
        }
    }
}
