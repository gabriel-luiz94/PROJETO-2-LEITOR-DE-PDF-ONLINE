using System;
using System.Collections.Generic;
using System.Linq;
using OrcamentoNanoCAD.Nucleo;
using Xunit;

namespace OrcamentoNanoCAD.Testes
{
    public class LeituraPernambucoTests
    {
        private static EntidadeBruta Linha(string handle, params Ponto[] vertices)
        {
            return new EntidadeBruta { Handle = handle, Tipo = vertices.Length > 2 ? "LWPOLYLINE" : "LINE", Pontos = vertices.ToList() };
        }

        private static EntidadeBruta Texto(string handle, string texto, double x, double y, string layer = "POSTE_INSTALANDO")
        {
            return new EntidadeBruta { Tipo = "MTEXT", Handle = handle, Texto = texto, X = x, Y = y, Altura = 1, Layer = layer };
        }

        [Theory]
        [InlineData(true, false, "F")]
        [InlineData(true, true, "I")]
        [InlineData(false, false, null)]
        public void Nota_de_cabo_referenciada_por_handle_usa_guia_metragem_e_marca_visivel(bool guiaValida, bool temBalao, string operacao)
        {
            var regras = Apoio.Pernambuco;
            JObj Dados(string alvo, string papel) => new JObj().Set("PROGRAMA", "CADSUITE NEOENERGIA").Set("HANDLE", alvo).Set("PAPEL", papel);
            var trecho = Linha("10", new Ponto(0, 0), new Ponto(73, 0));
            trecho.Layer = "0";
            var rotulo = Texto("11", "3xS04-13,8kV", 30, 7);
            rotulo.CadSuite = Dados("10", "ANOTACAO");
            var medida = Texto("12", "73 m", 30, 5, "0");
            medida.CadSuite = Dados("10", "ANOTACAO");
            var guia = Linha("13", new Ponto(30, 6.5), new Ponto(29, guiaValida ? 0 : 3));
            guia.CadSuite = Dados("10", "LINHA");
            var bruto = new DesenhoBruto { Entidades = { trecho, rotulo, medida, guia } };
            if (temBalao)
            {
                var balao = Linha("14", new Ponto(27, 6), new Ponto(43, 6), new Ponto(43, 10), new Ponto(27, 10), new Ponto(27, 6));
                balao.CadSuite = Dados("10", "ANOTACAO");
                bruto.Entidades.Add(balao);
            }
            for (int i = 0; i < 2; i++)
            {
                string handle = "A" + i;
                double x = i * 73;
                bruto.Entidades.Add(new EntidadeBruta { Tipo = "INSERT", Handle = handle, X = x, Layer = "0", Bloco = "pg.Concreto.Duplo_T.INSTALACAO" });
                var nota = Texto("B" + i, "12600D, N3", x, 6);
                nota.CadSuite = Dados(handle, "ANOTACAO");
                var chamada = Linha("C" + i, new Ponto(x, 5.5), new Ponto(x, 0));
                chamada.CadSuite = Dados(handle, "LINHA");
                bruto.Entidades.AddRange(new[] { nota, chamada });
            }
            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            Obra obra = LeituraCadSuite.Ler(bruto, desenho, regras, null, LeitorProjeto.ClassificarTextos(desenho.Textos, regras));
            if (operacao == null)
            {
                Assert.DoesNotContain(obra.Vaos, v => v.LinhaHandle == "10");
                return;
            }
            Vao vao = Assert.Single(obra.Vaos, v => v.LinhaHandle == "10");
            Assert.Equal("MT", vao.Tipo);
            Assert.Equal(operacao, vao.Operacao);
            Assert.Equal(73, vao.Metros);
            Assert.Equal("A0", obra.PostePorNumero(vao.PosteA).Handle);
            Assert.Equal("A1", obra.PostePorNumero(vao.PosteB).Handle);
            if (operacao == "F") Assert.Contains(vao.Mensagens, m => m.Contains("ausência do retângulo"));
        }

        [Theory]
        [InlineData("existente", "F")]
        [InlineData("retângulo", "I")]
        [InlineData("retângulo oculto", "F")]
        [InlineData("instalação física", "I")]
        [InlineData("sem bloco", "I")]
        [InlineData("guia de outro ponto", "I")]
        [InlineData("guia de outra nota", "I")]
        [InlineData("troca", "I")]
        public void Nota_de_instalacao_sem_retangulo_precisa_de_guia_e_bloco_existente_para_virar_F(string caso, string operacao)
        {
            var regras = Apoio.Pernambuco;
            JObj DadosP6(string papel) => new JObj().Set("GUID", "p6").Set("ID", "P6").Set("PAPEL", papel);
            var circulo = new EntidadeBruta { Tipo = "CIRCLE", Handle = "A", Layer = "POSTE_INSTALANDO", Raio = 0.3,
                CadSuite = DadosP6("PONTO_POSTE").Set("OPERACAO", caso == "troca" ? "SUBSTITUINDO" : "INSTALANDO") };
            var nota = Texto("B", "121000D, CE2, N3 CFU", 8, 4);
            nota.CadSuite = DadosP6("ANOTACAO").Set("SECAO", "TEXTO_INSTALA");
            var guia = Linha("C", new Ponto(8, caso == "guia de outra nota" ? 20 : 4),
                new Ponto(caso == "guia de outro ponto" ? 5 : 0, 0));
            guia.CadSuite = DadosP6("GUIA");
            var bruto = new DesenhoBruto { Entidades = { circulo, nota, guia } };
            if (caso != "sem bloco")
                bruto.Entidades.Add(new EntidadeBruta { Tipo = "INSERT", Handle = "D", X = 0.08,
                    Layer = "POSTE_EXISTENTE", Bloco = "POSTE_R_E" });
            if (caso == "instalação física")
                bruto.Entidades.Add(new EntidadeBruta { Tipo = "INSERT", Handle = "E", X = 0.02,
                    Layer = "POSTE_INSTALANDO", Bloco = "POSTE_DT_I", CadSuite = DadosP6("POSTE").Set("OPERACAO", "INSTALANDO") });
            if (caso == "retângulo" || caso == "retângulo oculto")
            {
                var retangulo = Linha("F", new Ponto(7, 2), new Ponto(15, 2), new Ponto(15, 6),
                    new Ponto(7, 6), new Ponto(7, 2));
                retangulo.Invisivel = caso == "retângulo oculto";
                retangulo.CadSuite = DadosP6("BALAO");
                bruto.Entidades.Add(retangulo);
            }

            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            var oficiais = LeitorProjeto.ClassificarTextos(desenho.Textos, regras);
            Obra obra = LeituraCadSuite.Ler(bruto, desenho, regras, null, oficiais);
            Poste p6 = obra.PostePorNumero("P6");
            Assert.Equal(operacao, p6.Operacao);
            Assert.Equal(nota.Texto, p6.AtivoLido);
            if (operacao == "F")
            {
                Assert.True(p6.Congelada);
                Assert.Contains(p6.Mensagens, aviso => aviso.Contains("ausência do retângulo") && aviso.Contains("bloco existente"));
                Assert.Equal(Estados.Conferir, p6.Estado);
                Poste reaberto = ObraArquivo.Ler(ObraArquivo.Gerar(obra, DateTime.UnixEpoch), regras).PostePorNumero("P6");
                Assert.Contains(reaberto.Mensagens, aviso => aviso.Contains("ausência do retângulo"));
            }
            else Assert.DoesNotContain(p6.Mensagens, aviso => aviso.Contains("bloco existente na ponta da guia"));
        }

        [Theory]
        [InlineData("DXF")]
        [InlineData("CADSUITE")]
        [InlineData("combinada")]
        public void P6_agrupa_instalacao_e_retirada_sem_contraparte_no_bloco_ao_fim_da_guia(string motor)
        {
            var regras = Apoio.Pernambuco;
            var bloco = new EntidadeBruta { Tipo = "INSERT", Handle = "A", Bloco = "POSTE_DT_E" };
            var outro = new EntidadeBruta { Tipo = "INSERT", Handle = "B", Bloco = "POSTE_DT_E", X = 12, Y = 8 };
            var nota = Texto("C", @"121000R, CE2, N3\PATRINT-PR, PR", 12, 5.9);
            nota.Caixa = new[] { 12d, -3d, 23d, 5.9 };
            var bruto = new DesenhoBruto { Arquivo = "Pernambuco.dwg", Entidades = new List<EntidadeBruta> {
                bloco, outro, nota, Texto("D", "CFU", 13, 1),
                Texto("E", "P6", 11, 7), Texto("F", "C021293", 15, 6, "POSTE_EXISTENTE"),
                Texto("10", "RM - 03 AC", 13, 5, "POSTE_EXISTENTE"),
                Texto("11", "N4", 28, 3),
                Linha("12", new Ponto(10, 0), new Ponto(25, 0), new Ponto(25, 6),
                    new Ponto(10, 6), new Ponto(10, 0)),
                Linha("13", new Ponto(10, 2), new Ponto(25, 2)),
                Linha("14", new Ponto(10, 2), new Ponto(5, 0), new Ponto(0, 0))
            }};
            bruto.Entidades.Single(e => e.Handle == "11").Invisivel = true;
            if (motor != "DXF")
            {
                bloco.CadSuite = new JObj().Set("GUID", "p6").Set("ID", "P90").Set("PAPEL", "POSTE")
                    .Set("OPERACAO", "INSTALANDO").Set("ESTRUTURAS", "121000R, N4, N9");
                foreach (EntidadeBruta e in bruto.Entidades.Where(e => e != bloco && e != outro))
                    e.CadSuite = new JObj().Set("GUID", "p6").Set("PAPEL", "ANOTACAO");
            }
            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            if (desenho.Postes.All(p => p.Handle != "A")) desenho.Postes.Add(new PosteDesenho { Handle = "A" });
            if (desenho.Postes.All(p => p.Handle != "B")) desenho.Postes.Add(new PosteDesenho { Handle = "B", X = 12, Y = 8 });
            var oficiais = LeitorProjeto.ClassificarTextos(desenho.Textos, regras);
            oficiais.Add(new TextoLido { T = new TextoDesenho { Texto = "N4", X = 28, Y = 3, Layer = "POSTE_INSTALANDO" },
                R = new ResultadoLeitor { Ativo = "N4", Operacao = "I", Entidade = "ESTRUTURA" } });
            // O DXF de teste simula a resposta do arquivo ativo, que já exclui o texto invisível.
            if (motor == "DXF") oficiais.RemoveAt(oficiais.Count - 1);
            Obra obra;
            if (motor == "DXF")
            {
                obra = LeitorProjeto.Ler(desenho, regras, null, LeituraPernambuco.Preparar(bruto, desenho, regras, oficiais));
                LeituraPernambuco.Consolidar(obra, regras);
            }
            else obra = LeituraCadSuite.Ler(bruto, desenho, regras, null, motor == "combinada" ? oficiais : null);

            Poste p6 = Assert.IsType<Poste>(obra.PostePorNumero("P6"));
            Assert.Equal("A", p6.Handle);
            Assert.Equal(new Ponto(0, 0), p6.Ponto);
            var grupo = obra.GrupoDoPoste(p6);
            Assert.Equal("121000R, CE2, N3, ATRINT-PR, PR", Assert.Single(grupo, p => p.Operacao == "I").AtivoLido);
            Assert.Equal("CFU", Assert.Single(grupo, p => p.Operacao == "R").AtivoLido);
            List<object> outros = ObraArquivo.Dados(obra).Lista("outros");
            Assert.Equal(2, outros.Count);
            foreach (JObj linha in outros)
                Assert.Equal(new object[] { 0d, 0d }, linha.Lista("_poste"));
            var entrega = ProjetoArquivo.Montar(obra, null, DateTime.UnixEpoch).Obj("dados").Lista("outros").OfType<JObj>().ToArray();
            if (motor == "combinada")
            {
                Assert.Equal("@P6", entrega[0].Str("ativo"));
                Assert.All(entrega.Skip(1), linha => Assert.Equal(entrega[0].Str("gid"), linha.Str("grupoDe")));
            }
            else Assert.Equal(outros.Count, entrega.Length);
            Assert.Equal(motor == "combinada", ObraArquivo.Ler(ObraArquivo.Gerar(obra, DateTime.UnixEpoch), regras).LeituraCombinada);

            LeituraPernambuco.EditarPonto(obra, p6, grupo, new List<CampoMapa> {
                new CampoMapa { Operacao = "I", Texto = "121000R, CE2" },
                new CampoMapa { Operacao = "R", Texto = "CFU" },
                new CampoMapa { Operacao = "F", Texto = "N3" }
            }, regras);
            Assert.Equal(new[] { "I", "R", "F" }, obra.GrupoDoPoste(p6).Where(p => !p.Excluido).Select(p => p.Operacao));
            Assert.All(obra.GrupoDoPoste(p6), p => Assert.Equal(p6.Ponto, p.Ponto));
            Assert.True(Assert.Single(obra.GrupoDoPoste(p6), p => p.Operacao == "F").Congelada);
        }

        [Fact]
        public void Entrega_combinada_mantem_geometria_e_remapeia_pontas_e_estruturas_dos_postes_agrupados()
        {
            var obra = new Obra { Projeto = "081", Modo = "ler", LeituraCadSuite = true, LeituraCombinada = true };
            obra.Postes.Add(new Poste { Numero = "P6", Handle = "A", Entidade = "POSTE", AtivoLido = "121000R, N1",
                Operacao = "I", OrdemLeitor = 0 });
            obra.Postes.Add(new Poste { Numero = "P7", Handle = "B", X = 40, Entidade = "POSTE", AtivoLido = "12600D, N3",
                Operacao = "I", OrdemLeitor = 1 });
            obra.Postes.Add(new Poste { Numero = "P6.1", IrmaoDe = "P6", Handle = "A", Entidade = "ESTRUTURA",
                AtivoLido = "N2, N4", Operacao = "M", OrdemLeitor = 2 });
            obra.Vaos.Add(new Vao { Numero = "V1", Tipo = "MT", Entidade = "CABO", AtivoLido = "3xS04-13,8kV 40 m",
                Operacao = "I", PosteA = "P6", PosteB = "P7", Pontos = { new Ponto(0, 0), new Ponto(40, 0) },
                VinculoA = new Vinculo { Poste = "P6.1", K = 1, Manual = true }, VinculoB = new Vinculo { Poste = "P7", K = 0 } });

            Assert.Equal(3, ObraArquivo.Dados(obra).Lista("outros").Count);
            var envio = ProjetoArquivo.Montar(obra, null, DateTime.UnixEpoch).Obj("dados");
            var outros = envio.Lista("outros").OfType<JObj>().ToList();
            Assert.Equal(new[] { "@P6", "121000R, N1", "N2, N4", "@P7", "12600D, N3" }, outros.Select(l => l.Str("ativo")));
            Assert.Equal(outros[0].Str("gid"), outros[2].Str("grupoDe"));
            Assert.Equal(new object[] { 40d, 0d }, outros[4].Lista("_poste"));
            JObj cabo = Assert.IsType<JObj>(Assert.Single(envio.Lista("cabos")));
            Assert.Equal(2, cabo.Lista("_geo").Count);
            Assert.Equal(new object[] { 1d, 4d }, cabo.Lista("vinculoPostes"));
            Assert.Equal(new object[] { 2.01d, 4d }, cabo.Lista("vinculoEstruturas"));
            Assert.Equal("manual", cabo.Str("vinculoOrigem"));
        }

        [Theory]
        [InlineData("0")]
        [InlineData("POSTE_EXISTENTE")]
        public void Cor_preta_sem_bolha_mantem_o_vao_existente(string layer)
        {
            var regras = Apoio.Pernambuco;
            var trecho = Linha("21", new Ponto(0, 0), new Ponto(23, 0));
            trecho.Layer = "REDE_MT";
            trecho.Cor = new CorBruta { Metodo = "aci", Aci = 1 };
            var nota = Texto("22", "3xA185P(7,94)-13,8kV 23 m", 10, 3, layer);
            var bruto = new DesenhoBruto { Entidades = { trecho, nota } };
            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            desenho.Postes.AddRange(new[] { new PosteDesenho { Handle = "A" }, new PosteDesenho { Handle = "B", X = 23 } });
            var oficiais = LeitorProjeto.ClassificarTextos(desenho.Textos, regras);
            Assert.Equal("I", Assert.Single(oficiais).R.Operacao);

            Obra obra = LeituraCadSuite.Ler(bruto, desenho, regras, null, oficiais, porTracado: true);

            Vao vao = Assert.Single(obra.Vaos, v => v.TemAnotacao);
            Assert.Equal("F", vao.Operacao);
            Assert.Equal(23, vao.Metros);
            Assert.Contains(vao.Mensagens, m => m.Contains("ausência do retângulo"));
            Assert.True(ObraArquivo.Ler(ObraArquivo.Gerar(obra, DateTime.UnixEpoch), regras).LeituraPorTracado);
        }

        [Theory]
        [InlineData(false, 26, true)]
        [InlineData(true, 26, false)]
        [InlineData(false, 42, false)]
        public void Handle_antigo_recupera_a_nota_inteira_apenas_com_tracado_compativel_unico(bool ambiguo, double comprimento, bool recuperado)
        {
            var regras = Apoio.Pernambuco;
            var mt = Linha("10", new Ponto(0, 0), new Ponto(comprimento, 0));
            mt.Layer = "CABO_MT";
            var bt = Linha("20", new Ponto(0, 0.2), new Ponto(26, 0.2));
            bt.Layer = "REDE_BT";
            bt.Cor = new CorBruta { Metodo = "aci", Aci = 3 };
            var retirar = Texto("11", "3xC25-13,8kV", 12, 5, "0");
            var reaplicar = Texto("12", "3xC25-13,8kV", 12, 8, "POSTE_REAPLICANDO");
            var metros = Texto("13", "26 m", 12, 3, "0");
            var balao = Linha("14", new Ponto(10, 7), new Ponto(24, 7), new Ponto(24, 11), new Ponto(10, 11), new Ponto(10, 7));
            var divisoria = Linha("15", new Ponto(10, 9), new Ponto(24, 9));
            var x1 = Linha("16", new Ponto(10, 4), new Ponto(21, 6));
            var x2 = Linha("17", new Ponto(10, 6), new Ponto(21, 4));
            var guia = Linha("18", new Ponto(12, 5), new Ponto(11, 0));
            foreach (EntidadeBruta e in new[] { retirar, reaplicar, metros, balao, divisoria, x1, x2, guia })
                e.CadSuite = new JObj().Set("PROGRAMA", "CADSUITE NEOENERGIA").Set("HANDLE", "ANTIGO")
                    .Set("PAPEL", e == guia ? "LINHA" : "ANOTACAO");
            var bruto = new DesenhoBruto { Entidades = { mt, bt, retirar, reaplicar, metros, balao, divisoria, x1, x2, guia } };
            if (ambiguo)
            {
                var outro = Linha("30", new Ponto(0, -0.2), new Ponto(26, -0.2));
                outro.Layer = "CABO_MT";
                bruto.Entidades.Add(outro);
            }
            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            var obra = LeituraCadSuite.Ler(bruto, desenho, regras, null, LeitorProjeto.ClassificarTextos(desenho.Textos, regras), porTracado: true);
            if (!recuperado)
            {
                Assert.DoesNotContain(obra.Vaos, v => v.LinhaHandle == "10" || v.LinhaHandle == "30");
                return;
            }
            Vao vao = Assert.Single(obra.Vaos, v => v.TemAnotacao);
            Assert.Equal("10", vao.LinhaHandle);
            Assert.Equal("M", vao.Operacao);
            Assert.Equal(26, vao.Metros);
            Assert.Contains("11:0", vao.FontesMontagem);
            Assert.Contains(vao.Mensagens, m => m.Contains("A guia confirmou o traçado 10"));
        }

        [Fact]
        public void Leitura_por_tracado_distingue_substituicao_e_preserva_as_duas_operacoes()
        {
            var rede = Linha("10", new Ponto(0, 0), new Ponto(26, 0));
            rede.Layer = "CABO_MT";
            rede.Cor = new CorBruta { Metodo = "aci", Aci = 1 };
            rede.TipoLinha = "TRACEJADA";
            var bal = Linha("11", new Ponto(9, 5), new Ponto(23, 5), new Ponto(23, 9),
                new Ponto(9, 9), new Ponto(9, 5));
            var nota = Texto("12", "3xC25-13,8kV", 12, 7);
            var bruto = new DesenhoBruto { Entidades = { rede, bal, nota } };
            var desenho = MontadorDesenho.Montar(bruto, Apoio.Pernambuco.Leitura);
            LeituraTracadoPernambuco.ConfigurarRede(desenho, Apoio.Pernambuco.Leitura);
            Assert.Equal("MT", Assert.Single(desenho.Linhas, l => l.Handle == "10").RedePeloTracado);
            Assert.Null(Assert.Single(desenho.Linhas, l => l.Handle == "11").RedePeloTracado);

            var instalar = new Vao { Numero = "V1", LinhaHandle = "10", TextoHandle = "12", MarcaOperacao = "I", Operacao = "I",
                Tipo = "MT", AtivoLido = "3xC25-13,8kV 26 m" };
            var remover = new Vao { Numero = "V1.1", IrmaoDe = "V1", LinhaHandle = "10", MarcaOperacao = "R", Operacao = "R",
                Tipo = "MT", AtivoLido = "3xS04-13,8kV 26 m" };
            var obra = new Obra { Vaos = { instalar, remover } };
            LeituraTracadoPernambuco.Conferir(obra, bruto, desenho);
            Assert.All(obra.Vaos, v => Assert.Contains(v.MensagensFixas, m => m.Contains("substituição no vão")));
            Assert.Equal(new[] { "I", "R" }, obra.Vaos.Select(v => v.Operacao));

            bruto.Entidades.Add(Linha("13", new Ponto(9, 6), new Ponto(23, 6)));
            foreach (Vao v in obra.Vaos) v.MensagensFixas.Clear();
            LeituraTracadoPernambuco.Conferir(obra, bruto, desenho);
            Assert.All(obra.Vaos, v => Assert.DoesNotContain(v.MensagensFixas, m => m.Contains("substituição no vão")));
        }

        [Fact]
        public void Cabo_usa_os_rotulos_visiveis_da_nota_e_a_metragem_de_cada_operacao()
        {
            var regras = Apoio.Pernambuco;
            var bruto = new DesenhoBruto { Entidades = new List<EntidadeBruta> {
                Linha("21", new Ponto(0, 0), new Ponto(30, 0)),
                Linha("22", new Ponto(9, 5), new Ponto(22, 5), new Ponto(22, 11), new Ponto(9, 11), new Ponto(9, 5)),
                Linha("23", new Ponto(9, 8), new Ponto(22, 8)),
                Linha("24", new Ponto(15, 5), new Ponto(15, 0)),
                Texto("25", "PB35 25 m", 11, 10, "REDE_BT_INSTALANDO"),
                Texto("26", "PB70 30 m", 11, 6, "REDE_BT_INSTALANDO")
            }};
            bruto.Entidades[0].Layer = "REDE_BT";
            bruto.Entidades[0].Cor = new CorBruta { Metodo = "aci", Aci = 3 };
            var desenho = MontadorDesenho.Montar(bruto, regras.Leitura);
            desenho.Postes.AddRange(new[] { new PosteDesenho { Handle = "31" }, new PosteDesenho { Handle = "32", X = 30 } });
            var preparadas = LeituraPernambuco.Preparar(bruto, desenho, regras, null);
            Obra obra = LeitorProjeto.Ler(desenho, regras, null, preparadas);
            var cabos = obra.Vaos.Where(v => v.TemAnotacao).ToList();
            Assert.Equal(new[] { "I", "M" }, cabos.Select(v => v.Operacao));
            Assert.Equal(new double?[] { 25, 30 }, cabos.Select(v => v.Metros));
            Assert.All(cabos, v => Assert.Equal("21", v.LinhaHandle));
        }
    }
}
