using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using OrcamentoNanoCAD.Nucleo;

namespace OrcamentoNanoCAD.UI
{
    internal sealed class TelaVinculosRede : Form
    {
        private sealed class Destino
        {
            public string Nome;
            public JObj Ajuste;
            public override string ToString() { return Nome; }
        }

        private sealed class Linha
        {
            public string Chave;
            public ComboBox Opcoes;
        }

        private readonly List<Linha> _linhas = new List<Linha>();

        public TelaVinculosRede(RedeRevisao revisao, string numero, bool poste)
        {
            Text = "Vínculos · " + numero;
            Width = 880; Height = 490;
            StartPosition = FormStartPosition.CenterParent;
            var topo = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(8) };
            topo.Controls.Add(Visual.Rotulo("Selecione o poste ou a estrutura de cada ponta. Automático volta a usar a geometria e as regras.", Visual.Normal));
            var lista = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoScroll = true, FlowDirection = FlowDirection.TopDown, WrapContents = false };
            var raizes = revisao.Rede.Postes.Where(p => p.IrmaoDe == null).ToList();
            var estruturas = revisao.Rede.Postes.Where(p => !p.Excluido && !p.Comentario && (!p.Congelada || p.Operacao == "F") &&
                RegrasVinculo.ParticipaVinculo(p.Operacao) && p.Lido.Estruturas.Count > 0)
                .ToLookup(p => p.IrmaoDe ?? p.Numero);
            foreach (RedeRevisao.Ponta ponta in revisao.Pontas(numero, poste))
            {
                var linha = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Padding = new Padding(6) };
                string lado = ponta.A ? "A" : "B";
                string nome = revisao.Nomes[ponta.Cabo.Numero] + " · " + lado + " · " + ponta.Cabo.AtivoLido;
                var rotulo = Visual.Rotulo(nome, Visual.Normal);
                rotulo.AutoSize = false; rotulo.Width = 315; rotulo.Height = 30;
                linha.Controls.Add(rotulo);
                string atual = ponta.Poste == null ? "Sem poste" : revisao.Nomes[ponta.Poste] +
                    (ponta.Vinculo == null ? " (sem estrutura)" : " · " + ponta.Vinculo.Estrutura);
                var opcoes = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 500 };
                opcoes.Items.Add(new Destino { Nome = "Atual · " + atual });
                opcoes.Items.Add(new Destino { Nome = "Automático", Ajuste = new JObj().Set("auto", true) });
                opcoes.Items.Add(new Destino { Nome = "Sem poste", Ajuste = new JObj() });
                foreach (Poste p in raizes.Where(p => !poste || p.Numero == ponta.Poste)
                    .OrderBy(p => !OrdemIdentificadores.EhPosteNumerado(revisao.Nomes[p.Numero]))
                    .ThenBy(p => revisao.Nomes[p.Numero], OrdemIdentificadores.Natural))
                {
                    string ponto = revisao.Nomes[p.Numero];
                    opcoes.Items.Add(new Destino { Nome = ponto + " · só poste", Ajuste = new JObj().Set("poste", p.Numero) });
                    foreach (Poste unidade in estruturas[p.Numero])
                    {
                        for (int k = 0; k < unidade.Lido.Estruturas.Count; k++)
                        {
                            string codigo = unidade.Lido.Estruturas[k].Nome;
                            opcoes.Items.Add(new Destino { Nome = ponto + " · " + codigo + " · " + unidade.Operacao + " · " + (k + 1),
                                Ajuste = new JObj().Set("poste", p.Numero).Set("linha", unidade.Numero).Set("codigo", codigo).Set("k", k) });
                        }
                    }
                }
                opcoes.SelectedIndex = 0;
                linha.Controls.Add(opcoes);
                lista.Controls.Add(linha);
                _linhas.Add(new Linha { Chave = ponta.Chave, Opcoes = opcoes });
            }
            if (_linhas.Count == 0)
                lista.Controls.Add(Visual.Rotulo(poste ? "Nenhum cabo está associado a este poste. Abra o cabo para escolher o poste da ponta."
                    : "Salve pelo menos uma anotação para revisar as pontas deste cabo.", Visual.Normal));
            var rodape = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8) };
            rodape.Controls.Add(Visual.Botao("Aplicar vínculos", (s, e) => DialogResult = DialogResult.OK, true));
            rodape.Controls.Add(Visual.Botao("Cancelar", (s, e) => DialogResult = DialogResult.Cancel));
            Controls.Add(lista); Controls.Add(rodape); Controls.Add(topo);
            Visual.Aplicar(this);
        }

        public bool Aplicar(JObj ajustes)
        {
            bool mudou = false;
            foreach (Linha linha in _linhas)
            {
                JObj ajuste = ((Destino)linha.Opcoes.SelectedItem).Ajuste;
                if (ajuste == null) continue;
                if (ajuste.Bool("auto", false)) ajustes.Remove(linha.Chave);
                else ajustes.Set(linha.Chave, ajuste);
                mudou = true;
            }
            return mudou;
        }
    }
}
