// Plugin/ComandosMapa.cs — TASK-038: montagem manual no formato do mapa do OrçaCore.
//   ORC_PONTO_MAPA: poste (bloco/círculo ou Enter = sem símbolo) → anotações (vários TEXT/MTEXT) → Enter → janela dos campos → ponto guardado.
//   ORC_CABO_MAPA: linha/polilinha (inteira ou [T]recho entre dois pontos) → anotações → janela (campos + comprimento) → cabo guardado.
//   ORC_MODO_MANUAL: escolhe entre as regras de um projeto e «sem regras».
// O envio à obra aberta no OrçaCore é o mesmo do painel («Adicionar anotações ao OrçaCore»). O vínculo é feito no OrçaCore. C# 5 (nanoCAD 5).
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using HostMgd.EditorInput;
using OrcamentoNanoCAD.Nucleo;
using OrcamentoNanoCAD.UI;
using Teigha.DatabaseServices;
using Teigha.Geometry;
using Teigha.Runtime;
using Application = HostMgd.ApplicationServices.Application;

namespace OrcamentoNanoCAD
{
    internal sealed class TelaModoManual : Form
    {
        private readonly RadioButton _com = new RadioButton { Text = "Usar as regras de um projeto (ativo e operação pelas regras do Leitor; texto sem regra entra como F)", AutoSize = true, Checked = true };
        private readonly RadioButton _sem = new RadioButton { Text = "Sem regras (o texto vai como está; você marca a operação)", AutoSize = true };
        private readonly ComboBox _regras = new ComboBox { Width = 420, DropDownStyle = ComboBoxStyle.DropDownList };
        public bool SemRegras { get { return _sem.Checked; } }
        public RegrasProjeto Regras { get { return _regras.SelectedItem as RegrasProjeto; } }

        public TelaModoManual(RegrasProjeto atuais, bool? semRegras)
        {
            Text = "Montagem manual"; Width = 640; Height = 260; StartPosition = FormStartPosition.CenterParent; MinimizeBox = false; MaximizeBox = false;
            var corpo = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = System.Windows.Forms.FlowDirection.TopDown, WrapContents = false, Padding = new Padding(12) };
            foreach (RegrasProjeto r in Aplicacao.RegrasParaEscolher().Where(r => !string.IsNullOrEmpty(r.Codigo))) _regras.Items.Add(r);
            if (atuais != null && !_regras.Items.Cast<RegrasProjeto>().Any(r => r.Codigo == atuais.Codigo)) _regras.Items.Insert(0, atuais);
            _regras.SelectedItem = _regras.Items.Cast<RegrasProjeto>().FirstOrDefault(r => atuais != null && r.Codigo == atuais.Codigo) ?? (_regras.Items.Count > 0 ? _regras.Items[0] : null);
            if (semRegras == true) _sem.Checked = true;
            _com.CheckedChanged += (o, e) => _regras.Enabled = _com.Checked;
            _regras.Enabled = _com.Checked;
            corpo.Controls.Add(_com); corpo.Controls.Add(_regras); corpo.Controls.Add(_sem);
            var rodape = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = System.Windows.Forms.FlowDirection.RightToLeft, Padding = new Padding(8) };
            Button ok = Visual.Botao("Começar", (o, e) => { if (_com.Checked && Regras == null) return; DialogResult = DialogResult.OK; }, true);
            Button cancelar = Visual.Botao("Cancelar", (o, e) => DialogResult = DialogResult.Cancel);
            AcceptButton = ok; CancelButton = cancelar;
            rodape.Controls.Add(ok); rodape.Controls.Add(cancelar);
            Controls.Add(corpo); Controls.Add(rodape);
            Visual.Aplicar(this);
        }
    }

    public partial class Comandos
    {
        /// <summary>Pergunta (uma vez por obra, ou quando pedido) se a montagem usa as regras de um projeto ou nenhuma. false = cancelou.</summary>
        private static bool EscolherModoManual(Sessao s, bool forcar)
        {
            if (s.Obra.RevisaoEmPontos) return !forcar;
            if (s.Obra.SemRegras.HasValue && !forcar) return true;
            using (var tela = new TelaModoManual(s.Regras, s.Obra.SemRegras))
            {
                if (Application.ShowModalDialog(tela) != DialogResult.OK) return false;
                if (!tela.SemRegras && tela.Regras != null && tela.Regras.Codigo != s.Regras.Codigo)
                {
                    RegrasProjeto r = RegrasFrescas(tela.Regras, tela.Regras.Codigo);
                    if (r == null) return false;
                    s.Regras = r; s.Obra.Projeto = r.Codigo; s.Obra.NomeRegras = r.Nome;
                }
                s.Obra.SemRegras = tela.SemRegras;
            }
            Aplicacao.Msg(s.Obra.SemRegras == true ? "Montagem manual sem regras: o texto vai como está." : "Montagem manual com as regras de " + s.Regras.Nome + ".");
            Mudou(s, true);
            return true;
        }

        private static string InfoRegras(Sessao s)
        {
            return s.Obra.SemRegras == true ? "Sem regras: o texto vai como está." : "Regras: " + s.Regras.Nome + " · texto sem regra entra como F (fictício).";
        }

        [CommandMethod("ORC_MODO_MANUAL")]
        public void CmdModoManual() { Rodar("ORC_MODO_MANUAL", s => { PrepararConstrucao(s); EscolherModoManual(s, true); }); }

        // ── escolha do objeto base (usada ao coletar e em «Definir poste/cabo») ──

        /// <summary>Bloco ou círculo do poste. 1 = escolheu (bloco), 0 = Enter (sem símbolo), -1 = cancelou.</summary>
        private static int EscolherPoste(Sessao s, string mensagem, out PosteDesenho bloco)
        {
            bloco = null;
            Editor ed = s.Doc.Editor;
            while (true)
            {
                PromptEntityOptions o = new PromptEntityOptions(mensagem);
                o.AllowNone = true;
                PromptEntityResult r = ed.GetEntity(o);
                if (r.Status == PromptStatus.None) return 0;
                if (r.Status != PromptStatus.OK) return -1;
                if (!PosteDoObjeto(s, r.ObjectId, out bloco)) { Aplicacao.Msg("Isso não é bloco nem círculo. Tente de novo (Enter = sem símbolo)."); continue; }
                return 1;
            }
        }

        /// <summary>0.19.0: o objeto é o símbolo de um poste (bloco ou círculo)? Usado por «Selecionar poste» e pelo «Selecionar» (que decide sozinho).</summary>
        private static bool PosteDoObjeto(Sessao s, ObjectId id, out PosteDesenho bloco)
        {
            bloco = null;
            DesenhoBruto b = ExtratorDesenho.LerSelecao(s.Doc, new[] { id });
            EntidadeBruta e = b.Entidades.FirstOrDefault();
            if (e == null || (e.Tipo != "INSERT" && e.Tipo != "CIRCLE")) return false;
            bloco = new PosteDesenho { Handle = e.Handle, X = e.X, Y = e.Y, Bloco = e.Tipo == "CIRCLE" ? "(círculo)" : (e.Bloco ?? ""), Layer = e.Layer };
            return true;
        }

        /// <summary>0.16.4: a linha do cabo sem perguntar «Inteira/Trecho» — LINE vale inteira; polilinha vale o TRECHO clicado (vértice a vértice).
        /// `segmento` = 1, 2… (0 = a linha toda). false = cancelou.</summary>
        private static bool EscolherLinhaDoCabo(Sessao s, string mensagem, out LinhaDesenho linha, out List<Ponto> pontos, out int segmento)
        {
            linha = null; pontos = null; segmento = 0;
            Editor ed = s.Doc.Editor;
            while (true)
            {
                PromptEntityOptions o = new PromptEntityOptions(mensagem);
                o.AllowNone = true;
                PromptEntityResult r = ed.GetEntity(o);
                if (r.Status != PromptStatus.OK) return false;
                if (!LinhaDoObjeto(s, r.ObjectId, r.PickedPoint, out linha, out pontos, out segmento)) { Aplicacao.Msg("Isso não é linha nem polilinha. Tente de novo."); continue; }
                return pontos.Count >= 2;
            }
        }

        /// <summary>0.19.0: o objeto é a linha de um cabo (linha ou polilinha, com o trecho clicado)? Usado por «Selecionar cabo» e pelo «Selecionar».</summary>
        private static bool LinhaDoObjeto(Sessao s, ObjectId id, Point3d clicado, out LinhaDesenho linha, out List<Ponto> pontos, out int segmento)
        {
            pontos = null; segmento = 0;
            linha = Montar(s, new[] { id }).Linhas.FirstOrDefault(l => !l.Leader);
            if (linha == null || linha.Pontos.Count < 2) return false;
            pontos = MapaManual.TrechoClicado(linha.Pontos, new Ponto(clicado.X, clicado.Y), out segmento);
            return pontos.Count >= 2;
        }

        private static string DescreverTrecho(int segmento, double medido)
        {
            return (segmento > 0 ? "trecho " + segmento + " da polilinha · " : "linha · ") + MapaManual.FormatarMetros(medido) + " m";
        }

        /// <summary>Todos os textos do desenho, lidos uma vez por comando (o «9 m» ao lado do rótulo de cada cabo não relê o desenho inteiro).</summary>
        private static List<TextoDesenho> TextosDoDesenhoDoComando(Sessao s)
        {
            if (s.TextosDoComando == null) s.TextosDoComando = TextosDoDesenho(s);
            return s.TextosDoComando;
        }

        /// <summary>Um ponto: anotações do poste → tela de campos → grava. false = nada foi escolhido (termina o comando).</summary>
        private static bool ColetarPonto(Sessao s, PosteDesenho bloco, ref string ultimaOp, DesenhoBruto nota = null)
        {
            List<TextoDesenho> textos = nota == null ? SelecionarTextos(s, "\nSelecione as anotações do ponto (TEXT/MTEXT, várias) e Enter: ")
                : MontadorDesenho.Montar(nota, s.Regras.Leitura).Textos;
            if (s.Obra.RevisaoEmPontos)
                textos.RemoveAll(t => !LeituraPernambuco.EhAnotacao(t.Texto));
            if (bloco == null && textos.Count == 0) return false;
            List<CampoMapa> campos = MapaManual.CamposDosTextos(textos, s.Obra.SemRegras == true ? null : s.Regras, ultimaOp, false, nota);
            if (s.Obra.RevisaoEmPontos && bloco != null)
            {
                Poste existente = s.Obra.Postes.FirstOrDefault(p => p.IrmaoDe == null &&
                    (p.Handle == bloco.Handle || p.OutrosHandles.Contains(bloco.Handle)));
                if (existente != null) { EditarPontoLido(s, existente, campos); return true; }
            }
            var numeros = s.Obra.PontosMapa.Select(p => p.Numero);
            if (s.Obra.RevisaoEmPontos) numeros = numeros.Concat(s.Obra.Postes.Select(p => p.Numero));
            string numero = MapaManual.ProximoNumero(numeros, "P");
            string titulo = "Ponto " + numero + (bloco != null ? " · poste (" + (string.IsNullOrEmpty(bloco.Bloco) ? "bloco" : bloco.Bloco) + ")" : " · sem símbolo (posição da anotação)");
            using (var tela = new TelaCamposMapa(titulo, false, campos, numero, "", 0, null, InfoRegras(s)))
            {
                if (Application.ShowModalDialog(tela) != DialogResult.OK) return true;
                var ponto = new PontoMapa { Numero = numero, Nome = tela.Nome, Comentario = tela.Comentario, Campos = tela.Campos,
                    Textos = textos.Select(t => t.Handle).Distinct().ToList(), Caixas = MapaManual.CaixasDosTextos(textos) };
                if (bloco != null) { ponto.Handle = bloco.Handle; ponto.Bloco = bloco.Bloco; ponto.X = bloco.X; ponto.Y = bloco.Y; }
                else { TextoDesenho t0 = MapaManual.OrdemDeLeitura(textos).First(); ponto.X = t0.X; ponto.Y = t0.Y; }
                s.Obra.PontosMapa.Add(ponto);
                s.GuardarTextos(textos);
                if (ponto.Campos.Count > 0) ultimaOp = ponto.Campos[ponto.Campos.Count - 1].Operacao;
                Aplicacao.Msg("@" + ponto.NomeFinal + (ponto.Comentario.Length > 0 ? " - " + ponto.Comentario : "") + ": " + MapaManual.ResumoCampos(ponto.Campos));
                Mudou(s, true);
            }
            return true;
        }

        /// <summary>Um cabo: destaca o trecho → anotações do cabo → tela de campos → grava.</summary>
        private static void ColetarCabo(Sessao s, LinhaDesenho linha, List<Ponto> pontos, int segmento, ref string ultimaOp, DesenhoBruto nota = null)
        {
            bool trecho = segmento > 0;
            double medido = MapaManual.Comprimento(pontos);
            s.DestacarTrecho(pontos);
            Aplicacao.Msg(MapaManual.ProximoNumero(s.Obra.CabosMapa.Select(c => c.Numero), "C") + ": " + DescreverTrecho(segmento, medido));
            List<TextoDesenho> textos = nota == null ? SelecionarTextos(s, "\nSelecione as anotações do cabo (TEXT/MTEXT, várias) e Enter: ")
                : MontadorDesenho.Montar(nota, s.Regras.Leitura).Textos;
            List<CampoMapa> campos = MapaManual.CamposDosTextos(textos, s.Obra.SemRegras == true ? null : s.Regras, ultimaOp, true, nota);
            if (s.Obra.RevisaoEmPontos && textos.Count == 0)
            {
                var lido = s.Obra.Vaos.Where(v => v.TemAnotacao && !v.Excluido && v.LinhaHandle == linha.Handle && v.Pontos.Count >= 2)
                    .OrderBy(v => Geometria.Projetar(Geometria.Meio(pontos), v.Pontos).Distancia).FirstOrDefault();
                if (lido != null) { s.DestacarMapa(null); EditarElemento(s, lido); return; }
            }
            string numero = MapaManual.ProximoNumero(s.Obra.CabosMapa.Select(c => c.Numero), "C");
            string tipoPrevio = MapaManual.TipoDoCabo(s.Regras.Leitura, linha.Layer, linha.Cor, campos);
            string titulo = "Cabo " + numero + " · " + DescreverTrecho(segmento, medido) + (tipoPrevio.Length > 0 ? " · " + tipoPrevio : "");
            // 0.19.1: o «9 m» escrito no desenho (escolhido ou ao lado do rótulo) é o comprimento padrão; o medido na linha vira alternativa
            double? anotado = MapaManual.MetrosAnotados(textos, () => TextosDoDesenhoDoComando(s));
            if (nota != null && campos.Count == 1)
            {
                // Com um único rótulo, a escolha entre anotado e medido também vale para a linha.
                anotado = campos[0].Metros ?? anotado;
                campos[0].Metros = null;
            }
            using (var tela = new TelaCamposMapa(titulo, true, campos, "", "", medido, null, InfoRegras(s), false, anotado))
            {
                DialogResult dr = Application.ShowModalDialog(tela);
                s.DestacarMapa(null);                                                            // tira o destaque do trecho
                if (dr != DialogResult.OK) return;
                var cabo = new CaboMapa { Numero = numero, LinhaHandle = linha.Handle ?? "", Trecho = trecho, Pontos = pontos, Medido = medido,
                    Metros = tela.Metros, Campos = tela.Campos, Textos = textos.Select(t => t.Handle).Distinct().ToList(), Caixas = MapaManual.CaixasDosTextos(textos) };
                cabo.Tipo = MapaManual.TipoDoCabo(s.Regras.Leitura, linha.Layer, linha.Cor, cabo.Campos);       // 0.16.3: a cor da linha manda
                s.Obra.CabosMapa.Add(cabo);
                s.GuardarTextos(textos);
                if (cabo.Campos.Count > 0) ultimaOp = cabo.Campos[cabo.Campos.Count - 1].Operacao;
                Aplicacao.Msg(numero + " (" + MapaManual.FormatarMetros(cabo.Metros ?? medido) + " m" + (cabo.Tipo.Length > 0 ? ", " + cabo.Tipo : "") + "): " + MapaManual.ResumoCampos(cabo.Campos));
                Mudou(s, true);
            }
        }

        [CommandMethod("ORC_PONTO_MAPA")]
        public void CmdPontoMapa()
        {
            Rodar("ORC_PONTO_MAPA", s =>
            {
                if (s.EnviandoAnotacoes) return;
                PrepararConstrucao(s);
                if (!EscolherModoManual(s, false)) return;
                string ultimaOp = "I";
                while (true)
                {
                    PosteDesenho bloco;
                    if (EscolherPoste(s, "\nSelecione o POSTE — bloco ou círculo (Enter = sem símbolo, Esc = terminar): ", out bloco) < 0) break;
                    if (!ColetarPonto(s, bloco, ref ultimaOp)) break;
                }
            });
        }

        [CommandMethod("ORC_CABO_MAPA")]
        public void CmdCaboMapa()
        {
            Rodar("ORC_CABO_MAPA", s =>
            {
                if (s.EnviandoAnotacoes) return;
                PrepararConstrucao(s);
                if (!EscolherModoManual(s, false)) return;
                string ultimaOp = "I";
                while (true)
                {
                    LinhaDesenho linha; List<Ponto> pontos; int segmento;
                    if (!EscolherLinhaDoCabo(s, "\nSelecione a LINHA do cabo — linha ou polilinha (o trecho clicado; Esc = terminar): ", out linha, out pontos, out segmento)) break;
                    ColetarCabo(s, linha, pontos, segmento, ref ultimaOp);
                }
                s.TextosDoComando = null;
            });
        }

        /// <summary>0.19.0: «Selecionar» — um clique só: bloco/círculo = poste (abre a tela do ponto), linha/polilinha = cabo (abre a tela do cabo).
        /// Enter sem objeto = poste sem símbolo. Continua até Esc, como os outros dois.</summary>
        [CommandMethod("ORC_SELECIONAR_MAPA")]
        public void CmdSelecionarMapa()
        {
            Rodar("ORC_SELECIONAR_MAPA", s =>
            {
                if (s.EnviandoAnotacoes) return;
                PrepararConstrucao(s);
                if (!EscolherModoManual(s, false)) return;
                string ultimaOp = "I";
                Editor ed = s.Doc.Editor;
                while (true)
                {
                    PromptEntityOptions o = new PromptEntityOptions("\nSelecione o POSTE (bloco ou círculo) ou o CABO (linha ou polilinha) — Enter = poste sem símbolo, Esc = terminar: ");
                    o.AllowNone = true;
                    PromptEntityResult r = ed.GetEntity(o);
                    if (r.Status == PromptStatus.None) { if (!ColetarPonto(s, null, ref ultimaOp)) break; continue; }
                    if (r.Status != PromptStatus.OK) break;
                    PosteDesenho bloco;
                    if (PosteDoObjeto(s, r.ObjectId, out bloco)) { if (!ColetarPonto(s, bloco, ref ultimaOp)) break; continue; }
                    LinhaDesenho linha; List<Ponto> pontos; int segmento;
                    if (LinhaDoObjeto(s, r.ObjectId, r.PickedPoint, out linha, out pontos, out segmento)) { ColetarCabo(s, linha, pontos, segmento, ref ultimaOp); continue; }
                    Aplicacao.Msg("Isso não é poste (bloco ou círculo) nem cabo (linha ou polilinha). Tente de novo.");
                }
                s.TextosDoComando = null;
            });
        }

        [CommandMethod("ORC_NOTA_COMPLETA", CommandFlags.UsePickSet)]
        public void CmdNotaCompleta()
        {
            Rodar("ORC_NOTA_COMPLETA", s =>
            {
                if (s.EnviandoAnotacoes) return;
                Editor ed = s.Doc.Editor;
                PromptSelectionResult selecao = Compat.Tentar("pré-seleção da nota", () => ed.SelectImplied(), (PromptSelectionResult)null);
                if (selecao == null || selecao.Status != PromptStatus.OK)
                {
                    var opcoes = new PromptSelectionOptions { MessageForAdding = "\nSelecione a nota completa (textos, balão, X e guia) e pressione Enter: " };
                    var filtro = new SelectionFilter(new[] { new TypedValue((int)DxfCode.Start, "TEXT,MTEXT,LINE,LWPOLYLINE,POLYLINE,LEADER,MULTILEADER") });
                    selecao = ed.GetSelection(opcoes, filtro);
                    if (selecao.Status != PromptStatus.OK) return;
                }

                ObjectId[] ids = selecao.Value.GetObjectIds();
                DesenhoBruto nota = ExtratorDesenho.LerSelecao(s.Doc, ids);
                foreach (string aviso in nota.Avisos) Aplicacao.Log("nota completa: " + aviso);
                nota.Entidades.RemoveAll(e => !NotaCompleta.EhPeca(e));
                if (!nota.Entidades.Any(e => !e.Invisivel && !string.IsNullOrEmpty((e.Texto ?? "").Trim())))
                {
                    Aplicacao.Msg("A seleção precisa incluir ao menos um texto de anotação.");
                    return;
                }

                string ultimaOp = "I";
                try
                {
                    while (true)
                    {
                        var alvo = ed.GetEntity(new PromptEntityOptions("\nClique no poste ou no trecho do cabo (Esc = cancelar): "));
                        if (alvo.Status != PromptStatus.OK) return;
                        if (ids.Contains(alvo.ObjectId))
                        {
                            Aplicacao.Msg("Clique no objeto da rede fora da seleção da nota.");
                            continue;
                        }
                        PosteDesenho poste;
                        LinhaDesenho linha = null;
                        List<Ponto> pontos = null;
                        int segmento = 0;
                        bool ehPoste = PosteDoObjeto(s, alvo.ObjectId, out poste);
                        if (!ehPoste && !LinhaDoObjeto(s, alvo.ObjectId, alvo.PickedPoint, out linha, out pontos, out segmento))
                        {
                            Aplicacao.Msg("Selecione um bloco/círculo de poste ou uma linha/polilinha de cabo.");
                            continue;
                        }

                        PrepararConstrucao(s);
                        if (!EscolherModoManual(s, false)) return;
                        if (ehPoste) ColetarPonto(s, poste, ref ultimaOp, nota);
                        else ColetarCabo(s, linha, pontos, segmento, ref ultimaOp, nota);
                        return;
                    }
                }
                finally { s.TextosDoComando = null; s.DestacarMapa(null); }
            });
        }

        // ── 0.19.0: validação por cor ──

        /// <summary>Liga/atualiza/desliga a validação por cor conforme `s.ValidacaoCor` e o painel: textos brancos; os da montagem na cor da operação.</summary>
        internal static void AplicarValidacaoCor(Sessao s)
        {
            try
            {
                if (!s.ValidacaoCor || s.Obra == null || (s.Obra.Modo != "construir" && !s.Obra.RevisaoEmPontos) || !PainelObra.VisivelPara(s)) { DesligarValidacaoCor(s); return; }
                var itens = new List<KeyValuePair<List<string>, List<CampoMapa>>>();
                foreach (PontoMapa p in s.Obra.PontosMapa) itens.Add(new KeyValuePair<List<string>, List<CampoMapa>>(p.Textos, p.Campos));
                foreach (CaboMapa c in s.Obra.CabosMapa) itens.Add(new KeyValuePair<List<string>, List<CampoMapa>>(c.Textos, c.Campos));
                var faltam = new HashSet<string>(itens.SelectMany(i => i.Key).Where(h => !string.IsNullOrEmpty(h) && !s.TextosMapa.ContainsKey(h)));
                if (faltam.Count > 0)                                               // obra reaberta: lê o desenho uma vez para saber o texto de cada handle
                    s.GuardarTextos(TextosDoDesenho(s).Where(t => faltam.Contains(t.Handle)));
                var porHandle = new Dictionary<string, string>();
                foreach (KeyValuePair<List<string>, List<CampoMapa>> item in itens)
                {
                    var partes = new List<TextoDesenho>();
                    foreach (string h in item.Key)
                    {
                        List<TextoDesenho> l;
                        if (s.TextosMapa.TryGetValue(h, out l)) partes.AddRange(l);
                    }
                    foreach (KeyValuePair<string, string> kv in MapaManual.OperacoesDosTextos(partes, item.Value)) porHandle[kv.Key] = kv.Value;
                }
                if (s.Obra.RevisaoEmPontos)
                {
                    var porTexto = s.Obra.Elementos.Where(e => e.TemAnotacao && !e.Excluido)
                        .SelectMany(e => new[] { e.TextoHandle }.Concat(e.FontesMontagem.Where(f => f.Contains(":"))
                            .Select(f => f.Split(':')[0])), (e, h) => new { Handle = h, e.Operacao })
                        .Where(x => !string.IsNullOrEmpty(x.Handle)).GroupBy(x => x.Handle);
                    foreach (var grupo in porTexto)
                    {
                        var ops = grupo.Select(x => x.Operacao).Distinct().ToList();
                        porHandle[grupo.Key] = ops.Count == 1 ? ops[0] : "?";
                    }
                }
                var cores = new Dictionary<ObjectId, short>();
                var assinatura = new List<string>();
                foreach (KeyValuePair<string, string> kv in porHandle)
                {
                    try
                    {
                        ObjectId id = s.Doc.Database.GetObjectId(false, new Handle(Convert.ToInt64(kv.Key, 16)), 0);
                        if (id.IsNull) continue;
                        cores[id] = ValidacaoPorCor.CorDaOperacao(kv.Value);
                        assinatura.Add(kv.Key + "=" + kv.Value);
                    }
                    catch (System.Exception) { }                                    // handle que não existe mais no desenho: fica sem cor
                }
                assinatura.Sort(StringComparer.Ordinal);
                string chave = string.Join(";", assinatura.ToArray());
                if (s.CoresTextos.Ligada && chave == s.AssinaturaCor) return;       // nada mudou: sem regen à toa
                if (!s.CoresTextos.Aplicar(cores))
                {
                    s.ValidacaoCor = false;
                    Aplicacao.Msg("Validação por cor indisponível neste nanoCAD (precisa do nanoCAD 26). Use Conferir → Cores por operação.");
                    return;
                }
                s.AssinaturaCor = chave;
                s.Doc.Editor.Regen();
            }
            catch (System.Exception e) { Aplicacao.Log("Validação por cor: " + e); DesligarValidacaoCor(s); }
        }

        internal static void DesligarValidacaoCor(Sessao s)
        {
            if (!s.CoresTextos.Ligada) return;
            s.CoresTextos.Dispose();
            s.AssinaturaCor = null;
            try { s.Doc.Editor.Regen(); } catch (System.Exception) { }
        }

        [CommandMethod("ORC_VALIDAR_COR")]
        public void CmdValidarCor()
        {
            Rodar("ORC_VALIDAR_COR", s =>
            {
                if (!PrecisaObra(s)) return;
                if (s.Obra.Modo != "construir" && !s.Obra.RevisaoEmPontos)
                { Aplicacao.Msg("A validação por cor está disponível na montagem manual e na revisão de Pernambuco (081)."); return; }
                s.ValidacaoCor = !s.ValidacaoCor;
                AplicarValidacaoCor(s);
                Aplicacao.Msg(s.ValidacaoCor ? "Validação por cor LIGADA: textos brancos; cada anotação usada ganha a cor da operação (I vermelho, R magenta, M azul, * escuro, F amarelo, misto laranja)."
                                             : "Validação por cor desligada.");
                PainelObra.AtualizarSeAberto(s);
            });
        }

        // ── item do mapa escolhido no painel («M:P1» / «M:C1») ──

        private static string LerItemDoMapa(Sessao s, string prompt)
        {
            PromptResult r = s.Doc.Editor.GetString(new PromptStringOptions("\n" + prompt + " (P1, C2…): ") { AllowSpaces = false });
            if (r.Status != PromptStatus.OK) return null;
            string n = (r.StringResult ?? "").Trim().ToUpperInvariant();
            return n.StartsWith(MapaManual.PrefixoPainel) ? n.Substring(MapaManual.PrefixoPainel.Length) : n;
        }

        private static string AvisoEnviado(bool enviado)
        {
            return enviado ? "Já enviado ao OrçaCore: o ajuste fica aqui e não é reenviado (altere também no OrçaCore)." : null;
        }

        /// <summary>Clique no painel: enquadra o item e o destaca junto com o objeto base (poste ou linha do cabo).</summary>
        [CommandMethod("ORC_MAPA_ZOOM")]
        public void CmdMapaZoom()
        {
            Rodar("ORC_MAPA_ZOOM", s =>
            {
                if (!PrecisaObra(s)) return;
                string n = LerItemDoMapa(s, "Item do mapa");
                if (n == null) return;
                List<Ponto> pts = MapaManual.PontosParaZoom(s.Obra, n);
                PontoMapa p = s.Obra.PontosMapa.FirstOrDefault(x => x.Numero == n);
                CaboMapa c = p == null ? s.Obra.CabosMapa.FirstOrDefault(x => x.Numero == n) : null;
                foreach (double[] cx in p != null ? p.Caixas : c != null ? c.Caixas : new List<double[]>())
                { pts.Add(new Ponto(cx[0], cx[1])); pts.Add(new Ponto(cx[2], cx[3])); }
                if (pts.Count > 0) ZoomPontos(s, pts);
                s.DestacarMapa(n);
            });
        }

        [CommandMethod("ORC_MAPA_ITEM")]
        public void CmdMapaItem()
        {
            Rodar("ORC_MAPA_ITEM", s =>
            {
                if (!PrecisaObra(s) || s.EnviandoAnotacoes) return;
                string n = LerItemDoMapa(s, "Item do mapa");
                if (n == null) return;
                List<Ponto> pts = MapaManual.PontosParaZoom(s.Obra, n);
                if (pts.Count > 0) ZoomPontos(s, pts);
                s.DestacarMapa(n);
                PontoMapa ponto = s.Obra.PontosMapa.FirstOrDefault(x => x.Numero == n);
                CaboMapa cabo = ponto == null ? s.Obra.CabosMapa.FirstOrDefault(x => x.Numero == n) : null;
                if (ponto == null && cabo == null) { Aplicacao.Msg("Item " + n + " não existe na montagem."); return; }
                string aviso = AvisoEnviado(ponto != null ? ponto.Enviado : cabo.Enviado) ?? InfoRegras(s);
                if (ponto != null)
                {
                    using (var tela = new TelaCamposMapa("Ponto " + ponto.Numero + (string.IsNullOrEmpty(ponto.Handle) ? " · sem símbolo" : " · poste"), false,
                        ponto.Campos, ponto.NomeFinal, ponto.Comentario, 0, null, aviso, true, verVinculos: () => RevisarVinculos(s, ponto.Numero, true)))
                    {
                        DialogResult d = Application.ShowModalDialog(tela);
                        if (d == DialogResult.Abort) { s.Obra.PontosMapa.Remove(ponto); Aplicacao.Msg("Ponto " + ponto.Numero + " excluído da montagem."); s.DestacarMapa(null); Mudou(s, true); }
                        else if (d == DialogResult.OK) { ponto.Nome = tela.Nome; ponto.Comentario = tela.Comentario; ponto.Campos = tela.Campos; Mudou(s, true); }
                    }
                    return;
                }
                using (var tela = new TelaCamposMapa("Cabo " + cabo.Numero + " · " + (cabo.Trecho ? "trecho" : "linha") + " · " + MapaManual.FormatarMetros(cabo.Medido) + " m"
                    + (string.IsNullOrEmpty(cabo.Tipo) ? "" : " · " + cabo.Tipo), true, cabo.Campos, "", "", cabo.Medido, cabo.Metros, aviso, true, verVinculos: () => RevisarVinculos(s, cabo.Numero, false)))
                {
                    DialogResult d = Application.ShowModalDialog(tela);
                    if (d == DialogResult.Abort) { s.Obra.CabosMapa.Remove(cabo); Aplicacao.Msg("Cabo " + cabo.Numero + " excluído da montagem."); s.DestacarMapa(null); Mudou(s, true); }
                    else if (d == DialogResult.OK) { cabo.Campos = tela.Campos; cabo.Metros = tela.Metros; Mudou(s, true); }
                }
            });
        }

        /// <summary>Excluir o item (o painel já confirmou).</summary>
        [CommandMethod("ORC_MAPA_EXCLUIR")]
        public void CmdMapaExcluir()
        {
            Rodar("ORC_MAPA_EXCLUIR", s =>
            {
                if (!PrecisaObra(s) || s.EnviandoAnotacoes) return;
                string n = LerItemDoMapa(s, "Item do mapa a excluir");
                if (n == null) return;
                int tirados = s.Obra.PontosMapa.RemoveAll(x => x.Numero == n) + s.Obra.CabosMapa.RemoveAll(x => x.Numero == n);
                if (tirados == 0) { Aplicacao.Msg("Item " + n + " não existe na montagem."); return; }
                s.DestacarMapa(null);
                Aplicacao.Msg((n.StartsWith("C") ? "Cabo " : "Ponto ") + n + " excluído da montagem.");
                Mudou(s, true);
            });
        }

        /// <summary>Definir o objeto base: outro bloco/círculo para o ponto (Enter = sem símbolo) ou outra linha/trecho para o cabo. Os campos ficam.</summary>
        [CommandMethod("ORC_MAPA_OBJETO")]
        public void CmdMapaObjeto()
        {
            Rodar("ORC_MAPA_OBJETO", s =>
            {
                if (!PrecisaObra(s) || s.EnviandoAnotacoes) return;
                string n = LerItemDoMapa(s, "Item do mapa");
                if (n == null) return;
                PontoMapa ponto = s.Obra.PontosMapa.FirstOrDefault(x => x.Numero == n);
                CaboMapa cabo = ponto == null ? s.Obra.CabosMapa.FirstOrDefault(x => x.Numero == n) : null;
                if (ponto == null && cabo == null) { Aplicacao.Msg("Item " + n + " não existe na montagem."); return; }
                s.DestacarMapa(n);
                string aviso = AvisoEnviado(ponto != null ? ponto.Enviado : cabo.Enviado);
                if (aviso != null) Aplicacao.Msg(aviso);
                if (ponto != null)
                {
                    PosteDesenho bloco;
                    int r = EscolherPoste(s, "\nNovo POSTE de " + ponto.NomeFinal + " — bloco ou círculo (Enter = sem símbolo, Esc = manter): ", out bloco);
                    if (r < 0) return;
                    if (bloco != null) { ponto.Handle = bloco.Handle; ponto.Bloco = bloco.Bloco; ponto.X = bloco.X; ponto.Y = bloco.Y; }
                    else
                    {
                        ponto.Handle = ""; ponto.Bloco = "";
                        if (ponto.Caixas.Count > 0) { ponto.X = ponto.Caixas[0][0]; ponto.Y = ponto.Caixas[0][3]; }
                    }
                    Aplicacao.Msg("Ponto " + ponto.NomeFinal + ": " + (bloco != null ? "poste (" + (string.IsNullOrEmpty(bloco.Bloco) ? "bloco" : bloco.Bloco) + ")" : "sem símbolo (posição da anotação)") + ".");
                }
                else
                {
                    LinhaDesenho linha; List<Ponto> pontos; int segmento;
                    if (!EscolherLinhaDoCabo(s, "\nNova LINHA do cabo " + cabo.Numero + " — linha ou polilinha (o trecho clicado; Esc = manter): ", out linha, out pontos, out segmento)) return;
                    bool eraMedido = !cabo.Metros.HasValue || System.Math.Abs(cabo.Metros.Value - MapaManual.UsadoPadrao(cabo.Medido)) <= 0.05;
                    cabo.LinhaHandle = linha.Handle ?? ""; cabo.Trecho = segmento > 0; cabo.Pontos = pontos; cabo.Medido = MapaManual.Comprimento(pontos);
                    if (eraMedido) cabo.Metros = MapaManual.UsadoPadrao(cabo.Medido);          // o usado digitado fica; o que era o medido acompanha a linha nova
                    cabo.Tipo = MapaManual.TipoDoCabo(s.Regras.Leitura, linha.Layer, linha.Cor, cabo.Campos);
                    Aplicacao.Msg("Cabo " + cabo.Numero + ": " + DescreverTrecho(segmento, cabo.Medido)
                        + (cabo.Tipo.Length > 0 ? " · " + cabo.Tipo : "") + " · vale " + MapaManual.FormatarMetros(cabo.Metros ?? cabo.Medido) + " m.");
                }
                Mudou(s, true);
                s.DestacarMapa(n);
            });
        }
    }
}
