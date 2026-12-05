using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OrcamentoNanoCAD.Nucleo
{
    internal static class LeituraPernambuco
    {
        private static readonly Regex PontoNome = new Regex(@"^P\s*([0-9]+)$", RegexOptions.IgnoreCase);
        private static readonly Regex Identificacao = new Regex(@"^(?:[A-Z]{1,3}[0-9]{5,9}$|R[MT]\s*-\s*[0-9]+\s+[A-Z]{1,3}(?:\s|$)|\[BLOCO)", RegexOptions.IgnoreCase);
        private static readonly Regex AtivoNota = new Regex(@"^(?:\d+\s+)?[A-Z0-9][A-Z0-9_./() -]{0,42}$", RegexOptions.IgnoreCase);

        internal static bool EhAnotacao(string texto)
        {
            string s = (texto ?? "").Trim();
            return s.Length > 0 && !PontoNome.IsMatch(s) && !Identificacao.IsMatch(s);
        }

        internal static bool EhIdentificacao(string entidade)
        {
            return entidade == "RAMAIS" || entidade == "RAMAL" || entidade == "BARRAMENTO";
        }

        private static bool Dentro(Ponto p, double[] c, double folga)
        {
            return p.X >= c[0] - folga && p.X <= c[2] + folga && p.Y >= c[1] - folga && p.Y <= c[3] + folga;
        }

        private static double[] Limites(IList<Ponto> pontos)
        {
            return new[] { pontos.Min(p => p.X), pontos.Min(p => p.Y), pontos.Max(p => p.X), pontos.Max(p => p.Y) };
        }

        internal static string SemMetadados(string texto)
        {
            return string.Join(", ", (texto ?? "").Split(',').Select(t => t.Trim()).Where(t => EhAnotacao(t)).ToArray());
        }

        internal static Func<TextoDesenho, Ponto> PosicoesDasLinhas(IEnumerable<TextoDesenho> textos)
        {
            var grupos = textos.ToLookup(t => t.Handle, StringComparer.OrdinalIgnoreCase);
            return t =>
            {
                if (t.Caixa == null || t.Tipo != "MTEXT") return t.Centro;
                int total = grupos[t.Handle].Count();
                double altura = t.Caixa[3] - t.Caixa[1];
                // Algumas exportações mantêm no MTEXT a caixa da nota antiga, maior que os parágrafos visíveis.
                if (t.Altura > 0 && altura > 2.4 * t.Altura * total)
                    return new Ponto(t.Centro.X, t.Y - (t.Parte + 0.5) * 1.5 * t.Altura);
                return new Ponto(t.Centro.X, t.Caixa[3] - (t.Parte + 0.5) * altura / total);
            };
        }

        /// <summary>Registra o alvo da guia antes da associação por raio e aplica o padrão gráfico da nota às linhas reconhecidas.</summary>
        internal static List<TextoLido> Preparar(DesenhoBruto bruto, Desenho desenho, RegrasProjeto regras, List<TextoLido> oficiais,
            bool exigirVisibilidade = false, bool identificarCerca = false, bool porTracado = false)
        {
            if (identificarCerca) CercasLeitura.Juntar(desenho, oficiais);
            var ocultos = bruto.Entidades.Where(e => e.Invisivel).ToList();
            var handlesOcultos = new HashSet<string>(ocultos.Select(e => e.Handle), StringComparer.OrdinalIgnoreCase);
            var textoOculto = ocultos.Where(e => !string.IsNullOrEmpty(e.Texto)).ToLookup(e => e.Layer, StringComparer.OrdinalIgnoreCase);
            var nativos = desenho.Textos.Where(t => !handlesOcultos.Contains(t.Handle) &&
                (t.Tipo == "TEXT" || t.Tipo == "MTEXT" || t.Tipo == "MLEADER")).ToList();
            var posicao = PosicoesDasLinhas(nativos);
            var locais = LeitorProjeto.ClassificarTextos(nativos, regras);
            foreach (TextoLido lido in locais.Where(l => l.T.CercaIdentificada))
            {
                lido.R.Ativo = lido.T.Texto;
                lido.R.Entidade = "ESTRUTURA";
                if (MapaManual.NormalizarOperacao(lido.R.Operacao) == null)
                    lido.R.Operacao = LeituraCadSuite.OperacaoDaLayer(lido.T.Layer) ?? "F";
            }
            var porTexto = nativos.ToLookup(t => MotorLeitor.LimparTexto(t.Texto) + "|" + t.Layer, StringComparer.OrdinalIgnoreCase);
            var lidos = new List<TextoLido>();
            foreach (TextoLido l in oficiais ?? locais)
            {
                if (!EhAnotacao(l.T.Texto) || !EhAnotacao(l.R.Ativo) || EhIdentificacao(l.R.Entidade) || l.T.Tipo == "BLOCO_DEF")
                    continue;
                if (oficiais != null && string.IsNullOrEmpty(l.T.Handle))
                {
                    var proximos = porTexto[MotorLeitor.LimparTexto(l.T.Texto) + "|" + l.T.Layer]
                        .Where(t => new Ponto(t.X, t.Y).Dist(new Ponto(l.T.X, l.T.Y)) <= Math.Max(0.01, t.Altura * 0.1)).Take(2).ToList();
                    if (proximos.Count == 1) l.T = proximos[0];
                }
                if (handlesOcultos.Contains(l.T.Handle)) continue;
                if (string.IsNullOrEmpty(l.T.Handle) && textoOculto[l.T.Layer].Any(e =>
                    new Ponto(e.X, e.Y).Dist(new Ponto(l.T.X, l.T.Y)) <= Math.Max(0.01, e.Altura * 0.1))) continue;
                if (!exigirVisibilidade || !string.IsNullOrEmpty(l.T.Handle)) lidos.Add(l);
            }
            if (exigirVisibilidade && oficiais != null)
            {
                var presentes = new HashSet<string>(lidos.Where(l => l.R.Entidade != "0").Select(l => l.T.Handle + ":" + l.T.Parte));
                lidos.AddRange(locais.Where(l => l.R.Entidade != "0" && !EhIdentificacao(l.R.Entidade) &&
                    EhAnotacao(l.T.Texto) && EhAnotacao(l.R.Ativo) && presentes.Add(l.T.Handle + ":" + l.T.Parte)));
            }
            var porHandle = lidos.Where(t => !string.IsNullOrEmpty(t.T.Handle)).ToLookup(t => t.T.Handle, StringComparer.OrdinalIgnoreCase);
            var locaisPorHandle = locais.Where(t => !string.IsNullOrEmpty(t.T.Handle)).ToLookup(t => t.T.Handle, StringComparer.OrdinalIgnoreCase);
            var linhas = bruto.Entidades.Where(e => !e.Invisivel && e.Pontos.Count >= 2 && (e.Tipo == "LINE" || e.Tipo == "LWPOLYLINE" || e.Tipo == "POLYLINE" || e.Tipo == "LEADER")).ToList();
            var ids = nativos.Select(t => new { Texto = t, Id = PontoNome.Match((t.Texto ?? "").Trim()) }).Where(x => x.Id.Success).ToList();
            var tratados = new HashSet<TextoDesenho>();
            foreach (EntidadeBruta balao in linhas.Where(e => e.Pontos.Count >= 4 && e.Pontos[0].Dist(e.Pontos[e.Pontos.Count - 1]) < 1e-6)
                .OrderBy(e => { double[] b = Limites(e.Pontos); return (b[2] - b[0]) * (b[3] - b[1]); }))
            {
                double[] c = Limites(balao.Pontos);
                var textos = nativos.Where(t => !tratados.Contains(t) && EhAnotacao(t.Texto) && Dentro(posicao(t), c, 0)).ToList();
                if (textos.Count == 0) continue;
                double h = LeitorProjeto.AlturaTipica(textos);
                if (c[3] - c[1] > 12 * h || c[2] - c[0] > 120 * h) continue; // molduras do desenho não são balões
                var pecas = linhas.Where(l => l == balao || (l.Pontos.Count == 2 && l.Pontos.All(p => Dentro(p, c, h)))).ToList();
                var marcas = NotaCompleta.Operacoes(new DesenhoBruto { Entidades = pecas }, textos, posicao);
                var guias = linhas.Where(e => e != balao && e.Pontos[0].Dist(e.Pontos[e.Pontos.Count - 1]) > h)
                    .Select(e => new { E = e, A = e.Pontos[0], B = e.Pontos[e.Pontos.Count - 1] })
                    .Where(g => Dentro(g.A, c, h * 0.65) != Dentro(g.B, c, h * 0.65))
                    .Select(g => Dentro(g.A, c, h * 0.65) ? g.E.Pontos : g.E.Pontos.AsEnumerable().Reverse().ToList()).ToList();
                var etiqueta = ids.Where(x => x.Texto.Y >= c[3] - h && x.Texto.Y <= c[3] + 4 * h &&
                    x.Texto.X >= c[0] - h && x.Texto.X <= c[2] + h).OrderBy(x => x.Texto.Centro.Dist(new Ponto(c[0], c[3]))).FirstOrDefault();
                var destinoPoste = guias.SelectMany(g => desenho.Postes.Select(p => new { Guia = g, Poste = p, Dist = g.Last().Dist(new Ponto(p.X, p.Y)) }))
                    .Where(x => x.Dist <= 2 * h).OrderBy(x => x.Dist).FirstOrDefault();
                bool legendaPoste = etiqueta != null || textos.Any(t => Anotacoes.LerPoste(t.Texto).CodigoPoste != null);
                if (legendaPoste && destinoPoste != null && etiqueta != null)
                    destinoPoste.Poste.NomePonto = "P" + etiqueta.Id.Groups[1].Value;
                foreach (TextoDesenho t in textos)
                {
                    tratados.Add(t);
                    string op;
                    if (!marcas.TryGetValue(t, out op)) continue;
                    TextoLido lido = porHandle[t.Handle].FirstOrDefault(l => l.T.Parte == t.Parte)
                        ?? locaisPorHandle[t.Handle].FirstOrDefault(l => l.T.Parte == t.Parte && EhAnotacao(l.R.Ativo) && !EhIdentificacao(l.R.Entidade));
                    bool cabo = !t.CercaIdentificada && !legendaPoste && (lido != null && lido.R.Entidade == "CABO" ||
                        (Anotacoes.EhNotacao(t.Texto) && !string.IsNullOrEmpty(Anotacoes.LerCabo(t.Texto).Codigo)));
                    if (cabo && lidos.Any(l => l != lido && l.T.Handle == t.Handle && l.T.Parte == t.Parte && l.R.Entidade == "CABO"))
                        continue;
                    if (lido == null && !cabo && !legendaPoste && destinoPoste == null) continue;
                    if (!cabo && (lido == null || lido.R.Entidade == "0") && !SemMetadados(t.Texto).Split(',').All(v => AtivoNota.IsMatch(v.Trim()))) continue;
                    if (Construtor.EhComprimento(t.Texto)) continue;
                    if (lido == null || lido.R.Entidade == "0" || cabo != (lido.R.Entidade == "CABO"))
                        lido = new TextoLido { T = t, R = new ResultadoLeitor { Entidade = cabo ? "CABO" : "ESTRUTURA", Ativo = t.Texto } };
                    lido.T = t;
                    if (cabo)
                    {
                        string nivel = LeitorProjeto.NivelDoTexto(t.Texto);
                        var alvo = guias.SelectMany(g => desenho.Linhas.Where(l => l.Pontos.Count >= 2 && l.Handle != balao.Handle &&
                                !l.Leader && (l.RedePeloTracado ?? regras.Leitura.ClassificarRede(l.Layer, l.Cor)) != null &&
                                (nivel == null || (l.RedePeloTracado ?? regras.Leitura.ClassificarRede(l.Layer, l.Cor)) == nivel))
                            .Select(l => new { Guia = g, Linha = l, Dist = Geometria.Projetar(g.Last(), l.Pontos).Distancia }))
                            .Where(x => x.Dist <= h).OrderBy(x => x.Dist).FirstOrDefault();
                        if (alvo != null) Fixar(lido.T, alvo.Linha.Handle, alvo.Guia);
                        double? metros = MapaManual.MetrosAnotados(new[] { t }, () => textos.Where(outro =>
                        {
                            string operacao;
                            return marcas.TryGetValue(outro, out operacao) && operacao == op;
                        }).ToList());
                        if (metros.HasValue) lido.R.Ativo = Anotacoes.ComMetros(lido.R.Ativo, metros.Value);
                    }
                    else
                    {
                        lido.R.Ativo = SemMetadados(t.Texto);
                        lido.R.Entidade = Anotacoes.LerPoste(lido.R.Ativo).CodigoPoste == null ? "ESTRUTURA" : "POSTE";
                        if (destinoPoste != null && !t.CercaIdentificada) Fixar(lido.T, destinoPoste.Poste.Handle, destinoPoste.Guia);
                    }
                    lido.MarcaOperacao = op;
                    string camada = LeituraCadSuite.OperacaoDaLayer(t.Layer);
                    if (camada == "F" && op == "I") op = "F";
                    lido.R.Operacao = op != "F" && (camada ?? lido.R.Operacao ?? "").StartsWith("*", StringComparison.Ordinal) ? "*" + op : op;
                    if (!lidos.Contains(lido)) lidos.Add(lido);
                }
            }
            if (oficiais != null && !exigirVisibilidade)
                ConferirVaosDocumentados(bruto, nativos, lidos, posicao);
            LerVinculosPorHandle(bruto, desenho, regras, nativos, lidos, posicao, porTracado);
            var diagonais = linhas.Where(e => e.Pontos.Count == 2 && e.NotaDaGuia == null &&
                Math.Abs(e.Pontos[0].X - e.Pontos[1].X) > 1e-6 && Math.Abs(e.Pontos[0].Y - e.Pontos[1].Y) > 1e-6)
                .Select(e => new { Linha = e, Caixa = Limites(e.Pontos) }).ToList();
            foreach (TextoLido l in lidos)
            {
                l.R.Vizinhos.Clear();
                string op = (l.R.Operacao ?? "").TrimStart('*');
                bool neutra = ReaplicacoesPernambuco.LayerNeutra(l.T.Layer) && l.R.Entidade != "0";
                if (l.MarcaOperacao == null && (op == "R" || op == "M" || neutra) && !Construtor.EhComprimento(l.T.Texto))
                {
                    Ponto p = posicao(l.T);
                    double altura = Math.Max(l.T.Altura, 0.01);
                    var pecas = diagonais.Where(e => Dentro(p, e.Caixa, altura) && e.Caixa[3] - e.Caixa[1] <= 6 * altura)
                        .Select(e => e.Linha).ToList();
                    if (pecas.Count >= 2 && NotaCompleta.Operacoes(new DesenhoBruto { Entidades = pecas }, new[] { l.T }, posicao).ContainsKey(l.T))
                    {
                        l.MarcaOperacao = "R";
                        l.R.Operacao = ((l.R.Operacao ?? "").StartsWith("*", StringComparison.Ordinal) ? "*" : "") + "R";
                    }
                }
                string camada = LeituraCadSuite.OperacaoDaLayer(l.T.Layer);
                if (l.R.Entidade != "CABO")
                {
                    l.R.Ativo = SemMetadados(l.R.Ativo);
                    if (l.T.AlvoLeitura == null && camada == "F") l.R.Operacao = "F";
                }
                if (l.MarcaOperacao == null && (l.R.Operacao ?? "").TrimStart('*') == "I" &&
                    (camada == null || (porTracado && camada == "F")))
                {
                    l.R.Operacao = "F";
                    l.AvisoOperacao = camada == "F"
                        ? "Pernambuco: operação I → F pela layer de existente e ausência do retângulo de instalação. Confira a nota no desenho."
                        : "Pernambuco: operação I → F por ausência do retângulo de instalação e de layer de instalação. Confira a nota no desenho.";
                }
            }
            return lidos.Where(l => EhAnotacao(l.R.Ativo)).ToList();
        }

        private static void LerVinculosPorHandle(DesenhoBruto bruto, Desenho desenho, RegrasProjeto regras, List<TextoDesenho> nativos,
            List<TextoLido> lidos, Func<TextoDesenho, Ponto> posicao, bool porTracado)
        {
            var textos = nativos.ToLookup(t => t.Handle, StringComparer.OrdinalIgnoreCase);
            var linhas = desenho.Linhas.Where(l => !l.Leader && l.Pontos.Count >= 2).ToLookup(l => l.Handle, StringComparer.OrdinalIgnoreCase);
            var alvos = bruto.Entidades.Where(e => !e.Invisivel && LeituraCadSuite.Campo(e, "GUID").Length == 0)
                .ToLookup(e => e.Handle, StringComparer.OrdinalIgnoreCase);
            var handlesExistentes = new HashSet<string>(bruto.Entidades.Select(e => e.Handle), StringComparer.OrdinalIgnoreCase);
            var redes = linhas.SelectMany(g => g).Where(l => alvos[l.Handle].Any(e => LeituraCadSuite.Campo(e, "PAPEL").Length == 0))
                .ToLookup(l => NivelDoTracado(l, regras.Leitura));
            var porTexto = lidos.ToLookup(l => l.T.Handle, StringComparer.OrdinalIgnoreCase);
            var grupos = bruto.Entidades.Where(e => !e.Invisivel && LeituraCadSuite.Campo(e, "GUID").Length == 0 &&
                LeituraCadSuite.Campo(e, "PROGRAMA").StartsWith("CADSUITE NEOENERGIA", StringComparison.OrdinalIgnoreCase) &&
                LeituraCadSuite.Campo(e, "HANDLE").Length > 0)
                .GroupBy(e => LeituraCadSuite.Campo(e, "HANDLE"), StringComparer.OrdinalIgnoreCase);
            foreach (var grupo in grupos)
            {
                EntidadeBruta alvo = alvos[grupo.Key].FirstOrDefault();
                bool recuperar = porTracado && alvo == null && !handlesExistentes.Contains(grupo.Key);
                if (alvo == null && !recuperar) continue;
                var notas = grupo.Where(e => LeituraCadSuite.Campo(e, "PAPEL") == "ANOTACAO").ToList();
                var trechos = grupo.Where(e => LeituraCadSuite.Campo(e, "PAPEL") == "LINHA" && e.Pontos.Count >= 2).ToList();
                var anotacoes = notas.SelectMany(e => textos[e.Handle]).ToList();
                var baloes = notas.Where(e => e.Pontos.Count >= 4 && e.Pontos[0].Dist(e.Pontos.Last()) < 1e-6)
                    .Select(e => Limites(e.Pontos)).ToList();
                if (alvo != null && alvo.Tipo == "INSERT" && (alvo.Bloco ?? "").StartsWith("pg.Concreto.", StringComparison.OrdinalIgnoreCase))
                {
                    Ponto ponto = new Ponto(alvo.X, alvo.Y);
                    var associadas = anotacoes.Where(t => EhAnotacao(t.Texto) && LeitorProjeto.NivelDoTexto(t.Texto) == null)
                        .Select(t => new { Texto = t, Guia = GuiaPorHandle(trechos, t, baloes, p => p.Dist(ponto)) })
                        .Where(a => a.Guia != null).ToList();
                    if (associadas.Count == 0) continue;
                    if (!desenho.Postes.Any(p => p.Handle == alvo.Handle))
                        desenho.Postes.Add(new PosteDesenho { Handle = alvo.Handle, X = alvo.X, Y = alvo.Y, Bloco = alvo.Bloco, Layer = alvo.Layer });
                    foreach (var a in associadas.Where(a => porTexto[a.Texto.Handle].Any(l => l.T == a.Texto && l.R.Entidade != "CABO")))
                        Fixar(a.Texto, alvo.Handle, a.Guia);
                    continue;
                }

                LinhaDesenho linha = linhas[grupo.Key].FirstOrDefault();
                if (linha == null && !recuperar) continue;
                var rotulos = anotacoes.Where(t => !Construtor.EhComprimento(t.Texto) && Anotacoes.EhNotacao(t.Texto) &&
                    Anotacoes.LerCabo(t.Texto).Codigo != null && LeitorProjeto.NivelDoTexto(t.Texto) != null).ToList();
                var medidas = LeituraCadSuite.ComprimentosDosRotulos(anotacoes, rotulos);
                var baloesSimples = new HashSet<TextoDesenho>();
                var marcas = NotaCompleta.Operacoes(new DesenhoBruto { Entidades = notas }, rotulos, posicao, baloesSimples);
                var guiasRecuperadas = new Dictionary<TextoDesenho, List<Ponto>>();
                if (recuperar)
                {
                    string[] niveis = rotulos.Select(t => LeitorProjeto.NivelDoTexto(t.Texto)).Distinct().ToArray();
                    if (niveis.Length != 1 || trechos.Count == 0) continue;
                    var comprimentos = rotulos.Select(t => MapaManual.MetrosDoTexto(t.Texto) ?? medidas(t))
                        .Where(m => m.HasValue).Select(m => m.Value).Distinct().ToList();
                    var candidatos = redes[niveis[0]].Where(l => MetragemCompativel(l, comprimentos, regras.Leitura.ToleranciaMetros))
                        .Select(l => new { Linha = l, Guias = rotulos.Select(t => new { Texto = t,
                        Guia = GuiaPorHandle(trechos, t, baloes, p => Geometria.Projetar(p, l.Pontos).Distancia) })
                        .Where(x => x.Guia != null).ToList() }).Where(x => x.Guias.Count > 0).Take(2).ToList();
                    if (candidatos.Count != 1) continue;
                    linha = candidatos[0].Linha;
                    guiasRecuperadas = candidatos[0].Guias.ToDictionary(g => g.Texto, g => g.Guia);
                }
                bool tracejada = recuperar && alvos[linha.Handle].Any(e => LeituraTracadoPernambuco.EhTracejado(e.TipoLinha));
                foreach (TextoDesenho t in rotulos)
                {
                    string nivel = LeitorProjeto.NivelDoTexto(t.Texto);
                    string rede = linha.RedeDaAnotacao ?? regras.Leitura.ClassificarRede(linha.Layer, linha.Cor);
                    if (rede != null && rede != nivel) continue;
                    List<Ponto> guia;
                    string marca;
                    marcas.TryGetValue(t, out marca);
                    if (!recuperar) guia = GuiaPorHandle(trechos, t, baloes, p => Geometria.Projetar(p, linha.Pontos).Distancia);
                    else if (!guiasRecuperadas.TryGetValue(t, out guia))
                        guia = guiasRecuperadas.Where(g => MesmaIntervencao(t, g.Key, marcas, baloesSimples, tracejada))
                            .Select(g => g.Value).FirstOrDefault();
                    if (guia == null) continue;

                    linha.RedeDaAnotacao = nivel;
                    Fixar(t, linha.Handle, guia);
                    string aviso;
                    string op = LeituraCadSuite.OperacaoDoVao(LeituraCadSuite.OperacaoDaLayer(t.Layer) ??
                        LeituraCadSuite.OperacaoDaLayer(linha.Layer), marca, true, out aviso) ?? "F";
                    if (recuperar)
                        aviso = (aviso == null ? "" : aviso + " ") + "Pernambuco: operação conferida pela linha guia. O XData aponta para " +
                            grupo.Key + ", ausente do desenho. A guia confirmou o traçado " + linha.Handle + ".";
                    double? metros = MapaManual.MetrosDoTexto(t.Texto) ?? medidas(t);
                    lidos.RemoveAll(l => l.T.Handle == t.Handle && l.T.Parte == t.Parte);
                    lidos.Add(new TextoLido { T = t, MarcaOperacao = marca, AvisoOperacao = aviso,
                        R = new ResultadoLeitor { Entidade = "CABO", Operacao = op,
                            Ativo = metros.HasValue ? Anotacoes.ComMetros(t.Texto, metros.Value) : t.Texto } });
                }
            }
        }

        private static bool MesmaIntervencao(TextoDesenho a, TextoDesenho b, Dictionary<TextoDesenho, string> marcas,
            HashSet<TextoDesenho> baloesSimples, bool tracejada)
        {
            string opA, opB;
            if (!marcas.TryGetValue(a, out opA) || !marcas.TryGetValue(b, out opB)) return false;
            if ((opA == "M" && opB == "R") || (opA == "R" && opB == "M"))
                return string.Equals(MapaManual.SemMetragem(a.Texto), MapaManual.SemMetragem(b.Texto), StringComparison.OrdinalIgnoreCase);
            return tracejada && ((opA == "R" && baloesSimples.Contains(b)) || (opB == "R" && baloesSimples.Contains(a)));
        }

        private static bool MetragemCompativel(LinhaDesenho linha, List<double> comprimentos, double tolerancia)
        {
            if (comprimentos.Count == 0) return true;
            double medido = Geometria.Comprimento(linha.Pontos);
            // Com um HANDLE ausente, a guia pode tocar uma linha que atravessa vários vãos.
            return comprimentos.All(m => Math.Abs(m - medido) <= (tolerancia > 0 ? tolerancia : Math.Max(2, m * 0.1)));
        }

        private static string NivelDoTracado(LinhaDesenho linha, ConfigLeitura leitura)
        {
            string nivel = leitura.ClassificarRede(linha.Layer, linha.Cor);
            if (nivel != null || leitura.TipoPelaLayer(linha.Layer) != null) return nivel;
            return LeituraTracadoPernambuco.NivelDaLayerDeCabo(linha.Layer);
        }

        private static List<Ponto> GuiaPorHandle(IEnumerable<EntidadeBruta> trechos, TextoDesenho texto,
            IEnumerable<double[]> baloes, Func<Ponto, double> distanciaAoAlvo)
        {
            double h = Math.Max(0.02, texto.Altura);
            var caixas = baloes.Where(c => Dentro(texto.Centro, c, h)).ToList();
            return trechos.SelectMany(e => new[] { e.Pontos, e.Pontos.AsEnumerable().Reverse().ToList() })
                .Where(g => (texto.Distancia(g[0]) <= h || caixas.Any(c => Dentro(g[0], c, h))) &&
                    texto.Distancia(g.Last()) > h && distanciaAoAlvo(g.Last()) <= h * 0.5)
                .OrderBy(g => texto.Distancia(g[0])).FirstOrDefault();
        }

        private static void ConferirVaosDocumentados(DesenhoBruto bruto, List<TextoDesenho> nativos, List<TextoLido> lidos,
            Func<TextoDesenho, Ponto> posicao)
        {
            var porHandle = nativos.ToLookup(t => t.Handle, StringComparer.OrdinalIgnoreCase);
            var porRotulo = lidos.ToLookup(t => t.T.Handle, StringComparer.OrdinalIgnoreCase);
            foreach (var grupo in bruto.Entidades.Where(e => !e.Invisivel && LeituraCadSuite.Campo(e, "GUID").Length > 0)
                .GroupBy(e => LeituraCadSuite.Campo(e, "GUID"), StringComparer.OrdinalIgnoreCase))
            {
                EntidadeBruta vao = grupo.FirstOrDefault(e => LeituraCadSuite.Campo(e, "ELEMENTO") == "VAO" && e.Pontos.Count >= 2);
                if (vao == null) continue;
                var rotulos = grupo.SelectMany(e => porHandle[e.Handle]).Where(t => !t.CercaIdentificada && Anotacoes.EhNotacao(t.Texto) &&
                    !Construtor.EhComprimento(t.Texto)).ToList();
                var pecas = grupo.Where(e => e != vao && e.Pontos.Count >= 2).ToList();
                var marcas = NotaCompleta.Operacoes(new DesenhoBruto { Entidades = pecas }, rotulos, posicao);
                var medida = LeituraCadSuite.ComprimentosDosRotulos(grupo.SelectMany(e => porHandle[e.Handle]), rotulos);
                foreach (TextoDesenho t in rotulos)
                {
                    string marca;
                    marcas.TryGetValue(t, out marca);
                    var candidatos = porRotulo[t.Handle].Where(l => l.T.Parte == t.Parte).ToList();
                    if (candidatos.Count == 0)
                    {
                        string texto = MotorLeitor.LimparTexto(t.Texto);
                        candidatos = lidos.Where(l => string.IsNullOrEmpty(l.T.Handle) &&
                            string.Equals(l.T.Layer, t.Layer, StringComparison.OrdinalIgnoreCase) &&
                            MotorLeitor.LimparTexto(l.T.Texto) == texto &&
                            l.T.Centro.Dist(t.Centro) <= Math.Max(1, t.Altura * 2)).Take(1).ToList();
                    }
                    if (candidatos.Count == 0)
                    {
                        var novo = new TextoLido { T = t, R = new ResultadoLeitor() };
                        candidatos.Add(novo);
                        lidos.Add(novo);
                    }
                    foreach (TextoLido lido in candidatos)
                    {
                        string anterior = LeituraCadSuite.OperacaoDaLayer(t.Layer) ??
                            LeituraCadSuite.Operacao(LeituraCadSuite.Campo(vao, "OPERACAO")) ?? lido.R.Operacao;
                        string operacao = LeituraCadSuite.OperacaoDoVao(anterior, marca, LeituraCadSuite.NotaComPadraoGrafico(vao, pecas), out lido.AvisoOperacao);
                        if (operacao == null) continue;
                        double? metros = MapaManual.MetrosDoTexto(t.Texto) ?? medida(t);
                        lido.T = t;
                        lido.R.Entidade = "CABO";
                        lido.R.Ativo = metros.HasValue ? Anotacoes.ComMetros(t.Texto, metros.Value) : t.Texto;
                        lido.R.Operacao = operacao;
                        lido.MarcaOperacao = marca;
                        lido.T.AlvoLeitura = vao.Handle;
                    }
                }
            }
        }

        private static void Fixar(TextoDesenho t, string handle, List<Ponto> guia)
        {
            t.AlvoLeitura = handle;
            t.Guias.Add(guia);
        }

        private static Poste NovaLinha(Obra obra, Poste raiz, string operacao)
        {
            string numero;
            int i = 1;
            do { numero = raiz.Numero + "." + i++; } while (obra.PorNumero(numero) != null);
            var linha = new Poste { Manual = true, Numero = numero, IrmaoDe = raiz.Numero, Handle = raiz.Handle, Bloco = raiz.Bloco,
                X = raiz.X, Y = raiz.Y, OperacaoLida = operacao, Operacao = operacao, Congelada = operacao == "F" };
            obra.Postes.Add(linha);
            return linha;
        }

        internal static void ReporLinhaManual(Obra obra, Poste raiz, Poste anterior)
        {
            if (obra.GrupoDoPoste(raiz).Any(p => p.Operacao == anterior.Operacao && p.AtivoLido == anterior.AtivoLido && !p.Excluido))
                return;
            Poste linha = NovaLinha(obra, raiz, anterior.Operacao);
            Construtor.AplicarAtivo(linha, anterior.AtivoLido);
            linha.Entidade = anterior.Entidade;
            linha.TextoOriginal = anterior.TextoOriginal;
        }

        internal static void EditarPonto(Obra obra, Poste raiz, List<Poste> editaveis, List<CampoMapa> campos, RegrasProjeto regras)
        {
            var restantes = new List<Poste>(editaveis);
            var operacoes = campos.GroupBy(c => c.Operacao).ToList();
            var reservadas = new HashSet<string>(operacoes.Select(g => g.Key));
            foreach (var grupo in operacoes)
            {
                Poste linha = restantes.FirstOrDefault(p => p.Operacao == grupo.Key);
                if (linha == null)
                    linha = restantes.FirstOrDefault(p => !reservadas.Contains(p.Operacao) &&
                        grupo.Any(c => c.Texto == p.AtivoLido));
                if (linha != null) restantes.Remove(linha);
                else linha = NovaLinha(obra, raiz, grupo.Key);
                string ativo = string.Join(", ", grupo.Select(c => c.Texto.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
                if (linha.AtivoLido != ativo)
                {
                    if (linha.AtivoDoDesenho == null && !linha.Manual) linha.AtivoDoDesenho = linha.AtivoLido;
                    if (linha.AtivoDoDesenho == ativo) linha.AtivoDoDesenho = null;
                    Construtor.AplicarAtivo(linha, ativo);
                    linha.Entidade = linha.Lido.CodigoPoste == null ? "ESTRUTURA" : "POSTE";
                }
                if (linha.Operacao == "F" || grupo.Key == "F") linha.Congelada = grupo.Key == "F";
                linha.Operacao = grupo.Key;
            }
            foreach (Poste p in restantes) p.Excluido = true;
            foreach (Vao v in obra.Vaos)
            {
                foreach (Vinculo vi in v.Vinculos.Where(vi => vi.Manual).ToList())
                {
                    Poste p = obra.PostePorNumero(vi.Poste);
                    if (p == null || !editaveis.Contains(p)) continue;
                    if (!p.Excluido && vi.K >= 0 && vi.K < p.Lido.Estruturas.Count &&
                        regras.Vinculo.InfoEstrutura(p.Lido.Estruturas[vi.K].Nome).Codigo == vi.Estrutura) continue;
                    if (v.VinculoA == vi) v.VinculoA = null;
                    if (v.VinculoB == vi) v.VinculoB = null;
                }
            }
            Construtor.Recalcular(obra, regras);
        }

        internal static void Consolidar(Obra obra, RegrasProjeto regras)
        {
            ReaplicacoesPernambuco.Conferir(obra.Postes);
            ReaplicacoesPernambuco.Conferir(obra.Vaos);
            // Um ponto físico pode ter várias operações, mas cada operação tem uma única linha editável.
            foreach (var g in obra.Postes.Where(p => p.TemAnotacao).GroupBy(p => new { Raiz = p.IrmaoDe ?? p.Numero, p.Operacao }).ToList())
            {
                var partes = g.ToList();
                Poste raiz = partes.First();
                if (partes.Count > 1)
                {
                    string ativo = string.Join(", ", partes.OrderByDescending(p => p.TextoY).ThenBy(p => p.TextoX)
                        .ThenBy(p => p.ParteTexto).Select(p => p.AtivoLido).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
                    raiz.AtivoLido = raiz.TextoOriginal = ativo;
                    raiz.Lido = Anotacoes.LerPoste(ativo);
                    if (raiz.Lido.CodigoPoste != null) raiz.Entidade = "POSTE";
                    foreach (Poste p in partes.Skip(1))
                    {
                        if (!string.IsNullOrEmpty(p.TextoHandle))
                            raiz.FontesMontagem.Add(p.TextoHandle + ":" + p.ParteTexto);
                        raiz.FontesMontagem.AddRange(p.FontesMontagem);
                        raiz.MensagensFixas.AddRange(p.MensagensFixas);
                        obra.Postes.Remove(p);
                    }
                }
                raiz.Congelada = raiz.Operacao == "F";
            }
            foreach (Vao v in obra.Vaos) if (v.Operacao == "F") v.Congelada = true;
            Construtor.Recalcular(obra, regras);
        }
    }
}
