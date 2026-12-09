using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    /// <summary>Entidades de rede CADSUITE e complemento pelas regras do projeto selecionado.</summary>
    public static class LeituraCadSuite
    {
        internal static readonly HashSet<string> CamposXData = new HashSet<string>(StringComparer.Ordinal)
        {
            "ID", "GUID", "PAPEL", "DESCRICAO", "BLOCO", "OPERACAO", "SECAO", "ESTRUTURAS",
            "ESTRUTURA_INSTALAR", "ESTRUTURA_REMOVER", "ESTRUTURAS_REMOVER", "ESTRUTURAS_REALOCA",
            "ESTRUTURAS_REALOCAR_REMOVER", "BARRAMENTO", "INSTALAR", "REMOVER", "RAMAIS",
            "REDE", "CABO", "CABO_REMOVER", "METRAGEM", "METRAGEM_REMOVER", "POSTE1", "POSTE2", "ELEMENTO", "PROGRAMA",
            "HANDLE"      // 0.19.16: o vão/poste a que a nota do CADSUITE NEOENERGIA pertence; sem ele o extrator descartava o vínculo e o motor de Pernambuco nunca o usava
        };

        internal static string Campo(EntidadeBruta entidade, string chave)
        {
            return entidade.CadSuite == null ? "" : (entidade.CadSuite.Str(chave) ?? "").Trim();
        }

        internal static string Operacao(string valor)
        {
            switch (valor.ToUpperInvariant())
            {
                case "INSTALANDO": case "INSTALADO": return "I";
                case "REMOVENDO": case "REMOVIDO": return "R";
                case "REALOCANDO": case "REALOCADO": case "REAPLICANDO": case "REAPLICADO": return "M";
                case "EXISTENTE": case "MANTENDO": return "F";
                default: return null;
            }
        }

        private static void Assinalar(Elemento elemento, EntidadeBruta fonte, string ativo, string operacao, string tipo)
        {
            elemento.TextoHandle = fonte.Handle;
            elemento.TextoLayer = fonte.Layer;
            elemento.TextoOriginal = elemento.AtivoLido = ativo;
            elemento.Operacao = elemento.OperacaoLida = operacao;
            elemento.Entidade = tipo;
            elemento.Congelada = operacao == "F";
        }

        private static string Itens(EntidadeBruta e, params string[] campos)
        {
            return string.Join(", ", campos.SelectMany(c => Campo(e, c).Split(',')).Select(t => t.Trim())
                .Where(t => t.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
        }

        private static void LinhaPoste(Obra obra, Poste raiz, EntidadeBruta fonte, string ativo, string op, int parte)
        {
            if (string.IsNullOrEmpty(ativo)) return;
            string tipo = Anotacoes.LerPoste(ativo).CodigoPoste == null ? "ESTRUTURA" : "POSTE";
            Poste p = parte == 0 ? raiz : new Poste
            {
                Numero = raiz.Numero + "." + parte, IrmaoDe = raiz.Numero, Handle = raiz.Handle,
                X = raiz.X, Y = raiz.Y, Placa = raiz.Placa, Bloco = raiz.Bloco
            };
            p.ParteTexto = parte;
            Assinalar(p, fonte, ativo, op, tipo);
            p.Lido = Anotacoes.LerPoste(ativo);
            if (parte != 0) obra.Postes.Add(p);
        }

        internal static string OperacaoDaLayer(string layer)
        {
            string l = (layer ?? "").ToUpperInvariant();
            string op = null;
            if (l.Contains("REMOV")) op = "R";
            else if (l.Contains("REAPLIC") || l.Contains("REALOC")) op = "M";
            else if (l.Contains("INSTAL")) op = "I";
            else if (l.Contains("EXISTENT") || l.Contains("MANTEN")) op = "F";
            return op != null && op != "F" && l.Contains("_LV") ? "*" + op : op;
        }

        private static List<TextoDesenho> AnotacoesVisiveis(IEnumerable<EntidadeBruta> grupo, ILookup<string, TextoDesenho> textos)
        {
            return MapaManual.OrdemDeLeitura(grupo.Where(e => !e.Invisivel && (e.Tipo == "MTEXT" || e.Tipo == "TEXT"))
                .SelectMany(e => textos[e.Handle]));
        }

        private static string Limpo(string texto)
        {
            return MotorLeitor.LimparTexto(texto ?? "").ToUpperInvariant().Trim(' ', ',');
        }

        private static void CarregarPoste(Obra obra, Poste raiz, EntidadeBruta e, IEnumerable<EntidadeBruta> grupo,
            ILookup<string, TextoDesenho> textos, bool somenteVisivel, ILookup<string, TextoLido> conferidos,
            IList<EntidadeBruta> blocosVisiveis)
        {
            string op = OperacaoDaLayer(e.Layer) ?? Operacao(Campo(e, "OPERACAO"));
            bool troca = Campo(e, "OPERACAO") == "SUBSTITUINDO";
            if (troca && op == null) op = "I";
            string ativos = Itens(e, "ESTRUTURAS");
            string descricao = Campo(e, "DESCRICAO");
            if (descricao.Length > 0 && Anotacoes.LerPoste(ativos).CodigoPoste == null)
                ativos = ativos.Length == 0 ? descricao : descricao + ", " + ativos;
            var dados = new Dictionary<string, string>();
            dados[op] = ativos;
            string instalar = Campo(e, "INSTALAR") == "0" ? "" : Campo(e, "ESTRUTURA_INSTALAR");
            dados["I"] = string.Join(", ", new[] { dados.ContainsKey("I") ? dados["I"] : "", instalar }.Where(t => t.Length > 0).ToArray());
            string reaplicados = Itens(e, "ESTRUTURAS_REALOCA");
            string retirar = Campo(e, "REMOVER") == "0" ? "" : Campo(e, "ESTRUTURA_REMOVER");
            var reap = new HashSet<string>(reaplicados.Split(',').Select(x => x.Trim()), StringComparer.OrdinalIgnoreCase);
            dados["R"] = string.Join(", ", new[] { dados.ContainsKey("R") ? dados["R"] : "", Itens(e, "ESTRUTURAS_REMOVER"), retirar,
                    Itens(e, "ESTRUTURAS_REALOCAR_REMOVER") }.SelectMany(t => t.Split(',')).Select(t => t.Trim())
                .Where(t => t.Length > 0 && !reap.Contains(t)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
            dados["M"] = reaplicados.Length > 0 ? reaplicados : (dados.ContainsKey("M") ? dados["M"] : "");

            var visiveis = AnotacoesVisiveis(grupo, textos);
            var porHandle = grupo.Where(x => !string.IsNullOrEmpty(x.Handle)).ToLookup(x => x.Handle);
            var nota = new DesenhoBruto { Entidades = grupo.Where(x => Campo(x, "PAPEL") != "GUIA" &&
                (!somenteVisivel || !x.Invisivel)).ToList() };
            var marcas = NotaCompleta.Operacoes(nota, visiveis, somenteVisivel ? LeituraPernambuco.PosicoesDasLinhas(visiveis) : null);
            var lidos = new List<KeyValuePair<string, TextoDesenho>>();
            var reclassificados = new HashSet<TextoDesenho>();
            double tolerancia = Math.Max(0.02, Math.Min(0.5, obra.AlturaTexto * 0.5));
            var noPonto = blocosVisiveis.Where(b => new Ponto(b.X, b.Y).Dist(raiz.Ponto) <= tolerancia).Take(2).ToList();
            EntidadeBruta existente = !troca && noPonto.Count == 1 &&
                (OperacaoDaLayer(noPonto[0].Layer) ?? Operacao(Campo(noPonto[0], "OPERACAO"))) == "F"
                && Campo(noPonto[0], "OPERACAO") != "SUBSTITUINDO" ? noPonto[0] : null;
            var guias = grupo.Where(g => !g.Invisivel && Campo(g, "PAPEL") == "GUIA" && g.Pontos.Count >= 2)
                .Select(g => g.Pontos).ToList();
            foreach (TextoDesenho t in visiveis)
            {
                EntidadeBruta parte = porHandle[t.Handle].First();
                string secao = Campo(parte, "SECAO"), papel = Campo(parte, "PAPEL"), valor = Limpo(t.Texto);
                if (secao == "TEXTO_BARRAMENTO") { if (!somenteVisivel) raiz.Placa = valor; continue; }
                if (somenteVisivel) valor = LeituraPernambuco.SemMetadados(valor);
                if (papel == "PONTO" || System.Text.RegularExpressions.Regex.IsMatch(valor, "^P[0-9]+$")) continue;
                if (papel != "ANOTACAO" || valor.Length == 0) continue;
                TextoLido confirmado = somenteVisivel ? conferidos[t.Handle].FirstOrDefault(x => x.T.Parte == t.Parte &&
                    x.R.Entidade != "0" && x.R.Entidade != "CABO") : null;
                if (!marcas.ContainsKey(t) && confirmado != null && confirmado.MarcaOperacao != null)
                    marcas[t] = confirmado.MarcaOperacao;
                string operacao;
                string layer = OperacaoDaLayer(t.Layer);
                if (marcas.TryGetValue(t, out operacao) && (!somenteVisivel || layer != "F" || operacao != "I"))
                {
                    if (layer != null && layer.StartsWith("*", StringComparison.Ordinal)) operacao = "*" + operacao;
                }
                else operacao = layer;
                if (somenteVisivel && operacao == null && confirmado == null && !secao.StartsWith("TEXTO_", StringComparison.Ordinal)) continue;
                if (operacao == null && confirmado != null) operacao = MapaManual.NormalizarOperacao(confirmado.R.Operacao);
                if (operacao == null && secao.StartsWith("TEXTO_REMOVER", StringComparison.Ordinal)) operacao = "R";
                if (somenteVisivel && secao.StartsWith("TEXTO_REALOCA_REM", StringComparison.Ordinal) && !marcas.ContainsKey(t))
                    operacao = "R";
                if (operacao == null && secao.StartsWith("TEXTO_REALOCA", StringComparison.Ordinal)) operacao = "M";
                operacao = operacao ?? op;
                if (existente != null && (operacao == "I" || operacao == "*I") && !marcas.ContainsKey(t) &&
                    guias.Any(g => GuiaUneNotaAoBloco(g, t, existente, tolerancia, obra.AlturaTexto)))
                {
                    operacao = "F";
                    reclassificados.Add(t);
                }
                lidos.Add(new KeyValuePair<string, TextoDesenho>(operacao, t));
            }

            bool divergente = false;
            var fonte = new Dictionary<string, TextoDesenho>();
            foreach (var visual in lidos.GroupBy(x => x.Key))
            {
                string anterior;
                string valor = string.Join(", ", visual.OrderByDescending(x => somenteVisivel ? x.Value.Y : 0).ThenBy(x => somenteVisivel ? x.Value.X : 0)
                    .Select(x => somenteVisivel ? LeituraPernambuco.SemMetadados(Limpo(x.Value.Texto)) : Limpo(x.Value.Texto)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
                if (dados.TryGetValue(visual.Key, out anterior) && anterior.Length > 0 && Limpo(anterior) != Limpo(valor)) divergente = true;
                dados[visual.Key] = valor;
                fonte[visual.Key] = visual.First().Value;
            }
            // Um ativo explicitamente desenhado em outra operação prevalece sobre a cópia que só existe no XData.
            var desenhados = new HashSet<string>(dados.Where(x => fonte.ContainsKey(x.Key)).SelectMany(x => x.Value.Split(','))
                .Select(Limpo), StringComparer.OrdinalIgnoreCase);
            foreach (string chave in dados.Keys.ToList())
                if (!fonte.ContainsKey(chave))
                {
                    if (somenteVisivel)
                    {
                        divergente |= dados[chave].Length > 0;
                        dados[chave] = "";
                        continue;
                    }
                    dados[chave] = string.Join(", ", dados[chave].Split(',').Select(Limpo)
                        .Where(t => t.Length > 0 && !desenhados.Contains(t)).ToArray());
                }

            int parteNumero = 0;
            foreach (string chave in new[] { op, "I", "R", "M", "F", "*I", "*R", "*M" }.Distinct())
            {
                string valor;
                if (!dados.TryGetValue(chave, out valor) || valor.Length == 0) continue;
                if (!somenteVisivel)
                {
                    LinhaPoste(obra, raiz, e, valor, chave, parteNumero++);
                    TextoDesenho anotacao;
                    if (fonte.TryGetValue(chave, out anotacao))
                        OrigemDoPoste(parteNumero == 1 ? raiz : obra.Postes.Last(), anotacao);
                    continue;
                }

                // Só agrupa após parear as linhas riscadas. Neste ponto cada linha ainda tem sua própria layer.
                foreach (TextoDesenho anotacao in lidos.Where(x => x.Key == chave).Select(x => x.Value))
                {
                    LinhaPoste(obra, raiz, e, LeituraPernambuco.SemMetadados(Limpo(anotacao.Texto)), chave, parteNumero++);
                    Poste linha = parteNumero == 1 ? raiz : obra.Postes.Last();
                    OrigemDoPoste(linha, anotacao);
                    if (reclassificados.Contains(anotacao))
                        linha.MensagensFixas.Add("Pernambuco: operação de instalação → F (existente) por ausência do retângulo de instalação e bloco existente na ponta da guia. Confira a nota no desenho.");
                    string marca;
                    marcas.TryGetValue(anotacao, out marca);
                    linha.MarcaOperacao = marca;
                    linha.ContraparteReaplicacao = Campo(porHandle[anotacao.Handle].First(), "SECAO")
                        .StartsWith("TEXTO_REALOCA_REM", StringComparison.Ordinal);
                    linha.GuiaUsada = conferidos[anotacao.Handle].Where(l => l.T.Parte == anotacao.Parte)
                        .Select(l => l.T.Guias.LastOrDefault()).FirstOrDefault(g => g != null);
                }
            }
            if (divergente) raiz.MensagensFixas.Add("CADSUITE: a anotação visível prevaleceu sobre os dados gravados.");
            if (troca && Anotacoes.LerPoste(dados["R"]).CodigoPoste == null)
                raiz.MensagensFixas.Add("CADSUITE: poste substituído sem código completo de retirada.");
            string ramais = Campo(e, "RAMAIS");
            if (!somenteVisivel && ramais.Length > 0)
            {
                var linha = new Avulso { Numero = raiz.Numero + ".RAMAIS", PertoDe = raiz, TextoX = raiz.X, TextoY = raiz.Y };
                Assinalar(linha, e, ramais, op, "RAMAIS");
                obra.Avulsos.Add(linha);
            }
        }

        private static bool GuiaUneNotaAoBloco(List<Ponto> guia, TextoDesenho texto, EntidadeBruta bloco, double toleranciaBloco, double alturaPadrao)
        {
            Ponto a = guia[0], b = guia[guia.Count - 1], posicao = new Ponto(bloco.X, bloco.Y);
            double toleranciaTexto = Math.Max(0.02, (texto.Altura > 0 ? texto.Altura : alturaPadrao) * 1.25);
            return (texto.Distancia(a) <= toleranciaTexto && b.Dist(posicao) <= toleranciaBloco) ||
                (texto.Distancia(b) <= toleranciaTexto && a.Dist(posicao) <= toleranciaBloco);
        }

        private static void OrigemDoPoste(Poste linha, TextoDesenho anotacao)
        {
            linha.TextoHandle = anotacao.Handle;
            linha.ParteTexto = anotacao.Parte;
            linha.TextoLayer = anotacao.Layer;
            linha.TextoX = anotacao.X;
            linha.TextoY = anotacao.Y;
        }

        internal static bool NotaComPadraoGrafico(EntidadeBruta vao, ICollection<EntidadeBruta> pecas)
        {
            return pecas.Count > 0 || Campo(vao, "PROGRAMA").StartsWith("CADSUITE NEOENERGIA", StringComparison.OrdinalIgnoreCase);
        }

        internal static string OperacaoDoVao(string anterior, string marca, bool desenhoConferido, out string aviso)
        {
            aviso = null;
            if (marca == null && (!desenhoConferido || anterior == null || anterior == "F")) return anterior;
            string operacao = marca == null ? "F" : marca.TrimStart('*');
            if (operacao != "F" && (anterior ?? "").StartsWith("*", StringComparison.Ordinal)) operacao = "*" + operacao;
            if (operacao == anterior) return operacao;
            string motivo = marca == "R" ? "texto dentro do X" :
                marca == "M" ? "texto abaixo da divisória do retângulo" :
                marca == "I" ? "texto dentro do retângulo, na área de instalação" : "texto sem retângulo e fora do X";
            if (marca == null && anterior.TrimStart('*') == "I") motivo = "ausência do retângulo de instalação";
            if (marca == null && anterior.TrimStart('*') == "M") motivo = "ausência da área de reaplicação abaixo da divisória";
            if (marca == null && anterior.TrimStart('*') == "R") motivo = "texto fora do X de remoção";
            if (marca == "I" && (anterior ?? "").TrimStart('*') == "M") motivo += " e fora da área de reaplicação abaixo da divisória";
            if (marca != null && marca != "R" && (anterior ?? "").TrimStart('*') == "R") motivo += " e fora do X de remoção";
            aviso = "Pernambuco: operação " + (anterior ?? "sem indicação") + " → " + operacao + " por " + motivo + ". Confira a nota no desenho.";
            return operacao;
        }

        internal static Func<TextoDesenho, double?> ComprimentosDosRotulos(IEnumerable<TextoDesenho> textos, List<TextoDesenho> rotulos)
        {
            var medidas = textos.Where(t => Construtor.EhComprimento(t.Texto)).ToList();
            var porRotulo = medidas.ToLookup(t => rotulos.OrderBy(r => r.Centro.Dist(t.Centro)).FirstOrDefault());
            bool compartilhada = medidas.Count == 1 && rotulos.Select(r => Limpo(MapaManual.SemMetragem(r.Texto))).Distinct().Count() == 1;
            return t => MapaManual.MetrosAnotados(compartilhada ? medidas : porRotulo[t], null);
        }

        private static double? Metragem(EntidadeBruta e, string campo)
        {
            double m;
            return double.TryParse(Campo(e, campo).Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out m)
                && m > 0 && !double.IsInfinity(m) ? (double?)m : null;
        }

        private static void LinhaCabo(Obra obra, EntidadeBruta e, string tipo, string ativo, string op, double? metros, int parte,
            Dictionary<string, List<Poste>> idsOriginais, string numeroRaiz = null)
        {
            if (string.IsNullOrEmpty(ativo)) return;
            var v = new Vao { Numero = numeroRaiz == null ? "V" + (obra.Vaos.Count + 1) : parte == 0 ? numeroRaiz : numeroRaiz + "." + parte,
                IrmaoDe = numeroRaiz != null && parte > 0 ? numeroRaiz : null, Tipo = tipo, LinhaHandle = e.Handle, Trecho = parte,
                Pontos = new List<Ponto>(e.Pontos), LinhaLayer = e.Layer, PosteA = Campo(e, "POSTE1"), PosteB = Campo(e, "POSTE2"),
                Metros = metros, MetrosLidos = metros, ParteTexto = parte };
            if (metros.HasValue) ativo = Anotacoes.ComMetros(ativo, metros.Value);
            Assinalar(v, e, ativo, op, "CABO");
            v.Cabo = Anotacoes.LerCabo(ativo);
            Ponto meio = Geometria.Meio(e.Pontos);
            v.TextoX = meio.X; v.TextoY = meio.Y;
            var postes = obra.Postes.Where(p => p.IrmaoDe == null).ToList();
            Ponto inicio = v.Pontos[0], fim = v.Pontos[v.Pontos.Count - 1];
            Poste a = PosteIndicado(obra, idsOriginais, v.PosteA, inicio, fim);
            Poste b = PosteIndicado(obra, idsOriginais, v.PosteB, fim, inicio);
            if (a != null && b != null && inicio.Dist(a.Ponto) + fim.Dist(b.Ponto) > inicio.Dist(b.Ponto) + fim.Dist(a.Ponto))
            {
                v.Pontos.Reverse();
                inicio = v.Pontos[0]; fim = v.Pontos[v.Pontos.Count - 1];
            }
            string antesA = v.PosteA, antesB = v.PosteB;
            v.PosteA = Ponta(postes, inicio, a, obra.AlturaTexto);
            v.PosteB = Ponta(postes, fim, b, obra.AlturaTexto);
            if (v.PosteA == null || v.PosteB == null)
                v.MensagensFixas.Add("CADSUITE: confirme os postes informados nas pontas (" + antesA + " / " + antesB + ").");
            else if (v.PosteA != antesA || v.PosteB != antesB)
                v.MensagensFixas.Add("CADSUITE: a posição desenhada prevaleceu sobre o ID de uma ponta.");
            else if (inicio.Dist(obra.PostePorNumero(v.PosteA).Ponto) > obra.AlturaTexto ||
                fim.Dist(obra.PostePorNumero(v.PosteB).Ponto) > obra.AlturaTexto)
                v.MensagensFixas.Add("CADSUITE: uma ponta informada está afastada do símbolo desenhado; confira.");
            obra.Vaos.Add(v);
        }

        private static Poste PosteIndicado(Obra obra, Dictionary<string, List<Poste>> ids, string id, Ponto ponta, Ponto oposta)
        {
            List<Poste> candidatos;
            if (!ids.TryGetValue(id, out candidatos)) return obra.PostePorNumero(id);
            if (candidatos.Count == 1) return candidatos[0];
            // Um ID herdado pela cópia só vale quando a geometria confirma qual poste é.
            var proximos = candidatos.Select(p => new { Poste = p, Distancia = p.Ponto.Dist(ponta) })
                .Where(x => x.Distancia < x.Poste.Ponto.Dist(oposta)).OrderBy(x => x.Distancia).Take(2).ToList();
            if (proximos.Count == 0 || proximos[0].Distancia > Math.Max(0.02, obra.AlturaTexto * 0.3) ||
                (proximos.Count > 1 && proximos[1].Distancia - proximos[0].Distancia < 0.02)) return null;
            return proximos[0].Poste;
        }

        private static bool EhNumeroPoste(string texto)
        {
            return System.Text.RegularExpressions.Regex.IsMatch(texto, "^P[0-9]+$");
        }

        private static string Ponta(List<Poste> postes, Ponto ponta, Poste indicado, double altura)
        {
            double tolerancia = Math.Max(0.02, altura * 0.3);
            var candidatos = postes.Select(p => new { Poste = p, Distancia = p.Ponto.Dist(ponta) })
                .Where(x => x.Distancia <= tolerancia).OrderBy(x => x.Distancia).Take(2).ToList();
            if (candidatos.Count == 0) return indicado == null ? null : indicado.Numero;
            if (candidatos.Count == 1 || candidatos[1].Distancia - candidatos[0].Distancia > 0.02)
                return candidatos[0].Poste.Numero;
            return indicado != null && candidatos.Any(c => c.Poste == indicado) ? indicado.Numero : null;
        }

        public static Obra Ler(DesenhoBruto bruto, Desenho desenho, RegrasProjeto regras, JObj associacoes,
            List<TextoLido> oficiais = null, bool identificarCerca = false, bool porTracado = false)
        {
            bool somenteVisivel = regras.Codigo == "081";
            identificarCerca = somenteVisivel && identificarCerca;
            porTracado = somenteVisivel && oficiais != null && porTracado;
            if (porTracado) LeituraTracadoPernambuco.ConfigurarRede(desenho, regras.Leitura);
            List<TextoLido> conferidos = somenteVisivel
                ? LeituraPernambuco.Preparar(bruto, desenho, regras, oficiais, oficiais != null, identificarCerca, porTracado) : null;
            var porHandleConferido = (conferidos ?? new List<TextoLido>()).ToLookup(t => t.T.Handle, StringComparer.OrdinalIgnoreCase);
            var obra = new Obra { LeituraCadSuite = true, LeituraCombinada = oficiais != null, LeituraPorTracado = porTracado,
                IdentificarCerca = identificarCerca, Desenho = bruto.Arquivo, Nome = LeitorProjeto.NomeDaObra(bruto.Arquivo),
                Projeto = regras.Codigo, NomeRegras = regras.Nome, Associacoes = associacoes ?? new JObj() };
            var alturas = desenho.Textos.Where(t => t.Altura > 0).Select(t => t.Altura).OrderBy(h => h).ToList();
            if (alturas.Count > 0) obra.AlturaTexto = alturas[alturas.Count / 2];
            var usados = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var textos = desenho.Textos.Where(t => t.Tipo == "TEXT" || t.Tipo == "MTEXT")
                .ToLookup(t => t.Handle, StringComparer.OrdinalIgnoreCase);
            var idsOriginais = new Dictionary<string, List<Poste>>(StringComparer.OrdinalIgnoreCase);
            var grupos = bruto.Entidades.Where(e => Campo(e, "GUID").Length > 0 && !textos[e.Handle].Any(t => t.CercaIdentificada))
                .GroupBy(e => Campo(e, "GUID"), StringComparer.OrdinalIgnoreCase).ToList();
            var reservados = new HashSet<string>(desenho.Textos.Select(t => Limpo(t.Texto)).Where(EhNumeroPoste)
                .Concat(grupos.SelectMany(g => g.Where(PostesCopiadosCadSuite.EhSimbolo)).Select(e => Campo(e, "ID"))), StringComparer.OrdinalIgnoreCase);
            var pendentes = new List<TextoIgnorado>();
            var ocultos = new HashSet<string>(bruto.Entidades.Where(e => e.Invisivel).Select(e => e.Handle), StringComparer.OrdinalIgnoreCase);
            var linhasVisiveis = desenho.Linhas.Where(l => !ocultos.Contains(l.Handle)).ToList();
            var blocosVisiveis = somenteVisivel ? bruto.Entidades.Where(e => !e.Invisivel && e.Tipo == "INSERT" &&
                (PostesCopiadosCadSuite.EhSimbolo(e) || regras.Leitura.EhBlocoPoste(e.Bloco, e.Layer))).ToList() : new List<EntidadeBruta>();
            foreach (var grupo in grupos.Where(g => g.Any(PostesCopiadosCadSuite.EhSimbolo)))
            {
                var partes = PostesCopiadosCadSuite.Separar(grupo.ToList(), textos, linhasVisiveis, regras.Leitura, obra.AlturaTexto, pendentes);
                if (partes.Count > 1)
                    usados.UnionWith(grupo.Where(e => e.Pontos.Count >= 2 && Campo(e, "ELEMENTO") != "VAO").Select(e => e.Handle));
                foreach (var parte in partes)
                {
                    EntidadeBruta bloco = parte.FirstOrDefault(e => e.Tipo == "INSERT" && Campo(e, "PAPEL") == "POSTE");
                    EntidadeBruta fonte = bloco ?? parte.First(PostesCopiadosCadSuite.EhSimbolo);
                    string idOriginal = Campo(fonte, "ID");
                    string idVisivel = AnotacoesVisiveis(parte.Where(e => Campo(e, "PAPEL") == "PONTO" ||
                        Campo(e, "PAPEL") == "ANOTACAO"), textos).Select(t => Limpo(t.Texto)).FirstOrDefault(EhNumeroPoste);
                    PosteDesenho identificado = desenho.Postes.FirstOrDefault(p => p.Handle == fonte.Handle);
                    string id = idVisivel ?? (identificado == null ? null : identificado.NomePonto) ?? idOriginal;
                    string idLido = id;
                    if (id.Length == 0 && partes.Count > 1) id = MapaManual.ProximoNumero(reservados, "P");
                    string operacao = Campo(fonte, "OPERACAO");
                    if (id.Length == 0 || (Operacao(operacao) == null && operacao != "SUBSTITUINDO")) continue;
                    if (obra.PostePorNumero(id) != null)
                    {
                        if (partes.Count == 1)
                        {
                            obra.PostePorNumero(id).MensagensFixas.Add("CADSUITE: ID de poste repetido; confira o grupo " + grupo.Key + ".");
                            continue;
                        }
                        id = MapaManual.ProximoNumero(reservados, "P");
                    }
                    reservados.Add(id);
                    bool apenasVisivel = somenteVisivel || partes.Count > 1;
                    var raiz = new Poste { Numero = id, X = fonte.X, Y = fonte.Y, Handle = fonte.Handle,
                        Placa = apenasVisivel ? null : Campo(fonte, "BARRAMENTO"), Bloco = Campo(fonte, "BLOCO") };
                    raiz.OutrosHandles.AddRange(parte.Where(e => e != fonte && e.Tipo == "INSERT").Select(e => e.Handle));
                    if (bloco == null) raiz.MensagensFixas.Add("CADSUITE: posição recuperada pelo círculo do poste.");
                    if (partes.Count > 1) raiz.MensagensFixas.Add("CADSUITE: poste separado de uma cópia com o mesmo GUID. Confira o número e as anotações pela guia.");
                    if (id == idLido && id != idOriginal)
                        raiz.MensagensFixas.Add("CADSUITE: prevaleceu a identificação visível " + id + " sobre " + idOriginal + ".");
                    if (idOriginal.Length > 0)
                    {
                        List<Poste> originais;
                        if (!idsOriginais.TryGetValue(idOriginal, out originais)) idsOriginais.Add(idOriginal, originais = new List<Poste>());
                        originais.Add(raiz);
                    }
                    obra.Postes.Add(raiz);
                    CarregarPoste(obra, raiz, fonte, parte, textos, apenasVisivel, porHandleConferido, blocosVisiveis);
                    usados.UnionWith(parte.Select(e => e.Handle));
                }
            }
            usados.UnionWith(pendentes.Select(p => p.Handle));
            int numeroVao = 0;
            foreach (var grupo in grupos)
            {
                EntidadeBruta e = grupo.FirstOrDefault(x => Campo(x, "PAPEL") == "CABO" && Campo(x, "ELEMENTO") == "VAO" && x.Pontos.Count >= 2);
                if (e == null) continue;
                string numeroRaiz = "V" + ++numeroVao;
                string opGravada = Operacao(Campo(e, "OPERACAO"));
                string op = OperacaoDaLayer(e.Layer) ?? opGravada;
                string tipo = Campo(e, "REDE").ToUpperInvariant();
                string layer = (e.Layer ?? "").ToUpperInvariant();
                if (layer.Contains("REDE_MT")) tipo = "MT";
                else if (layer.Contains("REDE_BT")) tipo = "BT";
                string ativo = Campo(e, "CABO"), retirado = Campo(e, "CABO_REMOVER");
                double? metros = Metragem(e, "METRAGEM"), metrosR = Metragem(e, "METRAGEM_REMOVER");
                string ativoGravado = (op == "R" || op == "*R") && retirado.Length > 0 ? retirado : ativo;
                var visiveis = AnotacoesVisiveis(grupo, textos);
                TextoDesenho rotulo = visiveis.Where(t => !Construtor.EhComprimento(t.Texto) && !string.IsNullOrEmpty(Anotacoes.LerCabo(t.Texto).Codigo))
                    .OrderBy(t => OperacaoDaLayer(t.Layer) == op ? 0 : OperacaoDaLayer(t.Layer) == null ? 1 : 2)
                    .ThenBy(t => Limpo(MapaManual.SemMetragem(t.Texto)) == Limpo(ativoGravado) ? 0 : 1).FirstOrDefault();
                if (somenteVisivel)
                {
                    var rotulos = visiveis.Where(t => LeituraPernambuco.EhAnotacao(t.Texto) && !Construtor.EhComprimento(t.Texto) &&
                        !string.IsNullOrEmpty(Anotacoes.LerCabo(t.Texto).Codigo) && (Anotacoes.EhNotacao(t.Texto) ||
                        porHandleConferido[t.Handle].Any(l => l.T.Parte == t.Parte && l.R.Entidade == "CABO"))).ToList();
                    if (rotulos.Count == 0 || (tipo != "MT" && tipo != "BT")) continue;
                    var geometriaNota = grupo.Where(x => x != e && !x.Invisivel && x.Pontos.Count >= 2).ToList();
                    var marcas = NotaCompleta.Operacoes(new DesenhoBruto { Entidades = geometriaNota }, visiveis,
                        LeituraPernambuco.PosicoesDasLinhas(visiveis));
                    var rotulosComOperacao = rotulos.Select(t =>
                    {
                        TextoLido confirmado = porHandleConferido[t.Handle].FirstOrDefault(l => l.T.Parte == t.Parte && l.R.Entidade == "CABO");
                        string anterior = OperacaoDaLayer(t.Layer) ?? op;
                        // Em um grupo CADSUITE a guia remanescente permite distinguir ausência de marca de um rótulo sem geometria disponível.
                        string marca;
                        marcas.TryGetValue(t, out marca);
                        if (marca == null && confirmado != null)
                            marca = confirmado.MarcaOperacao;
                        string aviso;
                        string operacao = OperacaoDoVao(anterior, marca, NotaComPadraoGrafico(e, geometriaNota), out aviso);
                        return new { Texto = t, Confirmado = confirmado, Operacao = operacao, Aviso = aviso, Marca = marca };
                    }).Where(x => x.Operacao != null).ToList();
                    var comprimentos = ComprimentosDosRotulos(visiveis, rotulosComOperacao.Select(x => x.Texto).ToList());
                    var vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    int parte = 0;
                    foreach (var rotulado in rotulosComOperacao)
                    {
                        TextoDesenho t = rotulado.Texto;
                        string operacao = rotulado.Operacao;
                        string rotuloVisivel = MapaManual.SemMetragem(t.Texto);
                        double? metragem = MapaManual.MetrosDoTexto(t.Texto) ?? comprimentos(t);
                        if (!metragem.HasValue && rotulado.Confirmado != null)
                            metragem = Anotacoes.LerCabo(rotulado.Confirmado.R.Ativo).Comprimento;
                        if (!vistos.Add(operacao + "|" + Limpo(rotuloVisivel) + "|" + metragem) && rotulado.Marca != "R") continue;
                        LinhaCabo(obra, e, tipo, rotuloVisivel, operacao, metragem, parte++, idsOriginais, numeroRaiz);
                        Vao v = obra.Vaos.Last();
                        v.TextoHandle = t.Handle; v.ParteTexto = t.Parte; v.TextoX = t.X; v.TextoY = t.Y;
                        v.TextoLayer = t.Layer; v.TextoOriginal = t.Texto;
                        v.MarcaOperacao = rotulado.Marca;
                        if (rotulado.Aviso != null) v.MensagensFixas.Add(rotulado.Aviso);
                        string gravado = operacao.TrimStart('*') == "R" && retirado.Length > 0 ? retirado : ativo;
                        double? metragemGravada = operacao.TrimStart('*') == "R" ? metrosR ?? metros : metros;
                        if ((opGravada != null && opGravada != operacao) || (gravado.Length > 0 && Limpo(gravado) != Limpo(rotuloVisivel)) ||
                            (metragem.HasValue && metragemGravada.HasValue && Math.Abs(metragem.Value - metragemGravada.Value) > 0.01))
                            v.MensagensFixas.Add("CADSUITE: prevaleceu a anotação ou layer visível (código, operação ou metragem).");
                        if (!metragem.HasValue) v.MensagensFixas.Add("Conferir a metragem: não há comprimento indicado na nota visível.");
                    }
                    if (parte > 0) usados.UnionWith(grupo.Select(x => x.Handle));
                    continue;
                }
                bool divergente = op != opGravada;
                if (rotulo != null)
                {
                    string codigo = MapaManual.SemMetragem(rotulo.Texto);
                    string opVisivel = OperacaoDaLayer(rotulo.Layer);
                    if (opVisivel != null && opVisivel != op) { op = opVisivel; divergente = true; }
                    if (Limpo(codigo) != Limpo(ativoGravado)) divergente = true;
                    if (op == "R" || op == "*R") retirado = codigo;
                    else ativo = codigo;
                }
                if (op == null || (tipo != "MT" && tipo != "BT") || (ativo.Length == 0 && retirado.Length == 0)) continue;
                double? indicado = (rotulo == null ? null : MapaManual.MetrosDoTexto(rotulo.Texto)) ?? MapaManual.MetrosAnotados(
                    visiveis.Where(t => Construtor.EhComprimento(t.Texto) && (OperacaoDaLayer(t.Layer) ?? op) == op), null);
                double? daFicha = (op == "R" || op == "*R") ? metrosR ?? metros : metros;
                if (indicado.HasValue && daFicha.HasValue && Math.Abs(indicado.Value - daFicha.Value) > 0.01) divergente = true;
                int primeiro = obra.Vaos.Count;
                if (op == "R" || op == "*R") LinhaCabo(obra, e, tipo, retirado.Length > 0 ? retirado : ativo, op, indicado ?? daFicha, 0, idsOriginais);
                else
                {
                    LinhaCabo(obra, e, tipo, ativo, op, indicado ?? daFicha, 0, idsOriginais);
                    if (op == "I" || op == "*I")
                    {
                        TextoDesenho removendo = visiveis.FirstOrDefault(t => (OperacaoDaLayer(t.Layer) ?? "").TrimStart('*') == "R" &&
                            !Construtor.EhComprimento(t.Texto) && !string.IsNullOrEmpty(Anotacoes.LerCabo(t.Texto).Codigo));
                        string codigo = removendo == null ? retirado : MapaManual.SemMetragem(removendo.Texto);
                        string opRemocao = removendo == null ? "R" : OperacaoDaLayer(removendo.Layer);
                        LinhaCabo(obra, e, tipo, codigo, opRemocao,
                            (removendo == null ? null : MapaManual.MetrosDoTexto(removendo.Texto)) ?? metrosR, 1, idsOriginais);
                    }
                }
                foreach (Vao v in obra.Vaos.Skip(primeiro))
                    if (divergente) v.MensagensFixas.Add("CADSUITE: prevaleceu a anotação ou layer visível (código, operação ou metragem).");
                usados.UnionWith(grupo.Select(x => x.Handle));
            }

            Complementar(obra, desenho, regras, usados, conferidos);
            obra.Ignorados.AddRange(pendentes);
            if (porTracado) LeituraTracadoPernambuco.Conferir(obra, bruto, desenho);
            if (somenteVisivel) LeituraPernambuco.Consolidar(obra, regras);
            else Construtor.Recalcular(obra, regras);
            return obra;
        }

        private static void Complementar(Obra obra, Desenho desenho, RegrasProjeto regras, HashSet<string> usados, List<TextoLido> conferidos)
        {
            var resto = new Desenho { Arquivo = desenho.Arquivo,
                Postes = desenho.Postes.Where(p => !usados.Contains(p.Handle)).ToList(),
                Textos = desenho.Textos.Where(t => !usados.Contains(t.Handle)).ToList(),
                Linhas = desenho.Linhas.Where(l => !usados.Contains(l.Handle)).ToList() };
            var anchors = obra.Postes.Where(p => p.IrmaoDe == null).ToDictionary(p => p.Handle, StringComparer.OrdinalIgnoreCase);
            resto.Postes.AddRange(anchors.Values.Select(p => new PosteDesenho { Handle = p.Handle, Bloco = p.Bloco, X = p.X, Y = p.Y, AncoraCadSuite = true, NomePonto = p.Numero }));
            Obra fallback = LeitorProjeto.Ler(resto, regras, obra.Associacoes,
                conferidos == null ? null : conferidos.Where(t => !usados.Contains(t.T.Handle)).ToList());
            var numeros = new Dictionary<string, Poste>();
            foreach (Poste p in fallback.Postes.Where(x => x.IrmaoDe == null))
            {
                Poste existente;
                if (!anchors.TryGetValue(p.Handle ?? "", out existente))
                    existente = p.OutrosHandles.Where(anchors.ContainsKey).Select(h => anchors[h]).FirstOrDefault();
                if (existente != null)
                {
                    numeros[p.Numero] = existente;
                    continue;
                }
                numeros[p.Numero] = p;
            }
            var reservados = new HashSet<string>(obra.Postes.Select(p => p.Numero), StringComparer.OrdinalIgnoreCase);
            foreach (Poste p in fallback.Postes)
            {
                string numeroOriginal = p.Numero;
                Poste raiz = numeros[p.IrmaoDe ?? p.Numero];
                if (raiz != p && !p.TemAnotacao) continue;
                if (raiz != p && obra.Postes.Any(x => (x.IrmaoDe ?? x.Numero) == raiz.Numero &&
                    x.Operacao == p.Operacao && string.Equals(x.AtivoLido, p.AtivoLido, StringComparison.OrdinalIgnoreCase))) continue;
                p.Numero = obra.RevisaoEmPontos && p == raiz && !reservados.Contains(p.Numero)
                    ? p.Numero : MapaManual.ProximoNumero(reservados, "P");
                reservados.Add(p.Numero);
                if (p != raiz) p.IrmaoDe = raiz.Numero;
                if (!numeros.ContainsKey(numeroOriginal)) numeros[numeroOriginal] = raiz;
                obra.Postes.Add(p);
            }
            foreach (Vao v in fallback.Vaos)
            {
                Poste a, b;
                v.PosteA = v.PosteA != null && numeros.TryGetValue(v.PosteA, out a) ? a.Numero : null;
                v.PosteB = v.PosteB != null && numeros.TryGetValue(v.PosteB, out b) ? b.Numero : null;
            }
            int primeiroVao = Construtor.Proximo(obra.Vaos.Cast<Elemento>(), 'V');
            var vaos = fallback.Vaos.Select((v, i) => new { Vao = v, Novo = "V" + (primeiroVao + i) })
                .ToDictionary(x => x.Vao.Numero, x => x.Novo);
            foreach (Vao v in fallback.Vaos)
            {
                v.Numero = vaos[v.Numero];
                if (v.IrmaoDe != null && vaos.ContainsKey(v.IrmaoDe)) v.IrmaoDe = vaos[v.IrmaoDe];
                obra.Vaos.Add(v);
            }
            obra.Avulsos.AddRange(fallback.Avulsos);
            obra.Ignorados.AddRange(fallback.Ignorados);
            obra.RedesSemPoste = fallback.RedesSemPoste;
        }
    }
}
