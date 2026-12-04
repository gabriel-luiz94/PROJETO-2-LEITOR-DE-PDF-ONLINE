using System;
using System.Collections.Generic;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    /// <summary>Rede usada na conferência e na entrega. Os campos manuais entram no mesmo vinculador dos elementos lidos.</summary>
    internal sealed class RedeRevisao
    {
        internal sealed class Ponta
        {
            public Vao Cabo;
            public bool A;
            public string Chave { get { return Cabo.Numero + (A ? ":A" : ":B"); } }
            public string Poste { get { return A ? Cabo.PosteA : Cabo.PosteB; } }
            public Vinculo Vinculo { get { return A ? Cabo.VinculoA : Cabo.VinculoB; } }
        }

        public readonly Obra Rede = new Obra();
        public readonly Dictionary<string, string> Nomes = new Dictionary<string, string>();
        public readonly Dictionary<string, int> LinhasPostes = new Dictionary<string, int>();
        private readonly Dictionary<string, int> _linhasCabos = new Dictionary<string, int>();
        private readonly Dictionary<string, string> _origens = new Dictionary<string, string>();

        private static string Identidade(Elemento e, string geometria)
        {
            if (!string.IsNullOrEmpty(e.TextoHandle))
                return geometria + ":" + e.TextoHandle + ":" + e.ParteTexto;
            return geometria + ":" + e.Numero;
        }

        public RedeRevisao(Obra obra, RegrasProjeto regras)
        {
            Rede.Projeto = obra.Projeto;
            Rede.LeituraCadSuite = true; // estruturas existentes podem ancorar pontas
            List<Elemento> cabos, outros;
            ObraArquivo.ElementosDasLinhas(obra, out cabos, out outros);
            var idsPostes = obra.Postes.ToDictionary(p => p.Numero, p => "p:" + Identidade(p, p.Handle));
            int linhaPoste = outros.Count;
            for (int i = 0; i < outros.Count; i++)
                if (outros[i] is Poste) LinhasPostes[idsPostes[outros[i].Numero]] = i;
            foreach (Poste p in obra.Postes.Where(p => !p.Excluido || p.IrmaoDe == null))
            {
                string id = idsPostes[p.Numero], raiz;
                idsPostes.TryGetValue(p.IrmaoDe ?? p.Numero, out raiz);
                Rede.Postes.Add(new Poste { Numero = id, IrmaoDe = id == raiz ? null : raiz, Handle = p.Handle,
                    X = p.X, Y = p.Y, AtivoLido = p.AtivoLido, Lido = p.Lido, Operacao = p.Operacao,
                    Congelada = p.Congelada, Comentario = p.Comentario, Excluido = p.Excluido });
                Nomes[id] = p.Numero;
                _origens[id] = p.IrmaoDe ?? p.Numero;
            }
            foreach (PontoMapa p in obra.PontosMapa)
            {
                var linhas = MapaManual.LinhasDoPonto(p).OfType<JObj>().Skip(1).ToList();
                string raiz = "m:" + p.Numero;
                if (linhas.Count > 0) linhaPoste++; // linha de título @nome
                for (int i = 0; i < linhas.Count; i++)
                {
                    JObj l = linhas[i];
                    string ativo = l.Str("ativo"), op = l.Str("operacao");
                    string id = raiz + ":" + i + ":" + ativo;
                    Rede.Postes.Add(new Poste { Numero = id, IrmaoDe = raiz, Handle = p.Handle, X = p.X, Y = p.Y,
                        AtivoLido = ativo, Lido = Anotacoes.LerPoste(ativo), Operacao = op, Congelada = op == "F" });
                    LinhasPostes[id] = linhaPoste++;
                }
                Rede.Postes.Add(new Poste { Numero = raiz, Handle = p.Handle, X = p.X, Y = p.Y });
                Nomes[raiz] = p.NomeFinal;
                _origens[raiz] = p.Numero;
            }
            var raizes = Rede.Postes.Where(p => p.IrmaoDe == null && !string.IsNullOrEmpty(p.Handle)).ToList();
            double tolerancia = Math.Max(0.01, regras.Leitura.TolPosteAlturas * obra.AlturaTexto);
            for (int i = 0; i < cabos.Count; i++)
            {
                Vao v = cabos[i] as Vao;
                if (v == null) continue;
                string id = "v:" + Identidade(v, v.LinhaHandle), a, b;
                idsPostes.TryGetValue(v.PosteA ?? "", out a);
                idsPostes.TryGetValue(v.PosteB ?? "", out b);
                var novo = new Vao { Numero = id, Pontos = v.Pontos, PosteA = a, PosteB = b, AtivoLido = v.Ativo,
                    Operacao = v.Operacao, Cabo = v.Cabo, Comentario = v.Comentario, Congelada = v.Congelada,
                    Tipo = v.Tipo, VinculoA = CopiarVinculo(v.VinculoA, idsPostes), VinculoB = CopiarVinculo(v.VinculoB, idsPostes) };
                IncluirCabo(obra, novo, i, raizes, tolerancia, v.Numero, v.Numero);
            }
            int linhaCabo = cabos.Count;
            foreach (CaboMapa c in obra.CabosMapa)
            {
                int i = 0;
                foreach (JObj l in MapaManual.LinhasDoCabo(c).OfType<JObj>())
                {
                    string ativo = l.Str("ativo"), op = l.Str("operacao");
                    var v = new Vao { Numero = "c:" + c.Numero + ":" + i++ + ":" + MapaManual.SemMetragem(ativo),
                        Pontos = c.Pontos, AtivoLido = ativo, Cabo = Anotacoes.LerCabo(ativo), Operacao = op, Congelada = op == "F", Tipo = c.Tipo };
                    IncluirCabo(obra, v, linhaCabo++, raizes, tolerancia, c.Numero, c.Numero + " · " + i);
                }
            }
            Vinculador.Vincular(Rede, regras, true);
        }

        private static Vinculo CopiarVinculo(Vinculo v, Dictionary<string, string> ids)
        {
            string poste;
            if (v == null || !v.Manual || !ids.TryGetValue(v.Poste ?? "", out poste)) return null;
            return new Vinculo { Poste = poste, K = v.K, Estrutura = v.Estrutura, Manual = true };
        }

        private void IncluirCabo(Obra obra, Vao v, int linha, List<Poste> raizes, double tolerancia, string origem, string nome)
        {
            if (v.Pontos.Count >= 2)
            {
                v.PosteA = v.PosteA ?? Perto(v.Pontos[0], raizes, v.PosteB, tolerancia);
                v.PosteB = v.PosteB ?? Perto(v.Pontos[v.Pontos.Count - 1], raizes, v.PosteA, tolerancia);
            }
            v.RevisaoVinculos = true;
            Aplicar(obra.AjustesVinculo.Obj(v.Numero + ":A"), v, true);
            Aplicar(obra.AjustesVinculo.Obj(v.Numero + ":B"), v, false);
            Rede.Vaos.Add(v);
            _linhasCabos[v.Numero] = linha;
            _origens[v.Numero] = origem;
            Nomes[v.Numero] = nome;
        }

        private static string Perto(Ponto q, List<Poste> postes, string excluir, double tolerancia)
        {
            var candidatos = postes.Where(p => p.Numero != excluir)
                .Select(p => new { p.Numero, D = p.Ponto.Dist(q) }).Where(x => x.D <= tolerancia).OrderBy(x => x.D).Take(2).ToList();
            return candidatos.Count == 0 || (candidatos.Count == 2 && Math.Abs(candidatos[0].D - candidatos[1].D) < 1e-6)
                ? null : candidatos[0].Numero;
        }

        private void Aplicar(JObj ajuste, Vao v, bool a)
        {
            if (ajuste == null) return;
            string poste = ajuste.Str("poste");
            if (poste != null && Rede.PostePorNumero(poste) == null) return;
            Poste p = Rede.PostePorNumero(ajuste.Str("linha"));
            int k = (int)(ajuste.Num("k") ?? -1);
            Vinculo vinculo = null;
            if (p != null && !p.Excluido && !p.Comentario && (!p.Congelada || p.Operacao == "F") &&
                RegrasVinculo.ParticipaVinculo(p.Operacao) && (p.IrmaoDe ?? p.Numero) == poste && k >= 0 && k < p.Lido.Estruturas.Count &&
                p.Lido.Estruturas[k].Nome == ajuste.Str("codigo"))
                vinculo = new Vinculo { Poste = p.Numero, K = k, Estrutura = p.Lido.Estruturas[k].Nome, Manual = true };
            v.TopologiaRevisada = true;
            if (a) { v.PosteA = poste; v.VinculoA = vinculo; v.SemEstruturaA = vinculo == null; }
            else { v.PosteB = poste; v.VinculoB = vinculo; v.SemEstruturaB = vinculo == null; }
        }

        public IEnumerable<Ponta> Pontas(string item, bool poste)
        {
            foreach (Vao v in Rede.Vaos)
            {
                string a, b;
                if (poste ? _origens.TryGetValue(v.PosteA ?? "", out a) && a == item : _origens[v.Numero] == item)
                    yield return new Ponta { Cabo = v, A = true };
                if (poste ? _origens.TryGetValue(v.PosteB ?? "", out b) && b == item : _origens[v.Numero] == item)
                    yield return new Ponta { Cabo = v, A = false };
            }
        }

        private int? LinhaDoPonto(string id)
        {
            int i;
            if (id != null && LinhasPostes.TryGetValue(id, out i)) return i;
            foreach (Poste p in Rede.Postes.Where(p => id != null && p.IrmaoDe == id))
                if (LinhasPostes.TryGetValue(p.Numero, out i)) return i;
            return null;
        }

        public void Escrever(List<object> cabos)
        {
            foreach (Vao v in Rede.Vaos)
            {
                var linha = (JObj)cabos[_linhasCabos[v.Numero]];
                var pontas = new[] { LinhaDoPonto(v.PosteA), LinhaDoPonto(v.PosteB) }.Where(i => i.HasValue)
                    .Select(i => (object)i.Value).Distinct().ToList();
                var estruturas = v.Vinculos.Where(x => LinhasPostes.ContainsKey(x.Poste))
                    .Select(x => (object)ObraArquivo.IdUnidade(LinhasPostes[x.Poste], x.K)).ToList();
                linha.Remove("vinculoPostes");
                linha.Remove("vinculoEstruturas");
                linha.Remove("vinculoOrigem");
                if (v.TopologiaRevisada) linha.Set("_mapaTopologia", true);
                if (pontas.Count > 0 || v.TopologiaRevisada) linha.Set("vinculoPostes", pontas);
                if (v.ParticipaVinculo || v.Vinculos.Any()) linha.Set("vinculoEstruturas", estruturas);
                if (v.Vinculos.Any(x => x.Manual)) linha.Set("vinculoOrigem", "manual");
            }
        }
    }
}
