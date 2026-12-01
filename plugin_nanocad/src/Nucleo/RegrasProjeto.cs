// Nucleo/RegrasProjeto.cs — as regras de um projeto (leitor: processamento + classificação; vínculo) e as opções de geometria.
// As regras são DADOS do projeto principal (data/*.json), embutidos na DLL na compilação — uma só fonte de regras.
// Também podem vir de uma pasta "regras\<codigo>\" ao lado da DLL (exportadas da aplicação), que tem prioridade.
using System;
using System.Collections.Generic;
using System.Linq;

namespace OrcamentoNanoCAD.Nucleo
{
    public class RegrasProjeto
    {
        public string Codigo = "";
        public string Nome = "";
        public string Origem = "";              // "embutida" ou a pasta de onde veio
        public List<JObj> Processamento = new List<JObj>();
        public List<JObj> Classificacao = new List<JObj>();
        public RegrasVinculo Vinculo = new RegrasVinculo();
        public string Versao;                   // impressão digital das regras na aplicação (só quando vêm dela)
        public bool DaAplicacao;                // baixadas da aplicação (atualizam sozinhas quando ela muda)

        // onde estão rede, postes e guias no desenho (padrão = Pernambuco, como services/dxf_geometria.py); editável por projeto
        public ConfigLeitura Leitura = new ConfigLeitura();
        public bool LeituraDaAplicacao;         // TASK-015: a configuração de leitura veio da aplicação (vale em qualquer computador)

        public override string ToString() { return Nome; }

        public static List<JObj> ListaDeRegras(string json)
        {
            if (string.IsNullOrEmpty(json)) return new List<JObj>();
            object v = Json.Ler(json);
            List<object> l = v as List<object>;
            if (l == null && v is JObj) l = ((JObj)v).Lista("regras");
            return l == null ? new List<JObj>() : l.OfType<JObj>().ToList();
        }

        public static RegrasProjeto Montar(string codigo, string nome, string origem, string procJson, string clsJson, string vincJson)
        {
            RegrasProjeto r = new RegrasProjeto();
            r.Codigo = codigo;
            r.Nome = nome;
            r.Origem = origem;
            r.Processamento = ListaDeRegras(procJson);
            r.Classificacao = ListaDeRegras(clsJson);
            r.Vinculo = RegrasVinculo.De(string.IsNullOrEmpty(vincJson) ? null : Json.Ler(vincJson) as JObj);
            return r;
        }

        public static RegrasProjeto MontarDeObjetos(string codigo, string nome, string origem, List<JObj> proc, List<JObj> cls, JObj vinc)
        {
            RegrasProjeto r = new RegrasProjeto();
            r.Codigo = codigo;
            r.Nome = nome;
            r.Origem = origem;
            r.Processamento = proc ?? new List<JObj>();
            r.Classificacao = cls ?? new List<JObj>();
            r.Vinculo = RegrasVinculo.De(vinc);
            return r;
        }

        /// <summary>Layer que representa a operação (tirada das próprias regras: "layer_em: [01_REMOVER] → operacao R").</summary>
        public string LayerDaOperacao(string operacao)
        {
            string op = (operacao ?? "").Trim().ToUpperInvariant();
            return OperacoesPorLayer().Where(x => x.Value == op).Select(x => x.Key).FirstOrDefault();
        }

        /// <summary>Operação de cada layer pelas regras de fase 3 "layer_em → operacao". TASK-269: também os padrões com curinga ("*INSTALANDO*"):
        /// a consulta procura o nome exato e, se não achar, o primeiro padrão na ordem das regras (por isso "*INSTALANDO*_LV" vem antes de "*INSTALANDO*").
        /// A lista (e LayerDaOperacao) só tem os nomes exatos — a layer para onde o plugin MOVE uma nota precisa ser um nome de verdade.</summary>
        public MapaDeLayers OperacoesPorLayer()
        {
            var mapa = new MapaDeLayers();
            List<string> operacoes = Operacoes();
            foreach (JObj r in Processamento.OrderBy(x => x.Num("ordem") ?? 0))
            {
                string op = r.Str("operacao");
                if (!r.Bool("ativa",true) || (r.Num("fase") ?? 3) != 3 || !operacoes.Contains(op) ||
                    !string.IsNullOrEmpty(r.Str("texto_regex")) || !string.IsNullOrEmpty(r.Str("ativo_regex")) || r.Obj("vizinhanca") != null ||
                    new[] { "cor_em","cor_nao_em","cor_hex_em","cor_hex_nao_em" }.Any(k => Json.ListaDeTextos(r[k]).Count > 0)) continue;
                foreach (string layer in Json.ListaDeTextos(r["layer_em"]))
                {
                    if (string.IsNullOrEmpty(layer)) continue;
                    if (MotorLeitor.TemCuringa(layer)) mapa.AdicionarPadrao(layer, op);
                    else if (!mapa.TemExato(layer)) mapa.Add(layer, op);
                }
            }
            return mapa;
        }

        /// <summary>Operações que o pop-up oferece (as das regras + as padrão).</summary>
        public List<string> Operacoes()
        {
            List<string> ops = new List<string> { "I", "R", "M", "*I", "*R", "*M" };
            return ops;
        }
    }

    /// <summary>Lista de regras disponíveis. `lerRecurso(nome)` devolve o texto de um recurso embutido (ou null).</summary>
    public static class CatalogoRegras
    {
        public class Fonte
        {
            public string Codigo, Nome, Processamento, Classificacao, Vinculacao;
            public Fonte(string codigo, string nome, string proc, string cls, string vinc)
            {
                Codigo = codigo; Nome = nome; Processamento = proc; Classificacao = cls; Vinculacao = vinc;
            }
        }

        // recursos embutidos (LogicalName no .csproj / build_nanocad5.bat) — os arquivos são os de ../data do projeto principal
        public const string Paraiba = "027";

        public static readonly Fonte[] Embutidas = {
            new Fonte("081", "Pernambuco (081) — Leitor", "regras.081.processamento.json", "regras.081.classificacao.json", "regras.081.vinculacao.json"),
            new Fonte(Paraiba, "Paraíba (027) — Leitor de fábrica", "regras.padrao.processamento.json", "regras.padrao.classificacao.json", null),
            new Fonte("", "Padrão (genérico)", "regras.padrao.processamento.json", "regras.padrao.classificacao.json", null),
        };

        /// <summary>Resolve somente pacotes do projeto pedido. A base embutida de 027 é a usada no seed do OrçaCore.</summary>
        public static RegrasProjeto Resolver(string codigo, RegrasProjeto escolhidas, Func<string, RegrasProjeto> baixar,
            Func<IEnumerable<RegrasProjeto>> disponiveis)
        {
            bool mesmaEscolha = escolhidas != null && escolhidas.Codigo == codigo;
            if (mesmaEscolha && !escolhidas.DaAplicacao && (codigo != Paraiba || escolhidas.Origem != "embutida"))
                return escolhidas;

            if (baixar != null && !string.IsNullOrEmpty(codigo))
            {
                RegrasProjeto remotas = baixar(codigo);
                if (remotas != null && remotas.Codigo == codigo) return remotas;
            }

            if (mesmaEscolha && escolhidas.DaAplicacao && TemRegrasBaixadas(escolhidas)) return escolhidas;
            return disponiveis().FirstOrDefault(r => r.Codigo == codigo && (!r.DaAplicacao || TemRegrasBaixadas(r)));
        }

        private static bool TemRegrasBaixadas(RegrasProjeto regras)
        {
            return !string.IsNullOrEmpty(regras.Versao) || regras.Processamento.Count > 0 || regras.Classificacao.Count > 0;
        }

        public static List<RegrasProjeto> Carregar(Func<string, string> lerRecurso, IEnumerable<RegrasProjeto> externas)
        {
            List<RegrasProjeto> lista = new List<RegrasProjeto>();
            if (externas != null) lista.AddRange(externas);
            foreach (Fonte f in Embutidas)
            {
                if (lista.Any(r => r.Codigo == f.Codigo && f.Codigo != "")) continue;
                string proc = lerRecurso(f.Processamento);
                if (proc == null) continue;
                lista.Add(RegrasProjeto.Montar(f.Codigo, f.Nome, "embutida", proc, lerRecurso(f.Classificacao), f.Vinculacao == null ? null : lerRecurso(f.Vinculacao)));
            }
            return lista;
        }
    }

    /// <summary>TASK-269: layer → operação com nomes exatos e padrões com curinga (ver RegrasProjeto.OperacoesPorLayer).
    /// TryGetValue/ContainsKey/indexador olham o exato e depois os padrões; enumerar, Keys, Values e Count só os exatos.</summary>
    public class MapaDeLayers : IDictionary<string, string>
    {
        private readonly Dictionary<string, string> _exatos = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly List<KeyValuePair<string, string>> _padroes = new List<KeyValuePair<string, string>>();

        public void AdicionarPadrao(string padrao, string operacao)
        {
            if (!_padroes.Any(p => string.Equals(p.Key, padrao, StringComparison.OrdinalIgnoreCase))) _padroes.Add(new KeyValuePair<string, string>(padrao, operacao));
        }

        public bool TemExato(string layer) { return _exatos.ContainsKey(layer ?? ""); }

        public IList<KeyValuePair<string, string>> Padroes { get { return _padroes.AsReadOnly(); } }

        public bool TryGetValue(string key, out string value)
        {
            string l = (key ?? "").Trim();
            if (_exatos.TryGetValue(l, out value)) return true;
            foreach (var p in _padroes)
                if (MotorLeitor.Curinga(p.Key).IsMatch(l)) { value = p.Value; return true; }
            value = null;
            return false;
        }

        public bool ContainsKey(string key) { string v; return TryGetValue(key, out v); }

        public string this[string key]
        {
            get { string v; if (TryGetValue(key, out v)) return v; throw new KeyNotFoundException(key); }
            set { _exatos[key] = value; }
        }

        public void Add(string key, string value) { _exatos.Add(key, value); }
        public bool Remove(string key) { return _exatos.Remove(key); }
        public ICollection<string> Keys { get { return _exatos.Keys; } }
        public ICollection<string> Values { get { return _exatos.Values; } }
        public int Count { get { return _exatos.Count; } }
        public bool IsReadOnly { get { return false; } }
        public void Add(KeyValuePair<string, string> item) { _exatos.Add(item.Key, item.Value); }
        public void Clear() { _exatos.Clear(); _padroes.Clear(); }
        public bool Contains(KeyValuePair<string, string> item) { string v; return TryGetValue(item.Key, out v) && v == item.Value; }
        public void CopyTo(KeyValuePair<string, string>[] array, int arrayIndex) { ((ICollection<KeyValuePair<string, string>>)_exatos).CopyTo(array, arrayIndex); }
        public bool Remove(KeyValuePair<string, string> item) { return ((ICollection<KeyValuePair<string, string>>)_exatos).Remove(item); }
        public IEnumerator<KeyValuePair<string, string>> GetEnumerator() { return _exatos.GetEnumerator(); }
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() { return GetEnumerator(); }
    }
}
