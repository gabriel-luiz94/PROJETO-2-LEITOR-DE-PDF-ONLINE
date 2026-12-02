// Plugin/ValidacaoPorCor.cs — 0.19.0: validação por cor das anotações no desenho (opção ligada/desligada no painel).
// Com a opção ligada, TODOS os textos (TEXT, MTEXT, chamadas) aparecem BRANCOS; à medida que as anotações entram na montagem, elas passam para a cor da
// operação (I vermelho, R magenta, M azul, * = tom escuro, F amarelo, misto laranja). É só visual: um «overrule» de desenho na viewport — a cor dos textos
// no DWG não muda. No nanoCAD 5 não há overrule (mesmo limite do filtro de visibilidade da auditoria): lá a opção avisa e não faz nada.
using System;
using System.Collections.Generic;
using Teigha.DatabaseServices;
using Teigha.GraphicsInterface;
using Teigha.Runtime;

namespace OrcamentoNanoCAD
{
    internal sealed class ValidacaoPorCor : IDisposable
    {
        public const short Branco = 7, Vermelho = 1, Magenta = 6, Azul = 5, Amarelo = 2, Laranja = 30, VermelhoEscuro = 14, MagentaEscuro = 214, AzulEscuro = 174;

        /// <summary>Operação (F, I, *I, M, *M, R, *R ou «?» = misto) → cor ACI. Mesma lógica de cores da auditoria de layers do OrçaView.</summary>
        public static short CorDaOperacao(string op)
        {
            switch ((op ?? "").Trim().ToUpperInvariant())
            {
                case "I": return Vermelho;
                case "*I": return VermelhoEscuro;
                case "R": return Magenta;
                case "*R": return MagentaEscuro;
                case "M": return Azul;
                case "*M": return AzulEscuro;
                case "?": return Laranja;
                default: return Amarelo;                   // F (sem regra / fictício): conferir
            }
        }

#if !NANOCAD5
        private readonly List<KeyValuePair<RXClass, Recolorir>> _ativos = new List<KeyValuePair<RXClass, Recolorir>>();

        private sealed class Recolorir : DrawableOverrule
        {
            private readonly Dictionary<ObjectId, short> _cores;
            public Recolorir(Dictionary<ObjectId, short> cores) { _cores = cores; }
            public override int SetAttributes(Drawable drawable, DrawableTraits traits)
            {
                int r = base.SetAttributes(drawable, traits);
                short cor = Branco, achada;
                DBObject o = drawable as DBObject;
                if (o != null && _cores.TryGetValue(o.ObjectId, out achada)) cor = achada;
                SubEntityTraits st = traits as SubEntityTraits;          // na Teigha a cor fica no SubEntityTraits (a classe de baixo não tem Color)
                if (st != null) st.Color = cor;
                return r;
            }
        }
#endif

        /// <summary>Liga (ou atualiza) a validação: textos brancos, exceto os de `cores` (objeto → cor). false = indisponível nesta versão do nanoCAD.</summary>
        public bool Aplicar(Dictionary<ObjectId, short> cores)
        {
#if NANOCAD5
            return false;
#else
            Dispose();
            try
            {
                var classes = new[] { RXObject.GetClass(typeof(MText)), RXObject.GetClass(typeof(DBText)), RXObject.GetClass(typeof(MLeader)) };
                var ov = new Recolorir(cores);
                foreach (RXClass c in classes)
                {
                    Overrule.AddOverrule(c, ov, true);
                    _ativos.Add(new KeyValuePair<RXClass, Recolorir>(c, ov));
                }
                Overrule.Overruling = true;
                return true;
            }
            catch { Dispose(); throw; }
#endif
        }

        public bool Ligada
        {
            get
            {
#if NANOCAD5
                return false;
#else
                return _ativos.Count > 0;
#endif
            }
        }

        public void Dispose()
        {
#if !NANOCAD5
            Recolorir ultimo = null;
            foreach (KeyValuePair<RXClass, Recolorir> par in _ativos)
            {
                try { Overrule.RemoveOverrule(par.Key, par.Value); } catch (System.Exception) { }
                ultimo = par.Value;
            }
            _ativos.Clear();
            if (ultimo != null) ultimo.Dispose();
#endif
        }
    }
}
