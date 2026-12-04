using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OrcamentoNanoCAD.Nucleo
{
    /// <summary>Ordena identificadores CAD como P2, P2.1, P2.10 e P10 pelo valor de cada trecho numérico.</summary>
    internal sealed class OrdemIdentificadores : IComparer<string>
    {
        internal static readonly OrdemIdentificadores Natural = new OrdemIdentificadores();
        private static readonly Regex Numeros = new Regex("([0-9]+)");
        private static readonly Regex Poste = new Regex("^P[0-9]", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool EhPosteNumerado(string id) { return Poste.IsMatch(id ?? ""); }

        public int Compare(string x, string y)
        {
            if (string.Equals(x, y, StringComparison.OrdinalIgnoreCase)) return 0;
            string[] partesX = Numeros.Split(x ?? "");
            string[] partesY = Numeros.Split(y ?? "");
            for (int i = 0; i < Math.Min(partesX.Length, partesY.Length); i++)
            {
                string a = partesX[i], b = partesY[i];
                if (i % 2 == 1)
                {
                    a = a.TrimStart('0');
                    b = b.TrimStart('0');
                    if (a.Length != b.Length) return a.Length.CompareTo(b.Length);
                }
                int diferenca = string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
                if (diferenca != 0) return diferenca;
            }
            return partesX.Length.CompareTo(partesY.Length);
        }
    }
}
