// Nucleo/PedidoAgente.cs — TASK-323: pedido do agente (MCP do OrçaCore) para o plugin ler um desenho com o leitor dele.
// O OrçaCore guarda a fila; o plugin consulta GET /api/plugin/pedidos, abre o DWG, lê com as opções pedidas e devolve o envelope .obra
// em POST /api/plugin/pedidos/{id}/resultado. Esta parte (sem nanoCAD) só interpreta o pedido e monta a resposta.
using System;
using System.IO;

namespace OrcamentoNanoCAD.Nucleo
{
    public class PedidoAgente
    {
        public long Id;
        public string Tipo = "ler";
        public string Projeto = "";
        public string Arquivo = "";
        public string Nome;
        public bool Cercas = true;
        public bool CadSuite;
        public bool Combinada;
        public bool PorTracado;

        /// <summary>Resposta de GET /api/plugin/pedidos → pedido, ou null quando não há (ou quando o pedido é inválido para este plugin).</summary>
        public static PedidoAgente De(JObj resposta)
        {
            JObj p = resposta == null ? null : resposta.Obj("pedido");
            if (p == null) return null;
            double? id = p.Num("id");
            if (!id.HasValue || id.Value <= 0) return null;
            PedidoAgente r = new PedidoAgente();
            r.Id = (long)id.Value;
            r.Tipo = p.Str("tipo") ?? "ler";
            r.Projeto = (p.Str("projeto") ?? "").Trim();
            r.Arquivo = (p.Str("arquivo") ?? "").Trim();
            string nome = p.Str("nome");
            r.Nome = nome == null || nome.Trim().Length == 0 ? null : nome.Trim();
            r.Cercas = p.Bool("cercas", true);
            r.CadSuite = p.Bool("cadsuite", false);
            r.Combinada = r.CadSuite && p.Bool("combinada", false);
            r.PorTracado = r.Combinada && p.Bool("por_tracado", false);
            return r;
        }

        /// <summary>Motivo para recusar o pedido antes de abrir o nanoCAD (null = pode ler).</summary>
        public string Problema()
        {
            if (Tipo != "ler") return "Pedido de um tipo que este plugin não conhece (" + Tipo + "). Atualize o plugin.";
            if (Projeto.Length == 0) return "O pedido não informa o projeto.";
            string ext = Path.GetExtension(Arquivo ?? "").ToLowerInvariant();
            if (ext != ".dwg" && ext != ".dxf") return "O arquivo precisa ser .dwg ou .dxf.";
            if (!File.Exists(Arquivo)) return "Arquivo não encontrado neste computador: " + Arquivo;
            return null;
        }

        public static JObj Resposta(bool ok, string mensagem, JObj obra = null, string resumo = null)
        {
            JObj r = new JObj().Set("ok", ok).Set("mensagem", mensagem ?? "");
            if (obra != null) r.Set("obra", obra);
            if (!string.IsNullOrEmpty(resumo)) r.Set("resumo", resumo);
            return r;
        }
    }
}
