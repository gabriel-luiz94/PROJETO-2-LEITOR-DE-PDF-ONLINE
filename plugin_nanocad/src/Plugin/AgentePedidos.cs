// Plugin/AgentePedidos.cs — TASK-323: o agente do OrçaCore (MCP) pede "leia este DWG"; o plugin pega o pedido, abre o desenho e lê com o
// leitor dele (o mesmo do ORC_LER: Pernambuco, identificador de cercas, CADSUITE…). A leitura volta ao OrçaCore como obra nova.
//   timer da tela (1 s): a cada 3 s, se conectado e livre, consulta GET /api/plugin/pedidos em segundo plano;
//   chegou pedido → (na tela) abre ou ativa o desenho e manda o comando ORC_AGENTE_LER para ele;
//   ORC_AGENTE_LER (Comandos) lê e responde; leitura que não começou em 3 min é devolvida como erro.
using System;
using System.IO;
using System.Threading;
using HostMgd.ApplicationServices;
using OrcamentoNanoCAD.Nucleo;
using Application = HostMgd.ApplicationServices.Application;

namespace OrcamentoNanoCAD
{
    public static class AgentePedidos
    {
        private static System.Windows.Forms.Timer _timer;
        private static readonly object _trava = new object();
        private static PedidoAgente _chegou;
        private static PedidoAgente _emLeitura;
        private static DateTime _inicioLeitura;
        private static bool _consultando;
        private static DateTime _proxima = DateTime.MinValue;
        private const int IntervaloSegundos = 3;
        private const int LimiteInicioMinutos = 3;

        public static void Iniciar()
        {
            if (_timer != null) return;
            _timer = new System.Windows.Forms.Timer();
            _timer.Interval = 1000;
            _timer.Tick += (o, e) => Tique();
            _timer.Start();
        }

        private static void Tique()
        {
            try
            {
                PedidoAgente novo = null;
                lock (_trava) { if (_chegou != null) { novo = _chegou; _chegou = null; } }
                if (novo != null) { Comecar(novo); return; }
                if (_emLeitura != null)
                {
                    if (DateTime.Now - _inicioLeitura > TimeSpan.FromMinutes(LimiteInicioMinutos))
                    {
                        PedidoAgente p = _emLeitura;
                        _emLeitura = null;
                        Responder(p, PedidoAgente.Resposta(false, "O nanoCAD não começou a leitura (havia um comando em andamento?). Tente de novo."));
                    }
                    return;
                }
                if (_consultando || !Conexao.Logado || DateTime.Now < _proxima) return;
                _proxima = DateTime.Now.AddSeconds(IntervaloSegundos);
                _consultando = true;
                ClienteAplicacao cliente = Conexao.Cliente;
                ThreadPool.QueueUserWorkItem(_ =>
                {
                    PedidoAgente p = null;
                    try { p = cliente.ProximoPedido(); }
                    catch (ErroAplicacao e) { if (e.Status != 404) Aplicacao.Log("agente: consulta de pedidos: " + e.Message); }
                    catch (Exception e) { Aplicacao.Log("agente: consulta de pedidos: " + e.Message); }
                    lock (_trava) { if (p != null) _chegou = p; _consultando = false; }
                });
            }
            catch (Exception e) { Aplicacao.Log("agente: " + e); }
        }

        private static void Comecar(PedidoAgente p)
        {
            string problema = p.Problema();
            if (problema != null) { Responder(p, PedidoAgente.Resposta(false, problema)); return; }
            try
            {
                Document d = Aberto(p.Arquivo);
                if (d == null) d = Application.DocumentManager.Open(p.Arquivo, false);
                Application.DocumentManager.MdiActiveDocument = d;
                _emLeitura = p;
                _inicioLeitura = DateTime.Now;
                Aplicacao.Msg("Pedido do agente do OrçaCore: lendo " + Path.GetFileName(p.Arquivo) + " (projeto " + p.Projeto
                              + (p.Cercas ? ", identificador de cercas" : "") + (p.CadSuite ? ", CADSUITE" : "") + ")…");
                d.SendStringToExecute("ORC_AGENTE_LER ", true, false, false);
            }
            catch (Exception e)
            {
                _emLeitura = null;
                Aplicacao.Log("agente: abrir " + p.Arquivo + ": " + e);
                Responder(p, PedidoAgente.Resposta(false, "O nanoCAD não abriu o desenho: " + e.Message));
            }
        }

        /// <summary>O pedido que o comando ORC_AGENTE_LER deve ler (null = nenhum).</summary>
        public static PedidoAgente EmLeitura() { return _emLeitura; }

        public static void Terminar(PedidoAgente p, JObj resposta)
        {
            if (ReferenceEquals(_emLeitura, p)) _emLeitura = null;
            Responder(p, resposta);
        }

        private static void Responder(PedidoAgente p, JObj resposta)
        {
            ClienteAplicacao cliente = Conexao.Cliente;
            bool ok = resposta.Bool("ok", false);
            ThreadPool.QueueUserWorkItem(_ =>
            {
                string msg;
                try { cliente.ResponderPedido(p.Id, resposta); msg = ok ? "Leitura enviada ao OrçaCore (pedido " + p.Id + ")." : "Pedido " + p.Id + " devolvido com erro: " + resposta.Str("mensagem"); }
                catch (Exception e) { msg = "Não deu para devolver o pedido " + p.Id + " ao OrçaCore: " + e.Message; Aplicacao.Log("agente: resposta: " + e); }
                Aplicacao.NaTela(() => Aplicacao.Msg(msg));
            });
        }

        private static Document Aberto(string arquivo)
        {
            string alvo;
            try { alvo = Path.GetFullPath(arquivo); } catch (Exception) { return null; }
            foreach (Document d in Application.DocumentManager)
            {
                try { if (string.Equals(Path.GetFullPath(d.Name), alvo, StringComparison.OrdinalIgnoreCase)) return d; }
                catch (Exception) { }
            }
            return null;
        }
    }
}
