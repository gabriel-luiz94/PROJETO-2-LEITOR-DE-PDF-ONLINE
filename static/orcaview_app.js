/*
 * orcaview_app.js (TASK-259) — o OrçaView dentro do OrçaCore.
 *   • OrcaViewApp.abrir(arquivo?)  abre o OrçaView (/orcaview) — no Resumo como visualização (minimizável, igual ao Mapa); no Leitor, em tela cheia —
 *                                  e entrega o arquivo: DXF, DWG (convertido aqui com o conversor local, static/dwg_local.js) ou JSON de projeto.
 *                                  PDF: o OrçaView abre já com o PDF e pergunta a página (e se quer o fundo).
 *   • OrcaViewApp.baixar()         «Baixar OrçaView»: entrega o arquivo único (/orcaview/baixar) para uso offline/celular.
 *   • Recebe do OrçaView a obra montada («Enviar ao OrçaCore»): no Resumo, abre o Importar JSON (carregar/adicionar/subtrair/comparar);
 *     onde não há Resumo (Leitor), baixa o .obra. «Ir para o OrçaCore» (Montar projeto / Ler com o OrçaCore): fecha o OrçaView e abre o Resumo já preenchido com a montagem
 *     (o «projeto» padrão da tela, sem salvar; daí o usuário salva numa obra ou não).
 * Não altera o leitor nem as tabelas: só abre o OrçaView e entrega/recebe arquivos.
 */
(function (raiz) {
    'use strict';
    const doc = raiz.document;
    const CHAVE = 'orcaview';
    const prontos = new WeakSet();          // janelas do OrçaView que já avisaram «pronto»
    let pendente = null;                    // mensagem de arquivo aguardando o OrçaView ficar pronto

    const extensao = n => (String(n || '').toLowerCase().match(/\.[a-z0-9]+$/) || [''])[0];
    const aviso = t => { if (typeof raiz.showToast === 'function') raiz.showToast(t); else if (raiz.alert) raiz.alert(t); };

    /** Arquivo → mensagem para o OrçaView ({tipo:'orcaview-arquivo', formato, nome, bytes}) ou null (abre vazio). */
    async function prepararMensagem(arquivo) {
        if (!arquivo) return null;
        const ext = extensao(arquivo.name);
        if (ext === '.dxf') return { tipo: 'orcaview-arquivo', formato: 'dxf', nome: arquivo.name, bytes: await arquivo.arrayBuffer() };
        if (ext === '.json' || ext === '.obra') return { tipo: 'orcaview-arquivo', formato: 'json', nome: arquivo.name, bytes: await arquivo.arrayBuffer() };
        if (ext === '.dwg') {
            if (!raiz.DwgLocal) return { tipo: 'orcaview-arquivo', formato: 'aviso', aviso: 'Abra o DWG pelo menu Abrir do OrçaView.' };
            aviso('Convertendo o DWG neste computador…');
            const dxf = await raiz.DwgLocal.converter(arquivo);                       // já confere a acentuação (erro = não abre com letras trocadas)
            return { tipo: 'orcaview-arquivo', formato: 'dwg-convertido', nome: dxf.name, nomeOriginal: arquivo.name, bytes: await dxf.arrayBuffer() };
        }
        if (ext === '.pdf') return { tipo: 'orcaview-arquivo', formato: 'pdf', nome: arquivo.name, bytes: await arquivo.arrayBuffer() };      // o OrçaView abre e pergunta a página
        return { tipo: 'orcaview-arquivo', formato: 'aviso', aviso: 'Formato não suportado. O OrçaView abre JSON, DXF, DWG e PDF.' };
    }

    function janelaDoQuadro(el) {
        const q = el && el.querySelector ? (el.tagName === 'IFRAME' ? el : el.querySelector('iframe')) : null;
        return q ? q.contentWindow : null;
    }

    function entregar(janela, mensagem) {
        const m = mensagem;
        janela.postMessage(m, raiz.location.origin, m.bytes ? [m.bytes] : []);
    }

    /** Abre o OrçaView e entrega o arquivo (opcional). */
    async function abrir(arquivo) {
        let mensagem = null;
        try { mensagem = await prepararMensagem(arquivo); }
        catch (e) { aviso('Não foi possível preparar o arquivo: ' + (e && e.message || e)); return; }
        const AN = raiz.AbrirNaApp;
        if (!AN) { raiz.open('/orcaview', '_blank'); pendente = mensagem; return; }
        const painel = !!doc.getElementById('janelas-rodape');                 // só o Resumo tem as visualizações minimizáveis
        const el = painel ? AN.abrir('/orcaview', 'OrçaView', CHAVE) : AN.abrir('/orcaview', 'OrçaView');
        if (painel && el && el.querySelector) {                                // o OrçaView não tem «janela nativa»: o botão de destacar fica desligado
            const d = el.querySelector('button[title="Abrir em nova janela"],button[aria-label="Abrir em nova janela"]');
            if (d) d.disabled = true;
        }
        if (!mensagem) return;
        const jan = janelaDoQuadro(el);
        if (jan && prontos.has(jan)) entregar(jan, mensagem); else pendente = mensagem;
    }

    function baixarBlob(blob, nome) {
        const a = doc.createElement('a');
        a.href = raiz.URL.createObjectURL(blob);
        a.download = nome;
        doc.body.appendChild(a); a.click(); a.remove();                         // blob: o programa instalado troca por «Salvar como» nativo (desktop_arquivos.js)
        setTimeout(() => raiz.URL.revokeObjectURL(a.href), 8000);
    }

    async function baixar() {
        aviso('Preparando o OrçaView…');
        try {
            const r = await fetch('/orcaview/baixar');
            if (!r.ok) throw new Error('HTTP ' + r.status);
            baixarBlob(await r.blob(), 'OrcaView.html');                          // nome ASCII: salvar-como e navegadores antigos nem sempre aceitam «ç» no nome do download
        } catch (e) { aviso('Não foi possível baixar o OrçaView: ' + (e && e.message || e)); }
    }

    /** «Ir para o OrçaCore»: leva a montagem ao Resumo, nas tabelas da tela (como «Carregar» do Importar JSON, sem pergunta de modo). */
    function irParaOrcaCore(d) {
        const nome = String(d.nome || 'montagem.obra').replace(/[\\/:*?"<>|]/g, '_');
        if (typeof raiz.carregarObraDoOrcaView === 'function') {                     // já no Resumo (OrçaView como visualização): carrega aqui e deixa o OrçaView minimizado
            if (raiz.AbrirNaApp && raiz.AbrirNaApp.fecharVisualizacaoDe) raiz.AbrirNaApp.fecharVisualizacaoDe(CHAVE);          // fecha o OrçaView (a visualização do Resumo)
            raiz.carregarObraDoOrcaView(String(d.texto || ''), nome);
            return;
        }
        try { raiz.localStorage.setItem('orcaview_obra_pendente', JSON.stringify({ nome, texto: String(d.texto || '') })); }
        catch (e) { aviso('Não foi possível levar a obra ao Resumo (sem espaço no navegador). Baixe o .obra e use Importar JSON.'); return; }
        if (raiz.AbrirNaApp && raiz.AbrirNaApp.fechar) raiz.AbrirNaApp.fechar();                               // fecha a tela do OrçaView (Leitor)
        if (raiz.AbrirNaApp && raiz.AbrirNaApp.navegar) raiz.AbrirNaApp.navegar('/resumo'); else raiz.location.href = '/resumo';   // o Resumo lê o pedido ao abrir
    }

    /** A obra montada no OrçaView chegou. */
    function receberObra(d) {
        if (d.ir) return irParaOrcaCore(d);
        const nome = String(d.nome || 'obra.obra').replace(/[\\/:*?"<>|]/g, '_');
        const arquivo = new File([String(d.texto || '')], nome, { type: 'application/json' });
        const entrada = doc.getElementById('input-importar-json');               // Resumo: o mesmo Importar JSON de sempre (validação + Carregar/Adicionar/Subtrair/Comparar)
        if (entrada && raiz.DataTransfer) {
            const dt = new raiz.DataTransfer();
            dt.items.add(arquivo);
            entrada.files = dt.files;
            const quadro = doc.getElementById('janelas-rodape') ? doc.querySelector('section.janela-inteira[aria-label="OrçaView"]') : null;
            const min = quadro && quadro.querySelector('button[title="Minimizar"],button[aria-label="Minimizar"]');
            if (min) min.click();                                              // o diálogo do Importar fica à vista; o OrçaView continua vivo no rodapé
            entrada.dispatchEvent(new raiz.Event('change', { bubbles: true }));
            return;
        }
        baixarBlob(arquivo, nome);
        aviso('Obra baixada (' + nome + '). No Resumo, use Importar JSON para abri-la.');
    }

    raiz.addEventListener('message', e => {
        if (e.origin !== raiz.location.origin || !e.data) return;
        if (e.data.tipo === 'orcaview-pronto' && e.source) {
            prontos.add(e.source);
            if (pendente) { const m = pendente; pendente = null; try { entregar(e.source, m); } catch (x) { aviso('Não foi possível entregar o arquivo ao OrçaView.'); } }
        } else if (e.data.tipo === 'orcaview-obra') receberObra(e.data);
    });

    /** Botão «Visualizador» do Resumo/Leitor: sem arquivo escolhido, pede um. */
    function escolherEAbrir() {
        const entrada = doc.createElement('input');
        entrada.type = 'file';
        entrada.accept = '.dxf,.dwg,.pdf,.json,.obra';
        entrada.hidden = true;
        entrada.addEventListener('change', () => { const f = entrada.files[0]; entrada.remove(); abrir(f || null); });
        doc.body.appendChild(entrada);
        entrada.click();
    }

    raiz.OrcaViewApp = { abrir, baixar, escolherEAbrir, prepararMensagem, receberObra, irParaOrcaCore };
})(typeof window !== 'undefined' ? window : globalThis);
