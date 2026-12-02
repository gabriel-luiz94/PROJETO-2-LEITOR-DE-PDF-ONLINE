/*
 * ponte.js (TASK-259) — ponte do OrçaView com o OrçaCore. Fonte: o gerador (tools/gerar_orcaview.py) a coloca
 * no fim de static/orcaview/orcaview.html, que é o arquivo que o OrçaCore serve e que o botão «Baixar OrçaView» entrega.
 *
 * Só age quando o OrçaView é servido pelo próprio OrçaCore (http/https, mesma origem) e há login e projeto escolhido; baixado e aberto
 * à parte (arquivo local, celular) esta ponte não faz nada e o OrçaView funciona sozinho, com as regras de Pernambuco embutidas.
 *
 * Quando ativa:
 *   1. Regras do projeto do OrçaCore (processamento, classificação, desenho, vinculação) no lugar das embutidas (`pacoteObraCad`).
 *   2. «Ler com o OrçaCore»: manda o DXF aberto ao leitor do OrçaCore (/upload — o mesmo do Leitor e do Ler projeto, com tudo que ele já
 *      sabe: guias pela moldura, rede MT/BT, marcas) e monta a obra com as regras do projeto (mesmo caminho do «Exportar .obra»).
 *   3. «Enviar ao OrçaCore»: entrega o .obra à página que abriu o OrçaView (postMessage na mesma origem).
 *   4. Recebe do OrçaCore o arquivo a abrir (DXF, DWG já convertido, JSON).
 * As funções e variáveis do OrçaView que usa (`pacoteObraCad`, `regrasObraCad`, `lerObraCad`, `montarObraCad`, `AnotacaoCabos`,
 * `source27`, `projectName27`, `openDxf27`, `carregarDwgConvertido49`, `loadProject27`, `msg`) são globais do próprio arquivo.
 */
(function () {
    'use strict';
    const http = location.protocol === 'http:' || location.protocol === 'https:';
    if (!http) return;                                                       // arquivo local / celular: o OrçaView segue sozinho
    const $ = id => document.getElementById(id);
    const pai = (window.parent !== window ? window.parent : window.opener) || null;
    const lerLocal = k => { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } };
    const token = () => lerLocal('auth_token'), codigo = () => lerLocal('projeto_selecionado_codigo');
    const dizer = t => { try { msg(t); } catch (e) { /* sem barra de mensagens */ } };
    const el = (tag, attrs, filhos) => {
        const n = document.createElement(tag);
        Object.entries(attrs || {}).forEach(([k, v]) => { if (k === 'text') n.textContent = v; else n.setAttribute(k, v); });
        (filhos || []).forEach(f => n.append(f));
        return n;
    };

    let ativo = false, nomeProjeto = '';

    /** Regras do projeto no OrçaCore → `pacoteObraCad`. false = sem login/projeto/servidor (o OrçaView segue com as embutidas). */
    async function carregarRegras() {
        if (!token() || !codigo()) return false;
        let d;
        try {
            const r = await fetch('/api/plugin/regras?projeto=' + encodeURIComponent(codigo()), { headers: { Authorization: 'Bearer ' + token() } });
            if (!r.ok) return false;
            d = await r.json();
        } catch (e) { return false; }
        if (!d || !Array.isArray(d.processamento) || !Array.isArray(d.classificacao) || !d.processamento.length) return false;
        pacoteObraCad.processamento = d.processamento;
        pacoteObraCad.classificacao = d.classificacao;
        if (d.leitura && typeof d.leitura === 'object') pacoteObraCad.desenho = Object.assign({}, pacoteObraCad.desenho, d.leitura);
        if (d.vinculacao && typeof d.vinculacao === 'object') pacoteObraCad.vinculacao = Object.assign({}, pacoteObraCad.vinculacao, d.vinculacao);
        regrasObraCad.carregar = () => ({ processamento: null, classificacao: null });         // as regras do projeto mandam (não as editadas só neste navegador)
        window.__orcaviewProjeto = codigo();
        nomeProjeto = (d.projeto && (d.projeto.nome || d.projeto.codigo)) || codigo();
        return true;
    }

    /** TASK-272: antes de ler/enviar/exportar, avisa de anotações suspeitas de layer (Layers (AL) → Suspeitos). Nunca bloqueia: «Enviar assim» segue.
     *  true = pode seguir; false = o usuário escolheu revisar (o painel abre na aba Suspeitos). */
    async function conferirSuspeitos() {
        const L = window.OrcaViewLayers;
        if (!L || typeof L.analisar !== 'function') return true;
        let n = 0;
        try { n = (await L.analisar()).length; } catch (e) { return true; }
        if (!n) return true;
        return new Promise(resolve => {
            const d = el('dialog');
            const fim = (segue) => { d.close(); resolve(segue); };
            const revisar = el('button', { type: 'button', text: 'Revisar' }), assim = el('button', { type: 'button', text: 'Enviar assim' });
            revisar.onclick = () => { fim(false); try { L.abrirSuspeitos(); } catch (e) { /* sem painel */ } };
            assim.onclick = () => fim(true);
            d.addEventListener('cancel', e => { e.preventDefault(); fim(true); });
            d.append(el('h3', { text: 'Anotações suspeitas' }), el('p', { text: 'Há ' + n + ' anotações suspeitas de layer. Revisar antes?' }),
                el('p', { text: 'O painel Layers (AL) mostra cada uma com a operação sugerida; aceitar é um clique (Ctrl+Z desfaz).' }), revisar, assim);
            d.onclose = () => d.remove();
            document.body.append(d);
            d.showModal();
        });
    }

    /** O que está NA TELA (vindo de PDF, DXF ou DWG, com o que foi editado — layers do Layers (AL), textos…) vira um DXF e vai ao leitor do OrçaCore →
     *  regras do projeto → obra no formato .obra. Não usa o arquivo original: o que o usuário vê é o que é lido. */
    const temDesenho = () => typeof items !== 'undefined' && Array.isArray(items) && items.length > 0 && typeof outputDxf27 === 'function';
    /** TASK-277 — a tela veio de um PDF? (traços em PDF_GEOMETRIA e textos em PDF_TEXTOS, criados pela importação de PDF do OrçaView) */
    const veioDePdf = () => items.some(r => { try { return val(r, 8) === 'PDF_TEXTOS'; } catch (e) { return false; } });
    const COR_REDE = { MT: { r: [170, 255], g: [0, 100], b: [0, 100] }, BT: { r: [0, 120], g: [140, 255], b: [0, 120] } };     // as faixas do leitor (leitura_desenho.py)
    const ACI_RGB = { 1: [255, 0, 0], 2: [255, 255, 0], 3: [0, 255, 0], 4: [0, 255, 255], 5: [0, 0, 255], 6: [255, 0, 255], 7: [255, 255, 255] };
    function casaCor(spec, rgb) {
        if (Array.isArray(spec)) return spec.some(x => casaCor(x, rgb));
        if (typeof spec === 'number') { const c = ACI_RGB[spec]; return !!c && c[0] === rgb[0] && c[1] === rgb[1] && c[2] === rgb[2]; }
        if (typeof spec === 'string') { const m = /^#?([0-9a-f]{6})$/i.exec(spec.trim()); return !!m && parseInt(m[1], 16) === ((rgb[0] << 16) | (rgb[1] << 8) | rgb[2]); }
        if (spec && typeof spec === 'object') return ['r', 'g', 'b'].every((k, i) => Array.isArray(spec[k]) && rgb[i] >= spec[k][0] && rgb[i] <= spec[k][1]);
        return false;
    }
    function tipoDaRede(rgb) {                               // a regra de cor do projeto (cor_mt/cor_bt), senão a padrão: vermelho = MT, verde = BT
        let cfg = {};
        try { cfg = (typeof pacoteObraCad !== 'undefined' && pacoteObraCad.desenho) || {}; } catch (e) { cfg = {}; }
        if (casaCor(cfg.cor_mt != null ? cfg.cor_mt : COR_REDE.MT, rgb)) return 'MT';
        if (casaCor(cfg.cor_bt != null ? cfg.cor_bt : COR_REDE.BT, rgb)) return 'BT';
        return '';
    }
    /** Cópia do desenho para o leitor: o que o PDF seria para ele. Layers REDE_MT/REDE_BT pela cor do traço, a tabela de FOLHAS (retângulos em pontos, folhas
     *  lado a lado com 72 pt de vão) que dá a unidade e permite a escala 1:500/1:1000 e os metros, textos e demais traços como estão. O desenho aberto não muda. */
    function copiaDeLeituraDePdf() {
        const copia = structuredClone(data), owner = modelOwner27(copia), ents = section(copia, 'ENTITIES');
        let proximoHandle = parseInt(freshHandle(), 16);                                  // freshHandle() só enxerga o desenho aberto: a numeração dos novos é por aqui, sem repetir
        const novoHandle = () => (proximoHandle++).toString(16).toUpperCase();
        let tab = section(copia, 'TABLES'); const iTab = tab.findIndex(r => r.type === 'TABLE' && val(r, 2) === 'LAYER'), fim = tab.findIndex((r, k) => k > iTab && r.type === 'ENDTAB');
        const criarLayer = (nome, aci) => {
            if (iTab < 0 || fim < 0 || tab.some(r => r.type === 'LAYER' && val(r, 2) === nome)) return;
            tab.splice(fim, 0, { type: 'LAYER', tags: [[0, 'LAYER'], [5, novoHandle()], [330, val(tab[iTab], 5)], [100, 'AcDbSymbolTableRecord'], [100, 'AcDbLayerTableRecord'], [2, nome], [70, '0'], [62, String(aci)], [6, 'Continuous']] });
        };
        criarLayer('REDE_MT', 1); criarLayer('REDE_BT', 3); criarLayer('PDF_FOLHAS', 8);
        let maxX = 0, maxY = 0, redes = 0;
        for (const r of ents) {
            const layer = String(val(r, 8) || '');
            for (const t of r.tags) { if (t[0] === 10 || t[0] === 11) maxX = Math.max(maxX, +t[1] || 0); else if (t[0] === 20 || t[0] === 21) maxY = Math.max(maxY, +t[1] || 0); }
            if (layer !== 'PDF_GEOMETRIA' || !['LINE', 'LWPOLYLINE'].includes(r.type)) continue;
            const t420 = r.tags.find(t => t[0] === 420);
            if (!t420) continue;
            const n = +t420[1], tipo = tipoDaRede([(n >> 16) & 255, (n >> 8) & 255, n & 255]);
            if (tipo) { setTag(r, 8, 'REDE_' + tipo); redes++; }
        }
        const folhas = Array.isArray(copia.folhasPdf) && copia.folhasPdf.length ? copia.folhasPdf : [{ x0: 0, w: Math.ceil(maxX), h: Math.ceil(maxY) }];
        for (const f of folhas) {
            ents.push({ type: 'LWPOLYLINE', tags: [[0, 'LWPOLYLINE'], [5, novoHandle()], [330, owner], [100, 'AcDbEntity'], [8, 'PDF_FOLHAS'], [62, '8'], [100, 'AcDbPolyline'], [90, '4'], [70, '1'],
                [10, String(f.x0)], [20, '0'], [10, String(f.x0 + f.w)], [20, '0'], [10, String(f.x0 + f.w)], [20, String(f.h)], [10, String(f.x0)], [20, String(f.h)]] });
        }
        return copia;
    }
    async function dxfDaTela() {
        if (!temDesenho()) throw new Error('Abra um PDF, DXF ou DWG para usar o Leitor do OrçaCore.');
        const bruto = outputDxf27(veioDePdf() ? copiaDeLeituraDePdf() : data, typeof source27 !== 'undefined' ? source27 : null);
        const blob = bruto && typeof bruto.then === 'function' ? await bruto : bruto;
        const base = String((typeof projectName27 === 'string' && projectName27) || (typeof source27 !== 'undefined' && source27 && source27.name) || 'desenho').replace(/\.[^.]+$/, '').replace(/[^\w. -]+/g, '_').slice(0, 80) || 'desenho';
        return new File([blob], base + '.dxf', { type: 'application/dxf' });
    }
    async function lerComOrcaCore() {
        const f = await dxfDaTela();
        const fd = new FormData();
        fd.append('file', f, f.name);
        const r = await fetch('/upload?projeto=' + encodeURIComponent(codigo()), { method: 'POST', body: fd, headers: { Authorization: 'Bearer ' + token() } });
        if (!r.ok) throw new Error('O Leitor do OrçaCore não respondeu (HTTP ' + r.status + ').');
        const j = await r.json();
        if (j.error) throw new Error(j.error);
        const itens = j.data || [];
        if (!itens.length) throw new Error('O Leitor do OrçaCore não encontrou textos neste desenho.');
        const pacote = pacoteObraCad, cfg = pacote.vinculacao;
        AnotacaoCabos.definirDicionario(cfg.dicionario_cabos);
        const tabelas = await lerObraCad(itens, pacote.processamento, pacote.classificacao);
        const linha = (row, cabo) => {
            const { _raw: r0, entidade, operacao, ativo: at } = row;
            const d = { entidade, operacao, ativo: at, _x: r0._x, _y: r0._y };
            if (cabo) { if (r0._geo) { d._geo = r0._geo; d._geoTipo = r0._geoTipo; } if (r0.texto.length <= 500) d.textoOriginal = r0.texto; }
            else if (r0._poste) d._poste = r0._poste;
            return d;
        };
        const cabos = tabelas.cabos.map(x => linha(x, true)), outros = tabelas.outros.map(x => linha(x, false));
        if (!cabos.length && !outros.length) throw new Error('As regras do projeto não encontraram ativos neste desenho.');
        const nome = String(typeof projectName27 === 'string' && projectName27 ? projectName27 : f.name || 'projeto').replace(/\.[^.]+$/, '').slice(0, 120);
        const obra = montarObraCad(nome, '', cabos, outros, {});
        obra.arquivo.projeto = codigo();
        obra.arquivo.origem = 'OrçaView · Leitor do OrçaCore';
        return obra;
    }

    const enviarAoOrcaCore = (nomeArquivo, texto) => { if (!pai) return false; pai.postMessage({ tipo: 'orcaview-obra', nome: nomeArquivo, texto }, location.origin); return true; };
    window.OrcaViewPonte = {
        enviar: enviarAoOrcaCore, integrado: () => ativo && !!pai, dxfDaTela: () => dxfDaTela(),                 // dxfDaTela: o DXF que «Ler com o OrçaCore» envia (diagnóstico/testes)
        // «Ir para o OrçaCore» (Montar projeto): o OrçaCore abre o Resumo já preenchido com a montagem
        ir: (nomeArquivo, texto) => {
            if (!pai) return false;
            pai.postMessage({ tipo: 'orcaview-obra', nome: nomeArquivo, texto, ir: true }, location.origin);
            if (window.parent === window) setTimeout(() => { try { window.close(); } catch (e) { /* aba não aberta por script: fica aberta */ } }, 300);   // OrçaView em aba própria: fecha
            return true;
        }
    };           // usado pelo «Montar projeto» (montar.js)
    function baixarTexto(nomeArquivo, texto) {
        const a = el('a', { download: nomeArquivo });
        a.href = URL.createObjectURL(new Blob([texto], { type: 'application/json' }));
        document.body.append(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    }

    function mostrarResultado(obra) {
        const d = el('dialog');
        const r = obra.resumo || {};
        const pendencias = Object.keys(r).filter(k => Number(r[k]) > 0 && /parciais|sem_vinculo|sem_geometria|incompletas|nao_lidas|nao_classificadas/.test(k)).map(k => k.replace(/_/g, ' ') + ': ' + r[k]);
        const ir = el('button', { type: 'button', text: 'Ir para o OrçaCore', title: 'Fecha o OrçaView e abre o OrçaCore no Resumo, já preenchido com esta leitura (nas tabelas da tela, sem salvar)' });
        const baixar = el('button', { type: 'button', text: 'Criar .obra', title: 'Baixa a leitura como arquivo .obra' }), fechar = el('button', { type: 'button', text: 'Fechar' });
        ir.disabled = !pai;
        ir.onclick = () => { if (window.OrcaViewPonte.ir(obra.nome_arquivo, JSON.stringify(obra.arquivo))) { dizer('Indo para o OrçaCore…'); d.close(); } };
        baixar.onclick = () => { baixarTexto(obra.nome_arquivo, JSON.stringify(obra.arquivo)); dizer('Arquivo ' + obra.nome_arquivo + ' criado.'); d.close(); };
        fechar.onclick = () => d.close();
        d.append(el('h3', { text: 'Leitura pelo OrçaCore' }),
            el('p', { text: (obra.cabos || 0) + ' linha(s) de Cabos e ' + (obra.outros || 0) + ' de Outros · projeto ' + (nomeProjeto || codigo()) + '.' }),
            el('p', { text: pendencias.length ? 'Pendências: ' + pendencias.join(' · ') + '.' : 'Sem pendências de vínculo.' }),
            ...(obra.diagnostico || []).slice(0, 4).map(t => el('p', { text: t })),
            el('p', { text: pai ? 'Ir para o OrçaCore? Ou criar um arquivo .obra.' : 'Abra o OrçaView pelo OrçaCore para ir ao Resumo; por aqui, crie o .obra.', style: 'font-weight:600' }),
            ir, baixar, fechar);
        d.onclose = () => d.remove();
        document.body.append(d);
        d.showModal();
    }

    function montarInterface() {
        const cab = document.querySelector('header');
        if (!cab) return;
        const chip = el('span', { id: 'oc-chip', text: 'OrçaCore · ' + (nomeProjeto || codigo()), title: 'As regras do leitor deste projeto, do OrçaCore, estão em uso.' });
        chip.style.cssText = 'font-size:11px;color:#ffab55;white-space:nowrap';
        const ler = el('button', { id: 'oc-ler', type: 'button', text: 'Ler com o OrçaCore', title: 'Lê o que está na tela (PDF, DXF ou DWG, com as edições) com o leitor do OrçaCore e as regras do projeto' });
        ler.onclick = async () => {
            if (!(await conferirSuspeitos())) return;
            ler.disabled = true; dizer('Lendo com o Leitor do OrçaCore…');
            try { mostrarResultado(await lerComOrcaCore()); dizer('Obra montada pelo Leitor do OrçaCore.'); }
            catch (e) { dizer(e.message || String(e)); }
            finally { atualizarBotoes(); }
        };
        // uma única linha, ao lado do nome (não ocupa área do desenho): o cabeçalho do OrçaView quebra linha e o botão ocupava a largura toda
        const grupo = el('span', { id: 'oc-grupo' }, [chip, ler]);
        grupo.style.cssText = 'display:inline-flex;align-items:center;gap:6px;flex:0 0 auto;margin-left:8px';
        ler.style.cssText = 'flex:0 0 auto;width:auto;min-width:0;min-height:30px;padding:3px 9px;font-size:12px';
        const marca = cab.querySelector('strong');
        if (marca && marca.parentNode) marca.after(grupo); else cab.append(grupo);
        // junto do «Baixar .obra» do painel de exportação: enviar o arquivo que ele gerou
        const area = document.querySelector('#exportacaoObra41 .download47 .opcoes42');
        let enviarExp = null, irExp = null;
        if (area) {
            enviarExp = el('button', { id: 'oc-enviar-exportacao', type: 'button', text: 'Enviar ao OrçaCore', title: 'Envia o .obra que acabou de ser gerado' });
            enviarExp.onclick = async () => {
                if (!(await conferirSuspeitos())) return;
                const link = document.querySelector('#exportacaoObra41 [data-link47]');
                if (!link || link.hidden || !link.href) { dizer('Gere o .obra primeiro (Baixar .obra).'); return; }
                try {
                    const texto = await (await fetch(link.href)).text();
                    const nome = link.getAttribute('download') || 'obra.obra';
                    try { const o = JSON.parse(texto); if (o && o.formato === 'leitor-obra') o.projeto = codigo(); enviarAoOrcaCore(nome, JSON.stringify(o)) ? dizer('Obra enviada ao OrçaCore.') : dizer('Abra o OrçaView pelo OrçaCore para poder enviar.'); }
                    catch (e) { dizer('O arquivo gerado não pôde ser lido: ' + e.message); }
                } catch (e) { dizer('Não foi possível enviar: ' + e.message); }
            };
            area.append(enviarExp);
            irExp = el('button', { id: 'oc-ir-exportacao', type: 'button', text: 'Ir para o OrçaCore', title: 'Abre o Resumo já preenchido com o .obra que acabou de ser gerado' });
            irExp.onclick = async () => {
                if (!(await conferirSuspeitos())) return;
                const link = document.querySelector('#exportacaoObra41 [data-link47]');
                if (!link || link.hidden || !link.href) { dizer('Gere o .obra primeiro (Baixar .obra).'); return; }
                try {
                    const o = JSON.parse(await (await fetch(link.href)).text());
                    if (o && o.formato === 'leitor-obra') o.projeto = codigo();
                    window.OrcaViewPonte.ir(link.getAttribute('download') || 'obra.obra', JSON.stringify(o)) ? dizer('Indo para o OrçaCore…') : dizer('Abra o OrçaView pelo OrçaCore para ir ao Resumo; por aqui, baixe o .obra.');
                } catch (e) { dizer('Não foi possível abrir no OrçaCore: ' + e.message); }
            };
            area.append(irExp);
        }
        // «Exportar .obra» (Baixar .obra): pergunta antes, sem bloquear
        const formExp = document.getElementById('formExportacao47');
        let confirmado = false;
        if (formExp) formExp.addEventListener('submit', async e => {
            if (confirmado) { confirmado = false; return; }
            e.preventDefault(); e.stopImmediatePropagation();
            if (await conferirSuspeitos()) { confirmado = true; formExp.requestSubmit(); }
        }, true);
        window.atualizarBotoes = atualizarBotoes;
        function atualizarBotoes() {
            const tem = temDesenho();
            ler.disabled = !tem; ler.title = tem ? 'Lê o que está na tela (PDF, DXF ou DWG, com as edições) com o leitor do OrçaCore e as regras do projeto' : 'Abra um PDF, DXF ou DWG para usar o Leitor do OrçaCore';
            if (enviarExp) enviarExp.disabled = !pai;
            if (irExp) irExp.disabled = !pai;
        }
        atualizarBotoes();
        setInterval(atualizarBotoes, 1500);
    }

    // arquivo vindo do OrçaCore (botão «Visualizador» do Leitor/Resumo)
    window.addEventListener('message', async e => {
        const d = e.data;
        if (e.origin !== location.origin || !d || d.tipo !== 'orcaview-arquivo') return;
        try {
            if (d.formato === 'dxf') { dizer('Lendo DXF…'); await openDxf27(new File([d.bytes], d.nome, { type: 'application/dxf' })); }
            else if (d.formato === 'dwg-convertido') { dizer('Abrindo o DWG convertido…'); carregarDwgConvertido49(new Uint8Array(d.bytes), d.nomeOriginal || d.nome); }
            else if (d.formato === 'pdf') {                                          // abre o PDF pelo mesmo caminho do menu Abrir → PDF (ele pergunta a página)
                const entrada = $('arquivoPdf48');
                if (!entrada || !window.DataTransfer) throw new Error('este OrçaView não abre PDF');
                const dt = new DataTransfer();
                dt.items.add(new File([d.bytes], d.nome || 'desenho.pdf', { type: 'application/pdf' }));
                entrada.files = dt.files;
                entrada.dispatchEvent(new Event('change', { bubbles: true }));
            }
            else if (d.formato === 'json') { loadProject27(JSON.parse(new TextDecoder('utf-8').decode(d.bytes)), d.nome); dizer('Projeto aberto.'); }
            else dizer(d.aviso || 'Abra o arquivo pelo menu Abrir do OrçaView.');
        } catch (err) { dizer('Não foi possível abrir o arquivo: ' + (err && err.message || err)); }
    });

    // Qualidade do desenho: o modo «Completo» (mantém a fidelidade visual: hachuras e detalhes distantes) é o padrão aqui dentro do OrçaCore; quem escolher outro
    // no menu Desempenho continua com a escolha (ela fica guardada neste navegador). O arquivo baixado mantém o padrão «Equilibrado» do original.
    try { if (!lerLocal('cad-perf29') && typeof perf29 !== 'undefined') perf29.mode = 'full'; } catch (e) { /* sem acesso ao armazenamento */ }

    (async function iniciar() {
        ativo = await carregarRegras();
        if (ativo) montarInterface();
        if (pai) { try { pai.postMessage({ tipo: 'orcaview-pronto', integrado: ativo }, location.origin); } catch (e) { /* sem página de origem */ } }
    })();
})();
