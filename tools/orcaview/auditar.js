/* OrçaView · «Layers (AL)» — auxiliar da AuditaLayers (TASK-271), no molde da «Auditoria de layers» do plugin do nanoCAD (ORC_AUDITAR_LAYERS).
 *
 * Lista os textos do desenho por operação — abas Instalando, Removendo, Reaplicando e Fora — com a operação tirada da LAYER pelas regras do
 * projeto (as de fase 3 «layer_em → operação», com os padrões *INSTALANDO*, *_LV…; sem regra, pelo nome da layer). Move textos para a layer de
 * uma operação (I, *I, R, *R, M, *M) ou para a 0: pela lista («Mover selecionados», «Alternar LV») ou clicando no desenho («Apontar no
 * desenho»). A layer de destino é a das regras (a primeira com nome exato para a operação; padrão POSTE_INSTALANDO…); se não existir no
 * desenho, é criada com a cor da AuditaLayers. Nas notas estruturadas (AP), o grupo G= acompanha (leitura Leitor + RN).
 * Assim o Leitor lê a operação certa e o «Enviar ao OrçaCore»/«Exportar .obra» leva o que foi marcado. Como no plugin, só a layer muda
 * (a cor do texto não). Ctrl+Z do OrçaView desfaz.
 *
 * Só usa globais do OrçaView (`cv`, `items`, `paths`, `val`, `setTag`, `snapshot`, `refresh`, `draw`, `layers`, `section`, `data`…).
 */
(function () {
    'use strict';
    if (typeof cv === 'undefined' || typeof items === 'undefined' || typeof draw !== 'function' || typeof setTag !== 'function' ||
        typeof snapshot !== 'function' || typeof refresh !== 'function' || typeof val !== 'function') return;

    const OPS = ['I', '*I', 'R', '*R', 'M', '*M'];
    const NOME = { 'I': 'Instalando', '*I': 'Instalando LV', 'R': 'Removendo', '*R': 'Removendo LV', 'M': 'Reaplicando', '*M': 'Reaplicando LV', '0': 'Layer 0 (tirar)' };
    const COR = { 'I': '#ff0000', '*I': '#960000', 'R': '#ff00ff', '*R': '#8c008c', 'M': '#0000ff', '*M': '#000096', '0': '#ffffff' };
    const ACI = { 'I': 1, '*I': 12, 'R': 6, '*R': 212, 'M': 5, '*M': 172 };                 // as cores do comando AL do plugin
    const PADRAO = { 'I': 'POSTE_INSTALANDO', '*I': 'POSTE_INSTALANDO_LV', 'R': 'POSTE_REMOVENDO', '*R': 'POSTE_REMOVENDO_LV', 'M': 'POSTE_REAPLICANDO', '*M': 'POSTE_REAPLICANDO_LV' };
    const ABAS = [['I', 'Instalando'], ['R', 'Removendo'], ['M', 'Reaplicando'], ['F', 'Fora']];
    const GRUPO = { 'I': 'i', 'R': 'r', 'M': 'a' };

    // ── operação ⇄ layer pelas regras do projeto (RegrasProjeto.OperacoesPorLayer do plugin) ──
    const glob = t => new RegExp('^' + String(t).trim().toUpperCase().split('*').map(p => p.replace(/[.+?^${}()|[\]\\]/g, '\\$&')).join('.*') + '$');
    function regrasDeLayer() {
        let proc = [];
        try {
            const perfil = (typeof regrasObraCad !== 'undefined' && regrasObraCad.carregar()) || {};
            proc = perfil.processamento ?? (typeof pacoteObraCad !== 'undefined' ? pacoteObraCad.processamento : []) ?? [];
        } catch (e) { proc = []; }
        const exatos = new Map(), padroes = [];
        const lista = (proc || []).filter(r => r && r.ativa !== false && (r.fase ?? 3) === 3 && OPS.includes(r.operacao) && !r.texto_regex && !r.ativo_regex &&
            !r.vizinhanca && !['cor_em', 'cor_nao_em', 'cor_hex_em', 'cor_hex_nao_em'].some(k => (r[k] || []).length))
            .sort((a, b) => (a.ordem || 0) - (b.ordem || 0));
        for (const r of lista) for (const l of r.layer_em || []) {
            const n = String(l).trim().toUpperCase();
            if (!n) continue;
            if (/[*?]/.test(n)) padroes.push([glob(n.replace(/\?/g, '*')), r.operacao]);
            else if (!exatos.has(n)) exatos.set(n, r.operacao);
        }
        return { exatos, padroes };
    }
    let mapa = regrasDeLayer();
    function opDaLayer(layer) {
        const l = String(layer || '').trim().toUpperCase();
        if (mapa.exatos.has(l)) return mapa.exatos.get(l);
        for (const [re, op] of mapa.padroes) if (re.test(l)) return op;
        const lv = /_LV$/.test(l) ? '*' : '';                                              // sem regra: pelo nome (TASK-269)
        return /INSTALANDO/.test(l) ? lv + 'I' : /REMOVENDO/.test(l) ? lv + 'R' : /REALOCANDO|REAPLICANDO/.test(l) ? lv + 'M' : '';
    }
    function layerDaOp(op) {
        for (const [l, o] of mapa.exatos) if (o === op) return l;
        return PADRAO[op];
    }

    // ── desenho ──
    const ehTexto = r => !!r && (r.type === 'TEXT' || r.type === 'MTEXT');
    const textoDe = r => { try { return (typeof apClean === 'function' ? apClean(textRaw(r)) : [String(val(r, 1) || '')]).join(' / '); } catch (e) { return ''; } };
    const handleDe = r => String(val(r, 5) || '');
    function criarLayer(nome, op) {
        if (nome === '0' || (typeof layers !== 'undefined' && layers[nome])) return;
        try {
            const a = section(data, 'TABLES'), i = a.findIndex(r => r.type === 'TABLE' && val(r, 2) === 'LAYER'), j = a.findIndex((r, k) => k > i && r.type === 'ENDTAB');
            if (i < 0 || j < 0) throw new Error('sem tabela de layers');
            const cor = ACI[op] || 7;
            a.splice(j, 0, { type: 'LAYER', tags: [[0, 'LAYER'], [5, freshHandle()], [330, val(a[i], 5)], [100, 'AcDbSymbolTableRecord'], [100, 'AcDbLayerTableRecord'],
                [2, nome], [70, '0'], [62, String(cor)], [6, 'Continuous']] });
            layers[nome] = { color: cor, lt: 'CONTINUOUS' };
        } catch (e) {
            if (typeof noteLayer === 'function') noteLayer(nome);
        }
    }
    function moverPara(rs, opDestino) {
        const alvo = opDestino === '0' ? '0' : layerDaOp(opDestino);
        if (!alvo) return 0;
        let n = 0;
        snapshot();
        criarLayer(alvo, opDestino);
        for (const r of rs) {
            if (!items.includes(r) || String(val(r, 8, '0')) === alvo) continue;
            setTag(r, 8, alvo);
            if (typeof role === 'function' && role(r) === 'PECA') {                           // nota AP: o grupo acompanha a operação
                const t = r.tags.find(x => x[0] === 1000 && /^G=[mira]$/.test(String(x[1])));
                if (t) t[1] = 'G=' + (GRUPO[String(opDestino).replace('*', '')] || 'm');
            }
            n++;
        }
        refresh(true);
        listar();
        return n;
    }
    function alternarLV(rs) {
        const grupos = new Map();
        let fora = 0;
        for (const r of rs) {
            const op = opDaLayer(val(r, 8, '0'));
            if (!op) { fora++; continue; }
            const novo = op.startsWith('*') ? op.slice(1) : '*' + op;
            if (!grupos.has(novo)) grupos.set(novo, []);
            grupos.get(novo).push(r);
        }
        let n = 0;
        for (const [op, lista] of grupos) n += moverPara(lista, op);
        return { n, fora };
    }

    // ── painel ──
    let aberto = false, aba = 'I', destino = 'I', apontar = false, analiseAntes = null, filtro = '';
    const escolhidos = new Set();                                                       // handles selecionados na lista
    const el = (tag, attrs, filhos) => {
        const n = document.createElement(tag);
        Object.entries(attrs || {}).forEach(([k, v]) => { if (k === 'text') n.textContent = v; else n.setAttribute(k, v); });
        (filhos || []).forEach(f => n.append(f));
        return n;
    };
    const botao = (texto, onclick, attrs) => { const b = el('button', Object.assign({ type: 'button', text: texto }, attrs || {})); b.onclick = onclick; return b; };
    const dizer = t => { try { msg(t); } catch (e) { /* sem barra de mensagens */ } aviso.textContent = t; };
    const painel = el('section', { id: 'auditarLayers', hidden: '', role: 'dialog', 'aria-label': 'Layers (AuditaLayers)' });
    const estilo = el('style', { text: `
 #auditarLayers{position:absolute;z-index:23;top:8px;left:8px;width:min(470px,calc(100% - 16px));max-height:calc(100% - 16px);display:flex;flex-direction:column;color:#e4e8ee;background:#222a35;border:1px solid #65758a;border-radius:8px;box-shadow:0 6px 20px #0008;font:13px system-ui,sans-serif}
 #auditarLayers[hidden]{display:none}
 #auditarLayers .al-barra{display:flex;align-items:center;gap:8px;padding:7px 10px;background:#303b49;border-radius:8px 8px 0 0}
 #auditarLayers h3{margin:0;flex:1;font-size:15px;color:#ffbf65}
 #auditarLayers .al-corpo{display:grid;gap:7px;padding:8px 10px;min-height:0;overflow:auto}
 #auditarLayers .al-linha{display:flex;flex-wrap:wrap;gap:5px;align-items:center}
 #auditarLayers button,#auditarLayers input[type=search]{font:inherit;color:#eee;background:#10151c;border:1px solid #526174;border-radius:5px;padding:4px 7px;min-height:28px}
 #auditarLayers button{cursor:pointer} #auditarLayers button[aria-pressed=true]{background:#37506b;border-color:#8ab4df;font-weight:600}
 #auditarLayers .al-op{border-left:5px solid var(--c)}
 #auditarLayers [role=tablist] button{border-radius:5px 5px 0 0}
 #auditarLayers table{width:100%;border-collapse:collapse;font-size:12px}
 #auditarLayers th,#auditarLayers td{text-align:left;padding:3px 4px;border-bottom:1px solid #3a4757;vertical-align:top}
 #auditarLayers tbody tr{cursor:pointer} #auditarLayers tbody tr[aria-selected=true]{background:#37506b}
 #auditarLayers .al-tabela{max-height:300px;overflow:auto;border:1px solid #46566b;border-radius:6px}
 #auditarLayers .al-aviso{min-height:1.2em;color:#ffd7a6;margin:0}
 #auditarLayers .al-dim{color:#9fb0c4;font-size:12px}
 #auditarLayers button:focus-visible,#auditarLayers input:focus{outline:2px solid #8ab4df;outline-offset:1px}
 #auditarlayers-botao[aria-pressed=true]{background:#37506b}
 @media (max-width:700px){#auditarLayers{top:auto;bottom:8px;max-height:60%}}
` });
    const titulo = el('h3', { text: 'Layers (AuditaLayers)' });
    const aviso = el('p', { class: 'al-aviso', 'aria-live': 'polite' });
    const abasEl = el('div', { class: 'al-linha', role: 'tablist' });
    const tabela = el('table');
    const busca = el('input', { type: 'search', placeholder: 'Filtrar texto ou layer', 'aria-label': 'Filtrar' });
    busca.oninput = () => { filtro = busca.value.trim().toUpperCase(); listar(); };
    const destinos = el('div', { class: 'al-linha', role: 'radiogroup', 'aria-label': 'Operação de destino' });
    const btApontar = botao('Apontar no desenho', () => definirApontar(!apontar), { 'aria-pressed': 'false', title: 'Cada texto clicado no desenho vai para a layer do destino (Esc sai). Teclas: I R M · L linha viva · 0 tirar' });
    function sincDestinos() {
        destinos.replaceChildren(el('span', { class: 'al-dim', text: 'Destino:' }));
        for (const o of OPS.concat(['0'])) {
            const b = botao(o, () => { destino = o; sincDestinos(); dizer('Destino: ' + NOME[o] + ' → layer ' + (o === '0' ? '0' : layerDaOp(o))); },
                { class: 'al-op', role: 'radio', 'aria-checked': String(destino === o), 'aria-pressed': String(destino === o), title: NOME[o] + ' → ' + (o === '0' ? '0' : layerDaOp(o)) });
            b.style.setProperty('--c', COR[o]); destinos.append(b);
        }
    }
    function selecionados() { return textos().filter(r => escolhidos.has(handleDe(r))); }
    const acoes = el('div', { class: 'al-linha' }, [
        botao('Mover selecionados', () => { const rs = selecionados(); if (!rs.length) return dizer('Selecione textos na lista (ou use «Apontar no desenho»).'); const n = moverPara(rs, destino); escolhidos.clear(); listar(); dizer(n + ' texto(s) movido(s) para ' + (destino === '0' ? 'a layer 0' : layerDaOp(destino)) + '.'); }),
        botao('Alternar LV', () => { const rs = selecionados(); if (!rs.length) return dizer('Selecione textos na lista.'); const r = alternarLV(rs); escolhidos.clear(); listar(); dizer(r.n + ' texto(s) alternado(s) entre linha morta e viva' + (r.fora ? ' · ' + r.fora + ' fora das layers do projeto: defina a operação antes' : '') + '.'); }),
        btApontar,
        botao('Atualizar', () => { mapa = regrasDeLayer(); listar(); dizer('Lista atualizada com as regras do projeto.'); })]);
    const cabecalho = el('div', { class: 'al-barra' }, [titulo, botao('×', () => abrir(false), { 'aria-label': 'Fechar', title: 'Fechar' })]);
    painel.append(cabecalho, el('div', { class: 'al-corpo' }, [abasEl, busca, el('div', { class: 'al-tabela' }, [tabela]), destinos, acoes,
        el('p', { class: 'al-dim', text: 'A operação vem da layer pelas regras do projeto. Mover troca só a layer do texto (layer nova é criada com a cor da AuditaLayers); Ctrl+Z desfaz. O Leitor e o «Enviar ao OrçaCore» passam a ler a operação marcada.' }),
        aviso]));
    painel.addEventListener('keydown', e => e.stopPropagation());
    painel.addEventListener('keyup', e => e.stopPropagation());

    function textos() { return items.filter(r => ehTexto(r) && !(typeof role === 'function' && role(r) === 'GUIA')); }
    function abaDe(r) { const op = opDaLayer(val(r, 8, '0')); return op ? op.replace('*', '') : 'F'; }
    function listar() {
        if (!aberto) return;
        const todos = textos(), cont = { I: 0, R: 0, M: 0, F: 0 };
        for (const r of todos) cont[abaDe(r)]++;
        abasEl.replaceChildren(...ABAS.map(([k, t]) => botao(t + ' (' + cont[k] + ')', () => { aba = k; escolhidos.clear(); listar(); }, { role: 'tab', 'aria-selected': String(aba === k), 'aria-pressed': String(aba === k) })));
        const linhas = todos.filter(r => abaDe(r) === aba).map(r => ({ r, t: textoDe(r), l: String(val(r, 8, '0')), op: opDaLayer(val(r, 8, '0')) }))
            .filter(x => !filtro || x.t.toUpperCase().includes(filtro) || x.l.toUpperCase().includes(filtro));
        const todas = el('input', { type: 'checkbox', 'aria-label': 'Selecionar todos' });
        todas.checked = linhas.length > 0 && linhas.every(x => escolhidos.has(handleDe(x.r)));
        todas.onchange = () => { for (const x of linhas) { if (todas.checked) escolhidos.add(handleDe(x.r)); else escolhidos.delete(handleDe(x.r)); } listar(); redesenhar(); };
        const corpo = el('tbody');
        const LIM = 800;
        for (const x of linhas.slice(0, LIM)) {
            const h = handleDe(x.r), sel = escolhidos.has(h);
            const chk = el('input', { type: 'checkbox', 'aria-label': 'Selecionar ' + x.t });
            chk.checked = sel;
            const tr = el('tr', { 'aria-selected': String(sel) }, [el('td', {}, [chk]), el('td', { text: x.t.slice(0, 80) }), el('td', { text: x.l }), el('td', { text: x.op ? x.op + (x.op.startsWith('*') ? ' LV' : '') : 'Fora' })]);
            tr.onclick = e => {
                if (e.target !== chk) chk.checked = !chk.checked;
                if (chk.checked) escolhidos.add(h); else escolhidos.delete(h);
                tr.setAttribute('aria-selected', String(chk.checked));
                if (chk.checked && e.target !== chk) irPara(x.r);
                redesenhar();
            };
            corpo.append(tr);
        }
        tabela.replaceChildren(el('thead', {}, [el('tr', {}, [el('th', {}, [todas]), el('th', { text: 'Texto' }), el('th', { text: 'Layer' }), el('th', { text: 'Operação' })])]), corpo);
        if (linhas.length > LIM) corpo.append(el('tr', {}, [el('td', { colspan: '4', class: 'al-dim', text: 'Mostrando ' + LIM + ' de ' + linhas.length + ': use o filtro.' })]));
        if (!linhas.length) corpo.append(el('tr', {}, [el('td', { colspan: '4', class: 'al-dim', text: 'Nenhum texto nesta aba.' })]));
    }
    function irPara(r) {
        try {
            const p = pt(r), [sx, sy] = screen(p);
            ox += W / 2 - sx; oy += H / 2 - sy; redesenhar();
        } catch (e) { /* sem posição */ }
    }
    const redesenhar = () => { try { draw(false); } catch (e) { /* tela ainda não pronta */ } };

    // marca os selecionados por cima do desenho
    const drawAntes = draw;
    draw = function (rebuild) {
        drawAntes(rebuild);
        if (!aberto || !escolhidos.size || typeof paths === 'undefined') return;
        ctx.save();
        ctx.setTransform(devicePixelRatio, 0, 0, devicePixelRatio, 0, 0);
        ctx.strokeStyle = '#ffd24a'; ctx.lineWidth = 2;
        for (const a of paths) {
            if (!ehTexto(a.r) || !escolhidos.has(handleDe(a.r))) continue;
            try { for (const q of hitQuads29(a)) { ctx.beginPath(); q.forEach((v, i) => i ? ctx.lineTo(v[0], v[1]) : ctx.moveTo(v[0], v[1])); ctx.closePath(); ctx.stroke(); } } catch (e) { /* sem contorno */ }
        }
        ctx.restore();
    };

    // ── «Apontar no desenho» (ORC_LAYER_NOTA do plugin) ──
    function textoEm(x, y) {
        let melhor = null, bd = 10;
        for (const a of nearby29(x, y, 14)) {
            if (a.text === null || !ehTexto(a.r)) continue;
            for (const q of hitQuads29(a)) {
                const z = q.map((p, i) => { const b = q[(i + 1) % 4]; return (b[0] - p[0]) * (y - p[1]) - (b[1] - p[1]) * (x - p[0]); });
                if (z.every(v => v >= 0) || z.every(v => v <= 0)) return a.r;
                const d = Math.min(...q.map((p, i) => segDist([x, y], p, q[(i + 1) % 4])));
                if (d < bd) { bd = d; melhor = a.r; }
            }
        }
        return melhor;
    }
    function definirApontar(on) {
        apontar = on; btApontar.setAttribute('aria-pressed', String(on));
        cv.style.cursor = on ? 'crosshair' : '';
        dizer(on ? 'Clique nos textos: cada um vai para ' + (destino === '0' ? 'a layer 0' : layerDaOp(destino)) + '. Teclas I R M · L linha viva · 0 tirar · Esc sai.' : 'Apontar desligado.');
    }
    const pai = cv.parentElement;
    let toque = null;
    pai.addEventListener('pointerdown', e => {
        if (!aberto || !apontar || e.target !== cv || (e.pointerType === 'mouse' && e.button !== 0)) return;
        e.stopImmediatePropagation(); e.preventDefault();
        toque = { x: e.offsetX, y: e.offsetY, id: e.pointerId };
    }, true);
    pai.addEventListener('pointerup', e => {
        if (!toque || e.pointerId !== toque.id) return;
        e.stopImmediatePropagation();
        const t = toque; toque = null;
        if (Math.hypot(e.offsetX - t.x, e.offsetY - t.y) > 6) return;
        const r = textoEm(t.x, t.y);
        if (!r) return dizer('Clique sobre um texto.');
        const n = moverPara([r], destino);
        dizer(n ? '«' + textoDe(r).slice(0, 40) + '» → ' + (destino === '0' ? 'layer 0' : layerDaOp(destino)) : 'Este texto já está nessa layer.');
    }, true);
    document.addEventListener('keydown', e => {
        if (!aberto || !apontar) return;
        const alvo = e.target && e.target.tagName;
        if (alvo === 'INPUT' || alvo === 'TEXTAREA' || alvo === 'SELECT' || e.ctrlKey || e.metaKey || e.altKey) return;
        const k = e.key.toUpperCase(), parar = () => { e.stopImmediatePropagation(); e.preventDefault(); };
        if (k === 'ESCAPE') { parar(); definirApontar(false); }
        else if (['I', 'R', 'M'].includes(k)) { parar(); destino = (destino.startsWith('*') ? '*' : '') + k; sincDestinos(); definirApontar(true); }
        else if (k === 'L' && destino !== '0') { parar(); destino = destino.startsWith('*') ? destino.slice(1) : '*' + destino; sincDestinos(); definirApontar(true); }
        else if (k === '0') { parar(); destino = '0'; sincDestinos(); definirApontar(true); }
    }, true);

    // ── abrir/fechar ──
    let botaoTopo = null;
    function abrir(on) {
        aberto = on; painel.hidden = !on;
        if (botaoTopo) botaoTopo.setAttribute('aria-pressed', String(on));
        if (typeof analysisOn !== 'undefined') {                                          // o colorido da AL fica ligado com o painel aberto
            if (on) { analiseAntes = analysisOn; analysisOn = true; } else if (analiseAntes !== null) { analysisOn = analiseAntes; analiseAntes = null; }
        }
        if (!on) { definirApontar(false); escolhidos.clear(); }
        else { mapa = regrasDeLayer(); sincDestinos(); listar(); }
        draw(true);
    }
    function montar() {
        const main = cv.closest('main') || document.body;
        document.head.append(estilo);
        main.append(painel);
        botaoTopo = el('button', { id: 'auditarlayers-botao', type: 'button', text: 'Layers (AL)', 'aria-pressed': 'false', title: 'Auxiliar da AuditaLayers: marcar textos como instalando, removendo, reaplicando (e LV) para o Leitor' });
        botaoTopo.onclick = () => abrir(!aberto);
        const ref = document.getElementById('montarprojeto-botao');
        const topo = document.getElementById('quick262') || document.querySelector('header');
        if (ref && ref.parentNode) ref.after(botaoTopo); else if (topo) topo.append(botaoTopo);
        sincDestinos();
    }
    window.OrcaViewLayers = { abrir: on => abrir(on !== false), opDaLayer, layerDaOp, moverPara, alternarLV, regrasDeLayer: () => (mapa = regrasDeLayer()) };
    montar();
})();
