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
 * TASK-272 — aba «Suspeitos»: aponta sozinha as anotações prováveis de estarem na layer errada e sugere a operação (anotação de poste em layer
 * «Fora» perto de um símbolo de poste; nota com operação diferente das outras do mesmo poste; cor da entidade que contradiz a layer; texto em layer
 * de operação que nenhuma regra do projeto classifica). «Aceitar» move para a layer sugerida; «Aceitar todas» faz tudo num só Ctrl+Z.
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
    const ABAS = [['S', 'Suspeitos'], ['I', 'Instalando'], ['R', 'Removendo'], ['M', 'Reaplicando'], ['F', 'Fora']];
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
    function moverPara(rs, opDestino, opcoes) {
        const alvo = opDestino === '0' ? '0' : layerDaOp(opDestino);
        if (!alvo) return 0;
        let n = 0;
        if (!(opcoes && opcoes.semSnapshot)) snapshot();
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
        cache = null;
        if (!(opcoes && opcoes.silencioso)) { refresh(true); listar(); }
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

    // ── suspeitos (TASK-272) ──
    const PARAM_CHAVE = 'orcaview-suspeitos-v1';
    const MOTIVOS = { poste: 'Anotação de poste fora de operação', oper: 'Operação diferente das outras notas do poste', cor: 'Cor do texto contradiz a layer', regra: 'Em layer de operação, mas sem regra' };
    let param = { tol: 3, poste: true, oper: true, cor: true, regra: true };
    try { const g = JSON.parse(localStorage.getItem(PARAM_CHAVE) || 'null'); if (g && typeof g === 'object') param = Object.assign(param, { tol: Math.min(20, Math.max(0.5, Number(g.tol) || 3)), poste: g.poste !== false, oper: g.oper !== false, cor: g.cor !== false, regra: g.regra !== false }); } catch (e) { /* sem armazenamento */ }
    const gravarParam = () => { try { localStorage.setItem(PARAM_CHAVE, JSON.stringify(param)); } catch (e) { /* sem armazenamento */ } };
    const ignorados = new Set();                                                       // handles ignorados nesta sessão
    let semRegra = new Set(), cache = null, cacheSig = '';
    const ACI_OP = { 1: 'I', 12: '*I', 6: 'R', 212: '*R', 5: 'M', 172: '*M' };
    const HEX_OP = {}; for (const o of OPS) HEX_OP[parseInt(COR[o].slice(1), 16)] = o;
    const base = op => String(op || '').replace('*', '');
    function opDaCor(r) {
        const aci = num(r, 62, 256);
        if (aci !== 256 && ACI_OP[aci]) return ACI_OP[aci];
        const t = r.tags.find(x => x[0] === 420);
        return t ? (HEX_OP[+t[1]] || '') : '';
    }
    const RUIDO = [/^\s*[XY]\s*:/i, /^[\d\s.,:/+-]+$/, /\d\s*m\s*$/i, /^\(?P\d+\)?$/i, /^F\.?P\d+/i];                // coordenadas, cotas, metragem de cabo, rótulos P1
    const ruido = linhas => linhas.every(l => RUIDO.some(re => re.test(l)));
    function regexesDeTexto() {
        const out = [];
        try {
            const pk = typeof pacoteObraCad !== 'undefined' ? pacoteObraCad : null;
            for (const r of (pk && pk.processamento) || []) if (r && r.ativa !== false && r.texto_regex && r.modo === 'DEFINIR' && r.operacao !== '0') out.push(r.texto_regex);
            for (const r of (pk && pk.classificacao) || []) if (r && r.ativa !== false && r.ativo_regex && /^(POSTE|ESTRUTURA)$/.test(r.entidade || '')) out.push(r.ativo_regex);
        } catch (e) { /* sem regras */ }
        return out.map(x => { try { return new RegExp(x, 'i'); } catch (e) { return null; } }).filter(Boolean);
    }
    const linhasDe = r => { try { return typeof apClean === 'function' ? apClean(textRaw(r)) : [String(val(r, 1) || '')]; } catch (e) { return []; } };
    function detectar() {
        const todos = textos();
        const simb = [];
        for (const r of items) if ((r.type === 'INSERT' || r.type === 'CIRCLE') && !(typeof nid === 'function' && nid(r))) { const q = pt(r); simb.push({ x: q[0], y: q[1], layer: String(val(r, 8, '0')) }); }
        const hs = todos.map(r => num(r, 40, 1)).sort((a, b) => a - b), mediana = hs.length ? hs[hs.length >> 1] : 1;
        const cel = Math.max(1, mediana * param.tol * 2), grade = new Map();
        for (const q of simb) { const k = Math.floor(q.x / cel) + ',' + Math.floor(q.y / cel); if (!grade.has(k)) grade.set(k, []); grade.get(k).push(q); }
        // símbolo mais perto da CAIXA do texto (aprox.: do ponto de inserção para a direita e para baixo no MTEXT, para cima no TEXT), até `raio`
        const maisPerto = (x, y, raio, caixa) => {
            const cx0 = caixa ? caixa[0] : x, cy0 = caixa ? caixa[1] : y, cx1 = caixa ? caixa[2] : x, cy1 = caixa ? caixa[3] : y;
            let m = null, bd = raio;
            const c0 = Math.floor((cx0 - raio) / cel), c1 = Math.floor((cx1 + raio) / cel), d0 = Math.floor((cy0 - raio) / cel), d1 = Math.floor((cy1 + raio) / cel);
            for (let cx = c0; cx <= c1; cx++) for (let cy = d0; cy <= d1; cy++) for (const q of grade.get(cx + ',' + cy) || []) {
                const dx = Math.max(cx0 - q.x, 0, q.x - cx1), dy = Math.max(cy0 - q.y, 0, q.y - cy1), d = Math.hypot(dx, dy);
                if (d <= bd) { bd = d; m = q; }
            }
            return m;
        };
        const regs = regexesDeTexto();
        const info = todos.map(r => {
            const q = pt(r), h = num(r, 40, 1), op = opDaLayer(val(r, 8, '0')), ls = linhasDe(r);
            const w = Math.max(1, ...ls.map(l => l.length)) * h * 0.6, alt = Math.max(1, ls.length) * h * 1.4;
            const caixa = r.type === 'MTEXT' ? [q[0], q[1] - alt, q[0] + w, q[1]] : [q[0], q[1], q[0] + w, q[1] + h];
            return { r, x: q[0], y: q[1], h, op, linhas: ls, caixa, sim: maisPerto(q[0], q[1], param.tol * h, caixa) };
        });
        const grupos = new Map();                                                       // símbolo → notas com operação
        for (const t of info) if (t.sim && t.op) { if (!grupos.has(t.sim)) grupos.set(t.sim, []); grupos.get(t.sim).push(t); }
        const maioria = lista => {
            const c = {}; for (const t of lista) c[t.op] = (c[t.op] || 0) + 1;
            const ord = Object.entries(c).sort((a, b) => b[1] - a[1]);
            return ord.length && (ord.length === 1 || ord[0][1] > ord[1][1]) ? ord[0][0] : '';
        };
        const out = [];
        for (const t of info) {
            const h = handleDe(t.r);
            if (!h || ignorados.has(h)) continue;
            const base_ = { r: t.r, handle: h, texto: t.linhas.join(' / '), layer: String(val(t.r, 8, '0')), op: t.op };
            let s = null;
            if (param.poste && !t.op && t.linhas.length && !ruido(t.linhas)) {
                const casa = t.linhas.some(l => regs.some(re => re.test(l)));
                const longe = simb.length ? maisPerto(t.x, t.y, param.tol * t.h * 6, t.caixa) : null;
                if (t.sim || (casa && (longe || !simb.length))) {
                    const alvo = t.sim || longe, grupo = alvo ? (grupos.get(alvo) || []) : [];
                    s = Object.assign(base_, { motivo: 'poste', sugestao: maioria(grupo) || (alvo ? opDaLayer(alvo.layer) : '') || '', confirmar: false });
                }
            }
            if (!s && param.oper && t.op && t.sim) {
                const grupo = grupos.get(t.sim) || [], mj = grupo.length > 2 ? maioria(grupo) : '';
                if (mj && mj !== t.op && (base(mj) === base(t.op) || (base(t.op) === 'R' && base(mj) === 'I' && grupo.filter(x => base(x.op) === 'R').length === 1)))
                    s = Object.assign(base_, { motivo: 'oper', sugestao: mj, confirmar: true });
            }
            if (!s && param.cor && t.op) {
                const oc = opDaCor(t.r);
                if (oc && oc !== t.op) s = Object.assign(base_, { motivo: 'cor', sugestao: oc, confirmar: false });
            }
            if (!s && param.regra && t.op && semRegra.has(h)) s = Object.assign(base_, { motivo: 'regra', sugestao: '', confirmar: false });
            if (s) out.push(s);
        }
        return out;
    }
    const assinatura = () => items.length + ':' + (typeof history !== 'undefined' ? history.length : 0) + ':' + (typeof future !== 'undefined' ? future.length : 0) + ':' + JSON.stringify(param) + ':' + ignorados.size + ':' + semRegra.size;
    function suspeitos() {
        const sig = assinatura();
        if (cache && sig === cacheSig) return cache;
        cache = detectar(); cacheSig = sig;
        return cache;
    }
    // 4º motivo: o Leitor do projeto (lerObraCad) não classifica o texto, embora a layer diga a operação. Assíncrono; o resultado fica em cache.
    async function analisar() {
        semRegra = new Set();
        try {
            if (param.regra && typeof lerObraCad === 'function' && typeof pacoteObraCad !== 'undefined') {
                const lista = [], dono = [];
                for (const r of textos()) {
                    if (!opDaLayer(val(r, 8, '0'))) continue;
                    const ls = linhasDe(r);
                    ls.forEach((l, k) => { lista.push({ texto: l, layer: String(val(r, 8, '0')), cor: '#ffffff', pagina: 1, _x: 0, _y: 0, _fonte: lista.length, _ordem: k, _trecho: l }); dono.push(r); });
                }
                if (lista.length && lista.length <= 20000) {
                    const perfil = (typeof regrasObraCad !== 'undefined' && regrasObraCad.carregar()) || {};
                    const t = await lerObraCad(lista, perfil.processamento ?? pacoteObraCad.processamento, perfil.classificacao ?? pacoteObraCad.classificacao);
                    const ok = new Set();
                    (t.exportados || []).forEach((x, i) => { if (x && x.entidade && x.entidade !== '0') ok.add(dono[i]); });
                    const porTexto = new Map();
                    dono.forEach((r, i) => { const h = handleDe(r); if (!porTexto.has(h)) porTexto.set(h, false); if (ok.has(r) && (t.exportados[i] || {}).entidade !== '0') porTexto.set(h, true); });
                    for (const [h, classificado] of porTexto) if (!classificado) semRegra.add(h);
                }
            }
        } catch (e) { semRegra = new Set(); }
        cache = null;
        return suspeitos();
    }
    function aceitarLista(lista) {
        const grupos = new Map();
        for (const x of lista) { if (!x.sugestao) continue; if (!grupos.has(x.sugestao)) grupos.set(x.sugestao, []); grupos.get(x.sugestao).push(x.r); }
        if (!grupos.size) return 0;
        snapshot();                                                                      // um único Ctrl+Z desfaz tudo
        let n = 0;
        for (const [op, rs] of grupos) n += moverPara(rs, op, { semSnapshot: true, silencioso: true });
        cache = null; refresh(true); listar();
        return n;
    }

    // ── painel ──
    let aberto = false, aba = 'I', destino = 'I', apontar = false, analiseAntes = null, filtro = '', atualS = -1;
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
    const resumoS = el('div', { class: 'al-linha', hidden: '' });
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
    painel.append(cabecalho, el('div', { class: 'al-corpo' }, [abasEl, resumoS, busca, el('div', { class: 'al-tabela' }, [tabela]), destinos, acoes,
        el('p', { class: 'al-dim', text: 'A operação vem da layer pelas regras do projeto. Mover troca só a layer do texto (layer nova é criada com a cor da AuditaLayers); Ctrl+Z desfaz. O Leitor e o «Enviar ao OrçaCore» passam a ler a operação marcada.' }),
        aviso]));
    painel.addEventListener('keydown', e => {
        e.stopPropagation();
        if (aba !== 'S' || e.ctrlKey || e.metaKey || e.altKey) return;
        const alvo = e.target && e.target.tagName;
        if (alvo === 'INPUT' || alvo === 'TEXTAREA' || alvo === 'SELECT' || alvo === 'SUMMARY') return;
        const k = e.key.toUpperCase();
        if (k === 'ENTER' && alvo === 'BUTTON') return;                                  // Enter num botão = clicar nele
        const { lista, x } = suspeitoAtual();
        if (k === 'N' || k === 'ENTER') {
            e.preventDefault();
            if (!lista.length) return;
            atualS = (atualS + 1) % lista.length; marcarLinhaS(); irPara(lista[atualS].r);
            const tr = tabela.querySelector('tbody tr[data-i="' + atualS + '"]'); if (tr) { tr.focus(); tr.scrollIntoView({ block: 'nearest' }); }
        } else if (k === 'A' && x) { e.preventDefault(); if (x.sugestao) aceitarLista([x]); else dizer('Este suspeito não tem sugestão.'); }
        else if (k === 'X' && x) { e.preventDefault(); ignorados.add(x.handle); cache = null; listar(); redesenhar(); }
    });
    painel.addEventListener('keyup', e => e.stopPropagation());

    function textos() { return items.filter(r => ehTexto(r) && !(typeof role === 'function' && role(r) === 'GUIA')); }
    function abaDe(r) { const op = opDaLayer(val(r, 8, '0')); return op ? op.replace('*', '') : 'F'; }
    const motivoDe = x => MOTIVOS[x.motivo] + (x.confirmar ? ' (confirmar)' : '');
    function listar() {
        if (!aberto) return;
        const todos = textos(), cont = { S: 0, I: 0, R: 0, M: 0, F: 0 };
        for (const r of todos) cont[abaDe(r)]++;
        const susp = suspeitos();
        cont.S = susp.length;
        atualizarContador();
        abasEl.replaceChildren(...ABAS.map(([k, t]) => botao(t + ' (' + cont[k] + ')', () => { aba = k; escolhidos.clear(); listar(); }, { role: 'tab', 'aria-selected': String(aba === k), 'aria-pressed': String(aba === k) })));
        resumoS.hidden = true;
        if (aba === 'S') return listarSuspeitos(susp);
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
    function listarSuspeitos(susp) {
        const lista = susp.filter(x => !filtro || x.texto.toUpperCase().includes(filtro) || x.layer.toUpperCase().includes(filtro));
        if (atualS >= lista.length) atualS = lista.length - 1;
        const prontas = lista.filter(x => x.sugestao && !x.confirmar);
        const corpo = el('tbody');
        const LIM = 400;
        lista.slice(0, LIM).forEach((x, i) => {
            const tr = el('tr', { tabindex: '0', 'aria-selected': String(i === atualS), 'data-i': String(i) });
            const ac = botao('Aceitar', () => { if (aceitarLista([x])) dizer('«' + x.texto.slice(0, 40) + '» → ' + layerDaOp(x.sugestao)); }, { title: x.sugestao ? 'Move para ' + layerDaOp(x.sugestao) : 'Sem sugestão: escolha a operação na aba Fora/destino', 'aria-label': 'Aceitar sugestão' });
            ac.disabled = !x.sugestao;
            const ig = botao('Ignorar', () => { ignorados.add(x.handle); cache = null; listar(); redesenhar(); }, { 'aria-label': 'Ignorar' });
            [ac, ig].forEach(b => b.addEventListener('click', e => e.stopPropagation()));
            tr.append(el('td', { text: x.texto.slice(0, 60) }), el('td', { text: x.layer }), el('td', { text: motivoDe(x) }),
                el('td', { text: x.sugestao ? x.sugestao + (x.sugestao.startsWith('*') ? ' LV' : '') : '—' }), el('td', {}, [ac, ig]));
            tr.onclick = () => { atualS = i; marcarLinhaS(); irPara(x.r); };
            corpo.append(tr);
        });
        if (!lista.length) corpo.append(el('tr', {}, [el('td', { colspan: '5', class: 'al-dim', text: 'Nenhum suspeito. As layers parecem coerentes com as notas e as cores.' })]));
        if (lista.length > LIM) corpo.append(el('tr', {}, [el('td', { colspan: '5', class: 'al-dim', text: 'Mostrando ' + LIM + ' de ' + lista.length + ': use o filtro.' })]));
        const todas = botao('Aceitar todas as sugestões (' + prontas.length + ')', () => {
            if (!prontas.length) return dizer('Nada a aceitar: os suspeitos «confirmar» e sem sugestão ficam para você decidir.');
            const n = aceitarLista(prontas); dizer(n + ' texto(s) movido(s). Ctrl+Z desfaz tudo de uma vez.');
        }, { title: 'Move todos que têm sugestão (menos os «confirmar») num único passo' });
        todas.disabled = !prontas.length;
        const cfg = el('details', { class: 'al-cfg' }, [el('summary', { text: '⚙ Parâmetros' })]);
        const tol = el('input', { type: 'number', min: '0.5', max: '20', step: '0.5', value: String(param.tol), 'aria-label': 'Tolerância (alturas de texto)', style: 'width:70px' });
        tol.onchange = () => { param.tol = Math.min(20, Math.max(0.5, Number(tol.value) || 3)); gravarParam(); cache = null; listar(); };
        cfg.append(el('label', {}, [document.createTextNode('Perto do poste: '), tol, document.createTextNode(' × altura do texto')]));
        for (const k of ['poste', 'oper', 'cor', 'regra']) {
            const c = el('input', { type: 'checkbox' }); c.checked = param[k];
            c.onchange = () => { param[k] = c.checked; gravarParam(); cache = null; if (k === 'regra') analisar().then(() => listar()); else listar(); };
            cfg.append(el('label', { style: 'display:block' }, [c, document.createTextNode(' ' + MOTIVOS[k])]));
        }
        tabela.replaceChildren(el('thead', {}, [el('tr', {}, ['Texto', 'Layer', 'Motivo', 'Sugestão', ''].map(t => el('th', { text: t })))]), corpo);
        resumoS.replaceChildren(todas, el('span', { class: 'al-dim', text: ' Teclas: N/Enter próximo · A aceitar · X ignorar (com o foco na lista)' }), cfg);
        resumoS.hidden = false;
    }
    function marcarLinhaS() { tabela.querySelectorAll('tbody tr[data-i]').forEach(tr => tr.setAttribute('aria-selected', String(+tr.getAttribute('data-i') === atualS))); }
    function suspeitoAtual() { const lista = suspeitos().filter(x => !filtro || x.texto.toUpperCase().includes(filtro) || x.layer.toUpperCase().includes(filtro)); return { lista, x: lista[atualS] }; }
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
    let botaoTopo = null, sigContador = '';
    function atualizarContador() {
        if (!botaoTopo) return;
        const n = suspeitos().length;
        botaoTopo.textContent = 'Layers (AL)' + (n ? ' · ' + n : '');
    }
    function abrirSuspeitos() { aba = 'S'; atualS = -1; abrir(true); }
    function abrir(on) {
        aberto = on; painel.hidden = !on;
        if (botaoTopo) botaoTopo.setAttribute('aria-pressed', String(on));
        if (typeof analysisOn !== 'undefined') {                                          // o colorido da AL fica ligado com o painel aberto
            if (on) { analiseAntes = analysisOn; analysisOn = true; } else if (analiseAntes !== null) { analysisOn = analiseAntes; analiseAntes = null; }
        }
        if (!on) { definirApontar(false); escolhidos.clear(); }
        else { mapa = regrasDeLayer(); sincDestinos(); cache = null; listar(); analisar().then(() => { if (aberto) listar(); atualizarContador(); }); }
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
        setInterval(() => { if (document.hidden) return; const sig = items.length + ':' + (typeof history !== 'undefined' ? history.length : 0); if (sig !== sigContador) { sigContador = sig; atualizarContador(); analisar().then(() => { atualizarContador(); if (aberto) listar(); }); } }, 3000);
        setTimeout(() => analisar().then(atualizarContador), 1500);
    }
    window.OrcaViewLayers = { abrir: on => abrir(on !== false), abrirSuspeitos, suspeitos, analisar, aceitarSuspeitos: lista => aceitarLista(lista || suspeitos().filter(x => x.sugestao && !x.confirmar)), opDaLayer, layerDaOp, moverPara, alternarLV, regrasDeLayer: () => (mapa = regrasDeLayer()) };
    montar();
})();
