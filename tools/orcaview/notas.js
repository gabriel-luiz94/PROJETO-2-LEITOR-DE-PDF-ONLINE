/* OrçaView · «Notas» de correção (TASK-275) — marca correções direto no desenho e exporta o arquivo ORIGINAL com as notas.
 *
 * Ferramentas: balão de texto com seta, linha, polilinha, retângulo e mão livre (cor e espessura à escolha; padrão vermelho de revisão). Um só autor (o nome é pedido
 * na 1ª nota e lembrado neste navegador). As notas ficam num modelo à parte, pintadas por cima do desenho (não alteram o arquivo aberto) e numa cópia local (localStorage,
 * por arquivo). «Exportar com correções» grava um DXF com as notas numa layer própria (OC_CORRECAO): é o desenho aberto — o DXF, o DWG já convertido ou o PDF vetorizado
 * — mais as entidades das notas, cada uma com XDATA ORCACORE (id, tipo, autor, data), que é a marca que permitirá reler as notas no futuro. As entidades originais saem idênticas.
 * Com um PDF aberto pelo «Abrir PDF» também exporta o PDF ORIGINAL com as notas como anotações do PDF (TASK-276, pdf-lib embutida).
 *
 * Só usa globais do OrçaView (`cv`, `draw`, `world`, `screen`, `snap`, `data`, `items`, `source27`, `projectName27`, `outputDxf27`, `download27`, `name27`, `freshHandle`,
 * `modelOwner27`, `section`, `val`, `loadProject27`, `msg`…). Se faltar algo, não faz nada.
 */
(function () {
    'use strict';
    if (typeof cv === 'undefined' || typeof draw !== 'function' || typeof world !== 'function' || typeof screen !== 'function' || typeof outputDxf27 !== 'function' ||
        typeof section !== 'function' || typeof freshHandle !== 'function') return;

    const TIPOS = { balao: 'Balão com seta', linha: 'Linha', polilinha: 'Polilinha', retangulo: 'Retângulo', livre: 'Mão livre' };
    const AJUDA = {
        balao: 'Clique no ponto a corrigir (a seta aponta para ele), depois onde o balão fica e digite o texto (Ctrl+Enter confirma).',
        linha: 'Clique no início e no fim da linha.',
        polilinha: 'Clique os vértices; Enter ou segundo clique no mesmo lugar termina; Backspace volta um vértice.',
        retangulo: 'Clique em dois cantos opostos.',
        livre: 'Arraste para desenhar à mão livre (dois dedos movem e dão zoom).',
        selecionar: 'Clique numa nota para selecionar (Delete apaga).'
    };
    const LAYER = 'OC_CORRECAO', APP = 'ORCACORE';
    let notas = [], ferramenta = null, cor = '#ff2a2a', espessura = 2, autor = '', aberto = false, selecionada = null, rascunho = null, cursor = null, livreAtual = null;
    const desfazer = [], refazer = [];
    const r2 = n => Math.round(n * 100) / 100;
    const lerLocal = k => { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } };
    const gravarLocal = (k, v) => { try { localStorage.setItem(k, v); } catch (e) { /* sem armazenamento */ } };
    autor = lerLocal('orcaview-notas-autor');
    const chaveArquivo = () => 'orcaview-notas-v1:' + String(typeof projectName27 === 'string' ? projectName27 : '') + '|' + String((typeof source27 !== 'undefined' && source27 && source27.name) || '');
    const salvar = () => gravarLocal(chaveArquivo(), JSON.stringify(notas));
    function carregar() { try { const j = JSON.parse(lerLocal(chaveArquivo()) || '[]'); notas = Array.isArray(j) ? j.filter(n => n && TIPOS[n.tipo] && Array.isArray(n.pontos)) : []; } catch (e) { notas = []; } selecionada = null; desfazer.length = refazer.length = 0; }
    function mudar(fn) {
        desfazer.push(JSON.stringify(notas)); if (desfazer.length > 80) desfazer.shift(); refazer.length = 0;
        fn(); salvar(); listar(); redesenhar();
    }
    function voltar(de, para) { if (!de.length) return; para.push(JSON.stringify(notas)); notas = JSON.parse(de.pop()); selecionada = null; salvar(); listar(); redesenhar(); }
    const redesenhar = () => { try { draw(false); } catch (e) { /* tela ainda não pronta */ } };
    const novoId = () => 'N' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    const folhaDe = x => { try { const f = data.folhasPdf; if (!Array.isArray(f)) return 0; const i = f.findIndex(q => x >= q.x0 - 1e-6 && x <= q.x0 + q.w + 1e-6); return i < 0 ? 0 : i + 1; } catch (e) { return 0; } };

    // ── geometria do balão (em unidades do desenho; o topo-esquerdo da caixa é pontos[1], a ponta da seta é pontos[0]) ──
    let mede = null;
    function larguraTexto(t) {
        if (!mede) mede = document.createElement('canvas').getContext('2d');
        mede.font = '100px sans-serif';
        return mede.measureText(t).width / 100;
    }
    function layoutBalao(n) {
        const h = n.altura, pad = h * 0.6, linhas = String(n.texto || '').split('\n');
        const w = Math.max(h, ...linhas.map(l => larguraTexto(l) * h)) + 2 * pad, alto = linhas.length * h * 1.3 + 2 * pad - h * 0.3;
        const [x, y] = n.pontos[1];
        return { x0: x, y0: y - alto, x1: x + w, y1: y, w, alto, h, pad, linhas };
    }
    function pontaDaSeta(n, L) {                                                      // ponto da borda da caixa mais perto do alvo
        const [ax, ay] = n.pontos[0];
        return [Math.max(L.x0, Math.min(L.x1, ax)), Math.max(L.y0, Math.min(L.y1, ay))];
    }
    function setaFechada(de, para, h) {                                               // duas hastes da ponta, em 25° e comprimento ~0,9 h
        const ang = Math.atan2(de[1] - para[1], de[0] - para[0]), c = h * 0.9, a = 0.44;
        return [[para[0] + c * Math.cos(ang + a), para[1] + c * Math.sin(ang + a)], para, [para[0] + c * Math.cos(ang - a), para[1] + c * Math.sin(ang - a)]];
    }
    function simplificar(pts, tol) {                                                  // Douglas-Peucker
        if (pts.length < 3) return pts.slice();
        const dist = (p, a, b) => { const dx = b[0] - a[0], dy = b[1] - a[1], l2 = dx * dx + dy * dy, t = l2 ? Math.max(0, Math.min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / l2)) : 0; return Math.hypot(p[0] - a[0] - t * dx, p[1] - a[1] - t * dy); };
        const manter = new Array(pts.length).fill(false); manter[0] = manter[pts.length - 1] = true;
        const pilha = [[0, pts.length - 1]];
        while (pilha.length) {
            const [i, j] = pilha.pop();
            let m = -1, md = 0;
            for (let k = i + 1; k < j; k++) { const d = dist(pts[k], pts[i], pts[j]); if (d > md) { md = d; m = k; } }
            if (m >= 0 && md > tol) { manter[m] = true; pilha.push([i, m], [m, j]); }
        }
        return pts.filter((_, k) => manter[k]);
    }

    // ── tela ──
    const drawAntes = draw;
    draw = function (rebuild) {
        drawAntes(rebuild);
        if (aberto) pintar();
    };
    function tracar(pts, fechar) {
        ctx.beginPath();
        pts.map(screen).forEach((q, i) => i ? ctx.lineTo(q[0], q[1]) : ctx.moveTo(q[0], q[1]));
        if (fechar) ctx.closePath();
        ctx.stroke();
    }
    function pintarNota(n, destaque) {
        ctx.strokeStyle = ctx.fillStyle = destaque ? '#ffab55' : n.cor;
        ctx.lineWidth = (n.espessura || 2) + (destaque ? 1.5 : 0);
        if (n.tipo === 'linha' || n.tipo === 'polilinha' || n.tipo === 'livre') tracar(n.pontos, false);
        else if (n.tipo === 'retangulo') { const [a, b] = n.pontos; tracar([a, [b[0], a[1]], b, [a[0], b[1]]], true); }
        else if (n.tipo === 'balao') {
            const L = layoutBalao(n), p0 = screen([L.x0, L.y1]), p1 = screen([L.x1, L.y0]);
            ctx.save();
            ctx.fillStyle = 'rgba(16,21,28,.88)'; ctx.fillRect(p0[0], p0[1], p1[0] - p0[0], p1[1] - p0[1]);
            ctx.restore();
            ctx.strokeRect(p0[0], p0[1], p1[0] - p0[0], p1[1] - p0[1]);
            const ponta = pontaDaSeta(n, L);
            tracar([ponta, n.pontos[0]], false);
            tracar(setaFechada(ponta, n.pontos[0], L.h), false);
            ctx.fillStyle = destaque ? '#ffab55' : n.cor;
            ctx.font = (L.h * scale) + 'px sans-serif'; ctx.textBaseline = 'alphabetic';
            L.linhas.forEach((l, i) => { const q = screen([L.x0 + L.pad, L.y1 - L.pad - L.h * (0.9 + i * 1.3)]); ctx.fillText(l, q[0], q[1]); });
        }
    }
    function pintar() {
        ctx.save();
        ctx.setTransform(devicePixelRatio, 0, 0, devicePixelRatio, 0, 0);
        ctx.lineJoin = 'round'; ctx.lineCap = 'round'; ctx.setLineDash([]);
        for (const n of notas) pintarNota(n, n.id === selecionada);
        if (rascunho) {
            ctx.strokeStyle = cor; ctx.lineWidth = espessura; ctx.setLineDash([6, 4]);
            const pts = rascunho.pts.concat(cursor ? [cursor] : []);
            if (rascunho.tipo === 'retangulo' && pts.length === 2) { const [a, b] = pts; tracar([a, [b[0], a[1]], b, [a[0], b[1]]], true); }
            else if (rascunho.tipo === 'balao') { if (pts.length > 1) { tracar(pts.slice(0, 2), false); const q = screen(pts[1]); ctx.strokeRect(q[0], q[1], 90, 40); } }
            else if (pts.length > 1) tracar(pts, false);
            ctx.setLineDash([]);
        }
        if (livreAtual && livreAtual.length > 1) { ctx.strokeStyle = cor; ctx.lineWidth = espessura; tracar(livreAtual, false); }
        if (ferramenta && cursor) { const q = screen(cursor); ctx.strokeStyle = '#ffab55'; ctx.lineWidth = 1.5; ctx.strokeRect(q[0] - 5, q[1] - 5, 10, 10); }
        ctx.restore();
    }

    // ── mouse/toque (só com ferramenta escolhida; sem ela o OrçaView age como sempre) ──
    const mundo = (x, y, base) => {
        const w = world(x, y);
        try { const s = snap(w, base || null); if (s && Number.isFinite(s[0]) && Number.isFinite(s[1])) return [r2(s[0]), r2(s[1])]; } catch (e) { /* sem snap */ }
        return [r2(w[0]), r2(w[1])];
    };
    function distNota(n, x, y) {                                                       // distância em px (tela) da nota ao ponto
        const P = n.pontos.map(screen);
        let d = Infinity;
        const seg = (a, b) => { const dx = b[0] - a[0], dy = b[1] - a[1], l2 = dx * dx + dy * dy, t = l2 ? Math.max(0, Math.min(1, ((x - a[0]) * dx + (y - a[1]) * dy) / l2)) : 0; return Math.hypot(x - a[0] - t * dx, y - a[1] - t * dy); };
        if (n.tipo === 'balao') {
            const L = layoutBalao(n), a = screen([L.x0, L.y1]), b = screen([L.x1, L.y0]);
            if (x >= a[0] && x <= b[0] && y >= a[1] && y <= b[1]) return 0;
            return Math.min(seg(screen(pontaDaSeta(n, L)), P[0]), seg(a, [b[0], a[1]]), seg([b[0], a[1]], b), seg(b, [a[0], b[1]]), seg([a[0], b[1]], a));
        }
        if (n.tipo === 'retangulo') { const [a, b] = P, c = [b[0], a[1]], e = [a[0], b[1]]; return Math.min(seg(a, c), seg(c, b), seg(b, e), seg(e, a)); }
        for (let i = 1; i < P.length; i++) d = Math.min(d, seg(P[i - 1], P[i]));
        return d;
    }
    function notaEm(x, y) {
        let melhor = null, bd = 9;
        for (const n of notas) { const d = distNota(n, x, y); if (d < bd) { bd = d; melhor = n; } }
        return melhor;
    }
    function finalizar(n) {
        const caixa = n.tipo === 'balao' ? n.pontos[1] : n.pontos[0];
        mudar(() => { notas.push(Object.assign({ id: novoId(), cor, espessura, autor: autor || '', data: new Date().toISOString(), folha: folhaDe(caixa[0]) }, n)); selecionada = notas.at(-1).id; });
        rascunho = null; cursor = null;
    }
    function pedirAutor() {
        if (autor) return true;
        const nome = (prompt('Seu nome (aparece nas suas notas; fica lembrado neste navegador):') || '').trim().slice(0, 60);
        if (!nome) return false;
        autor = nome; gravarLocal('orcaview-notas-autor', autor); inAutor.value = autor;
        return true;
    }
    function aoClicar(x, y) {
        if (ferramenta === 'selecionar') { const n = notaEm(x, y); selecionada = n ? n.id : null; listar(); redesenhar(); return; }
        if (!pedirAutor()) return dizer('Informe seu nome para criar notas.');
        const p = mundo(x, y, rascunho && rascunho.pts.at(-1));
        if (ferramenta === 'linha') {
            if (!rascunho) rascunho = { tipo: 'linha', pts: [p] };
            else { const a = rascunho.pts[0]; if (Math.hypot(a[0] - p[0], a[1] - p[1]) > 1e-6) finalizar({ tipo: 'linha', pontos: [a, p] }); else rascunho = null; }
        } else if (ferramenta === 'retangulo') {
            if (!rascunho) rascunho = { tipo: 'retangulo', pts: [p] };
            else { const a = rascunho.pts[0]; if (a[0] !== p[0] && a[1] !== p[1]) finalizar({ tipo: 'retangulo', pontos: [a, p] }); else rascunho = null; }
        } else if (ferramenta === 'polilinha') {
            if (!rascunho) rascunho = { tipo: 'polilinha', pts: [p] };
            else if (Math.hypot(rascunho.pts.at(-1)[0] - p[0], rascunho.pts.at(-1)[1] - p[1]) * scale < 6) concluirPolilinha();
            else rascunho.pts.push(p);
        } else if (ferramenta === 'balao') {
            if (!rascunho) rascunho = { tipo: 'balao', pts: [p] };
            else { const alvo = rascunho.pts[0]; rascunho = { tipo: 'balao', pts: [alvo, p] }; pedirTexto(alvo, p); }
        }
        redesenhar();
    }
    function concluirPolilinha() {
        if (rascunho && rascunho.tipo === 'polilinha' && rascunho.pts.length >= 2) finalizar({ tipo: 'polilinha', pontos: rascunho.pts.slice() });
        else rascunho = null;
        redesenhar();
    }
    function pedirTexto(alvo, caixa) {
        const d = el('dialog'), ta = el('textarea', { rows: '4', 'aria-label': 'Texto da nota', placeholder: 'Texto da correção…' });
        ta.style.cssText = 'width:100%;box-sizing:border-box;background:#10151c;color:#eee;border:1px solid #526174;border-radius:5px;padding:6px;font:14px system-ui,sans-serif';
        const ok = botao('Confirmar (Ctrl+Enter)', () => fim(true)), cancelar = botao('Cancelar', () => fim(false));
        function fim(confirmou) {
            const t = ta.value.replace(/\s+$/, '').slice(0, 1000);
            d.close();
            if (confirmou && t.trim()) finalizar({ tipo: 'balao', pontos: [alvo, caixa], texto: t, altura: r2(Math.max(0.0001, 14 / scale)) });
            else { rascunho = null; redesenhar(); }
        }
        d.addEventListener('keydown', e => { e.stopPropagation(); if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); fim(true); } });
        d.addEventListener('cancel', () => { rascunho = null; redesenhar(); });
        d.onclose = () => d.remove();
        d.style.cssText = 'color:#eee;background:#252a31;border:1px solid #777;border-radius:9px;width:min(420px,92vw);padding:14px';
        d.append(el('h3', { text: 'Nota de correção', style: 'margin:0 0 8px' }), ta, el('div', { style: 'display:flex;gap:8px;justify-content:flex-end;margin-top:8px' }, [cancelar, ok]));
        document.body.append(d); d.showModal(); ta.focus();
    }
    const pai = cv.parentElement, dedos = new Map();
    let toque = null, ultimoCursor = 0;
    const ativoFerr = e => aberto && ferramenta && e.target === cv && !(e.pointerType === 'mouse' && e.button !== 0);
    pai.addEventListener('pointerdown', e => {
        if (!ativoFerr(e)) return;
        e.stopImmediatePropagation(); e.preventDefault();
        const foco = document.activeElement;
        if (foco && foco !== document.body && foco.blur) foco.blur();
        try { cv.setPointerCapture(e.pointerId); } catch (x) { /* ponteiro já solto */ }
        dedos.set(e.pointerId, { x: e.offsetX, y: e.offsetY });
        toque = dedos.size === 1 ? { x: e.offsetX, y: e.offsetY, moveu: false } : null;
        if (ferramenta === 'livre' && dedos.size === 1 && pedirAutor()) livreAtual = [mundo(e.offsetX, e.offsetY)];
        else if (dedos.size > 1) livreAtual = null;
    }, true);
    pai.addEventListener('pointermove', e => {
        if (!aberto || !ferramenta) return;
        if (!dedos.has(e.pointerId)) {
            if (e.target !== cv) return;
            const agora = performance.now();
            if (agora - ultimoCursor < 30) return;
            ultimoCursor = agora;
            cursor = mundo(e.offsetX, e.offsetY, rascunho && rascunho.pts.at(-1)); redesenhar(); return;
        }
        e.stopImmediatePropagation();
        const antes = dedos.get(e.pointerId), depois = { x: e.offsetX, y: e.offsetY };
        if (dedos.size === 2) {                                                          // pinça: zoom e arrasto com dois dedos
            const ids = [...dedos.keys()], outro = dedos.get(ids.find(i => i !== e.pointerId));
            const d0 = Math.hypot(antes.x - outro.x, antes.y - outro.y), d1 = Math.hypot(depois.x - outro.x, depois.y - outro.y);
            if (toque) toque.moveu = true;
            ox += (depois.x - antes.x) / 2; oy += (depois.y - antes.y) / 2;
            if (d0 > 0 && d1 > 0) zoom(d1 / d0, (depois.x + outro.x) / 2, (depois.y + outro.y) / 2); else redesenhar();
        } else if (ferramenta === 'livre' && livreAtual) {
            const w = world(depois.x, depois.y), u = livreAtual.at(-1);
            if (Math.hypot((w[0] - u[0]) * scale, (w[1] - u[1]) * scale) >= 2) { livreAtual.push([r2(w[0]), r2(w[1])]); if (toque) toque.moveu = true; redesenhar(); }
        } else {
            if (toque && !toque.moveu && Math.hypot(depois.x - toque.x, depois.y - toque.y) > 5) toque.moveu = true;
            if (toque && toque.moveu) { ox += depois.x - antes.x; oy += depois.y - antes.y; redesenhar(); }
        }
        dedos.set(e.pointerId, depois);
    }, true);
    const soltar = (e, cancelado) => {
        if (!dedos.has(e.pointerId)) return;
        e.stopImmediatePropagation();
        dedos.delete(e.pointerId);
        const t = toque;
        if (!dedos.size) toque = null;
        if (ferramenta === 'livre' && livreAtual && !dedos.size) {
            const pts = livreAtual; livreAtual = null;
            if (!cancelado && pts.length >= 2) finalizar({ tipo: 'livre', pontos: simplificar(pts, 1.5 / scale).slice(0, 500) });
            else redesenhar();
            return;
        }
        if (!cancelado && t && !t.moveu && !dedos.size) aoClicar(t.x, t.y);
    };
    pai.addEventListener('pointerup', e => soltar(e, false), true);
    pai.addEventListener('pointercancel', e => soltar(e, true), true);
    document.addEventListener('keydown', e => {
        if (!aberto || !ferramenta) return;
        const alvo = e.target && e.target.tagName;
        if (alvo === 'TEXTAREA' || alvo === 'SELECT' || (alvo === 'INPUT' && !/^(radio|checkbox|button|color)$/i.test(e.target.type || ''))) return;
        const parar = () => { e.stopImmediatePropagation(); e.preventDefault(); };
        if ((e.ctrlKey || e.metaKey) && !e.altKey && /^[zy]$/i.test(e.key)) { parar(); if (e.key.toLowerCase() === 'z' && !e.shiftKey) voltar(desfazer, refazer); else voltar(refazer, desfazer); return; }
        if (e.ctrlKey || e.metaKey || e.altKey) return;
        if (e.key === 'Enter' && ferramenta === 'polilinha') { parar(); concluirPolilinha(); }
        else if (e.key === 'Escape') { parar(); if (rascunho) { rascunho = null; redesenhar(); } else escolher(null); }
        else if (e.key === 'Backspace' && rascunho && rascunho.tipo === 'polilinha') { parar(); rascunho.pts.pop(); if (!rascunho.pts.length) rascunho = null; redesenhar(); }
        else if ((e.key === 'Delete' || e.key === 'Backspace') && selecionada) { parar(); apagar(selecionada); }
    }, true);

    // ── painel ──
    const el = (tag, attrs, filhos) => {
        const n = document.createElement(tag);
        Object.entries(attrs || {}).forEach(([k, v]) => { if (k === 'text') n.textContent = v; else n.setAttribute(k, v); });
        (filhos || []).forEach(f => n.append(f));
        return n;
    };
    const botao = (texto, onclick, attrs) => { const b = el('button', Object.assign({ type: 'button', text: texto }, attrs || {})); b.onclick = onclick; return b; };
    const dizer = t => { try { msg(t); } catch (e) { /* sem barra de mensagens */ } if (aviso) aviso.textContent = t; };
    const painel = el('section', { id: 'notasCorrecao', hidden: '', role: 'dialog', 'aria-label': 'Notas de correção' });
    let aviso = null, lista = null;
    const estilo = el('style', { text: `
 #notasCorrecao{position:absolute;z-index:22;top:8px;right:8px;width:min(400px,calc(100% - 16px));max-height:calc(100% - 16px);display:flex;flex-direction:column;color:#e4e8ee;background:#222a35;border:1px solid #65758a;border-radius:8px;box-shadow:0 6px 20px #0008;font:13px system-ui,sans-serif}
 #notasCorrecao[hidden]{display:none}
 #notasCorrecao .nc-barra{display:flex;align-items:center;gap:8px;padding:7px 10px;background:#303b49;border-radius:8px 8px 0 0}
 #notasCorrecao h3{margin:0;flex:1;font-size:15px;color:#ffbf65}
 #notasCorrecao .nc-corpo{overflow:auto;min-height:0;padding:8px 10px;display:grid;gap:8px;grid-template-columns:minmax(0,1fr)}
 #notasCorrecao .nc-corpo>*{min-width:0} #notasCorrecao input[type=range]{width:100px;padding:0}
 #notasCorrecao fieldset{margin:0;border:1px solid #526174;border-radius:6px;display:flex;flex-wrap:wrap;gap:6px 10px;align-items:center;padding:6px 8px}
 #notasCorrecao legend{color:#c0ccda;font-size:12px;padding:0 4px}
 #notasCorrecao button,#notasCorrecao input[type=text],#notasCorrecao input[type=range]{font:inherit;color:#eee;background:#10151c;border:1px solid #526174;border-radius:5px;padding:4px 7px;min-height:28px}
 #notasCorrecao input[type=color]{width:38px;height:28px;padding:1px;background:#10151c;border:1px solid #526174;border-radius:5px}
 #notasCorrecao button{cursor:pointer;width:auto;min-width:0} #notasCorrecao button[aria-pressed=true]{background:#37506b;border-color:#8ab4df}
 #notasCorrecao button:disabled{opacity:.5;cursor:default}
 #notasCorrecao .nc-linha{display:flex;gap:5px;align-items:center;margin:3px 0;flex-wrap:wrap}
 #notasCorrecao .nc-item{display:flex;gap:6px;align-items:center;border:1px solid #46566b;border-radius:6px;padding:3px 6px;background:#1b222c;cursor:pointer}
 #notasCorrecao .nc-item[aria-selected=true]{border-color:#ffab55}
 #notasCorrecao .nc-cor{display:inline-block;width:10px;height:10px;border-radius:50%;flex:none}
 #notasCorrecao .nc-texto{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
 #notasCorrecao .nc-dim{color:#9fb0c4;font-size:12px}
 #notasCorrecao .nc-rodape{border-top:1px solid #46566b;background:#202935;padding:7px 10px;display:grid;gap:6px;border-radius:0 0 8px 8px}
 #notasCorrecao .nc-aviso{min-height:1.2em;color:#ffd7a6;margin:0}
 #notasCorrecao.mini .nc-corpo>:not([data-mini]),#notasCorrecao.mini .nc-rodape{display:none}
 #notas-botao[aria-pressed=true]{background:#37506b}
 @media (max-width:700px){#notasCorrecao{top:auto;bottom:8px;max-height:58%}}
` });
    const ferrBotoes = {};
    const barraFerr = el('fieldset', { 'data-mini': '' }, [el('legend', { text: 'Ferramenta' })]);
    for (const k of ['balao', 'linha', 'polilinha', 'retangulo', 'livre', 'selecionar']) {
        const b = botao(k === 'selecionar' ? 'Selecionar' : TIPOS[k], () => escolher(ferramenta === k ? null : k), { 'aria-pressed': 'false', title: AJUDA[k] });
        ferrBotoes[k] = b; barraFerr.append(b);
    }
    function escolher(id) {
        ferramenta = id; rascunho = null; cursor = null; livreAtual = null;
        for (const k in ferrBotoes) ferrBotoes[k].setAttribute('aria-pressed', String(k === id));
        if (id && window.matchMedia && matchMedia('(max-width:700px)').matches) minimizar(true);
        cv.style.cursor = id ? 'crosshair' : '';
        if (id) dizer(AJUDA[id] + ' Esc sai da ferramenta.');
        redesenhar();
    }
    const inCor = el('input', { type: 'color', value: cor, 'aria-label': 'Cor da nota' });
    inCor.oninput = () => { cor = inCor.value; if (selecionada) { const n = notas.find(x => x.id === selecionada); if (n && n.cor !== cor) mudar(() => { n.cor = cor; }); } };
    const inEsp = el('input', { type: 'range', min: '1', max: '5', step: '1', value: String(espessura), 'aria-label': 'Espessura' });
    inEsp.oninput = () => { espessura = +inEsp.value; };
    const inAutor = el('input', { type: 'text', maxlength: '60', placeholder: 'Seu nome (autor das notas)', 'aria-label': 'Autor', value: autor, style: 'flex:1;min-width:140px' });
    inAutor.oninput = () => { autor = inAutor.value.trim(); gravarLocal('orcaview-notas-autor', autor); };
    aviso = el('p', { class: 'nc-aviso', role: 'status' });
    lista = el('div', { class: 'nc-lista' });
    const botaoDesfazer = botao('Desfazer', () => voltar(desfazer, refazer)), botaoRefazer = botao('Refazer', () => voltar(refazer, desfazer));
    const botaoLimpar = botao('Apagar todas', () => { if (notas.length && confirm('Apagar todas as ' + notas.length + ' nota(s)?')) mudar(() => { notas = []; selecionada = null; }); });
    const botaoExportar = botao('Exportar DXF com correções', () => exportar(), { title: 'Baixa o desenho aberto (DXF/DWG/PDF vetorizado) com as notas na layer OC_CORRECAO' });
    const botaoExportarPdf = botao('Exportar PDF com correções', () => exportarPdf(), { title: 'Baixa o PDF ORIGINAL com as notas como anotações do PDF (abre em qualquer leitor)', hidden: '' });
    const botaoMini = botao('▾', () => minimizar(!painel.classList.contains('mini')), { 'aria-label': 'Recolher ou expandir o painel', title: 'Recolher (libera o desenho)' });
    function minimizar(on) { painel.classList.toggle('mini', on); botaoMini.textContent = on ? '▴' : '▾'; }
    painel.append(
        el('div', { class: 'nc-barra' }, [el('h3', { text: 'Notas de correção' }), botaoMini, botao('×', () => abrirPainel(false), { 'aria-label': 'Fechar', title: 'Fechar (as notas ficam guardadas)' })]),
        el('div', { class: 'nc-corpo' }, [
            barraFerr,
            el('fieldset', { 'data-mini': '' }, [el('legend', { text: 'Aparência' }), el('label', {}, [document.createTextNode('Cor '), inCor]), el('label', {}, [document.createTextNode('Espessura '), inEsp])]),
            el('div', { class: 'nc-linha' }, [inAutor]),
            el('div', { class: 'nc-linha' }, [botaoDesfazer, botaoRefazer, botaoLimpar]),
            el('div', { class: 'nc-dim', text: 'As notas não alteram o arquivo aberto: só a exportação leva as notas.' }),
            lista]),
        el('div', { class: 'nc-rodape' }, [botaoExportarPdf, botaoExportar, aviso]));
    painel.addEventListener('keydown', e => e.stopPropagation());
    painel.addEventListener('keyup', e => e.stopPropagation());

    function listar() {
        if (!lista) return;
        lista.replaceChildren();
        const LIM = 200;
        notas.slice(0, LIM).forEach((n, i) => {
            const bolinha = el('span', { class: 'nc-cor' }); bolinha.style.background = n.cor;
            const txt = (n.tipo === 'balao' ? String(n.texto || '').replace(/\s+/g, ' ') : '') || TIPOS[n.tipo];
            const it = el('div', { class: 'nc-item', 'aria-selected': String(n.id === selecionada), tabindex: '0' }, [bolinha, el('span', { class: 'nc-dim', text: (i + 1) + '. ' + TIPOS[n.tipo] }),
                el('span', { class: 'nc-texto', text: n.tipo === 'balao' ? txt : '' }), botao('Ir', () => irPara(n), { title: 'Centralizar no desenho' }), botao('×', () => apagar(n.id), { 'aria-label': 'Apagar a nota', title: 'Apagar a nota' })]);
            it.onclick = e => { if (e.target.tagName === 'BUTTON') return; selecionada = n.id; listar(); redesenhar(); };
            lista.append(it);
        });
        if (notas.length > LIM) lista.append(el('p', { class: 'nc-dim', text: 'Lista limitada a ' + LIM + ' notas; as demais continuam no desenho e na exportação.' }));
        if (!notas.length) lista.append(el('p', { class: 'nc-dim', text: 'Nenhuma nota. Escolha uma ferramenta e clique no desenho.' }));
        botaoDesfazer.disabled = !desfazer.length; botaoRefazer.disabled = !refazer.length; botaoExportar.disabled = !notas.length;
        const origemPdf = !!(window.__pdfOrigem260 && window.__pdfOrigem260.arquivo && Array.isArray(data.folhasPdf));
        botaoExportarPdf.hidden = !origemPdf; botaoExportarPdf.disabled = !notas.length;
        atualizarBotaoTopo();
    }
    function apagar(id) { if (notas.some(n => n.id === id)) mudar(() => { notas = notas.filter(n => n.id !== id); if (selecionada === id) selecionada = null; }); }
    function irPara(n) {
        const p = n.tipo === 'balao' ? n.pontos[0] : n.pontos[0];
        const [sx, sy] = screen(p); ox += W / 2 - sx; oy += H / 2 - sy; selecionada = n.id; listar(); redesenhar();
    }

    // ── exportar: o desenho aberto + as notas (cópia; o desenho aberto e o original não mudam) ──
    const rgbInt = hex => parseInt(String(hex).replace('#', '').slice(0, 6), 16) || 0;
    const peso = e => (e <= 1 ? 25 : e === 2 ? 35 : e === 3 ? 50 : e === 4 ? 70 : 100);
    function paraDxf(copia) {
        const owner = modelOwner27(copia), ents = section(copia, 'ENTITIES'), tab = section(copia, 'TABLES');
        let proximo = parseInt(freshHandle(), 16);                                      // freshHandle() só enxerga o desenho aberto: a numeração dos novos é por aqui
        const H = () => (proximo++).toString(16).toUpperCase();
        const iL = tab.findIndex(r => r.type === 'TABLE' && val(r, 2) === 'LAYER'), fL = tab.findIndex((r, k) => k > iL && r.type === 'ENDTAB');
        if (iL >= 0 && fL >= 0 && !tab.some(r => r.type === 'LAYER' && val(r, 2) === LAYER))
            tab.splice(fL, 0, { type: 'LAYER', tags: [[0, 'LAYER'], [5, H()], [330, val(tab[iL], 5)], [100, 'AcDbSymbolTableRecord'], [100, 'AcDbLayerTableRecord'], [2, LAYER], [70, '0'], [62, '1'], [6, 'Continuous']] });
        const iA = tab.findIndex(r => r.type === 'TABLE' && val(r, 2) === 'APPID'), fA = tab.findIndex((r, k) => k > iA && r.type === 'ENDTAB');
        if (iA >= 0 && fA >= 0 && !tab.some(r => r.type === 'APPID' && val(r, 2) === APP))
            tab.splice(fA, 0, { type: 'APPID', tags: [[0, 'APPID'], [5, H()], [330, val(tab[iA], 5)], [100, 'AcDbSymbolTableRecord'], [100, 'AcDbRegAppTableRecord'], [2, APP], [70, '0']] });
        const latin = (typeof encoding294 === 'function' ? (() => { try { return encoding294(copia); } catch (e) { return 'utf-8'; } })() : 'utf-8') !== 'utf-8';
        const limpo = t => latin ? String(t).replace(/[^\x00-\xff]/g, '?') : String(t);
        const base = (tipo, sub, n, tags) => ({ type: tipo, tags: [[0, tipo], [5, H()], [330, owner], [100, 'AcDbEntity'], [8, LAYER], [62, '1'], [370, String(peso(n.espessura))], [420, String(rgbInt(n.cor))], [100, sub],
            ...tags.map(([k, v]) => [k, String(v)]),
            [1001, APP], [1000, 'id=' + n.id], [1000, 'tipo=' + n.tipo], [1000, 'autor=' + limpo(n.autor || '')], [1000, 'data=' + n.data], [1000, 'folha=' + (n.folha || 0)]] });
        const poli = (n, pts, fechar) => base('LWPOLYLINE', 'AcDbPolyline', n, [[90, pts.length], [70, fechar ? 1 : 0], ...pts.flatMap(p => [[10, p[0]], [20, p[1]]])]);
        let total = 0;
        for (const n of notas) {
            const P = n.pontos;
            if (n.tipo === 'linha') ents.push(base('LINE', 'AcDbLine', n, [[10, P[0][0]], [20, P[0][1]], [30, 0], [11, P[1][0]], [21, P[1][1]], [31, 0]]));
            else if (n.tipo === 'polilinha' || n.tipo === 'livre') ents.push(poli(n, P, false));
            else if (n.tipo === 'retangulo') ents.push(poli(n, [P[0], [P[1][0], P[0][1]], P[1], [P[0][0], P[1][1]]], true));
            else if (n.tipo === 'balao') {
                const L = layoutBalao(n), ponta = pontaDaSeta(n, L);
                ents.push(poli(n, [[L.x0, L.y1], [L.x1, L.y1], [L.x1, L.y0], [L.x0, L.y0]], true));
                ents.push(poli(n, [ponta, P[0]], false));
                ents.push(poli(n, setaFechada(ponta, P[0], L.h), false));
                const texto = limpo(n.texto || '').replace(/\\/g, '\\\\').replace(/[{}]/g, m => '\\' + m).replace(/\r?\n/g, '\\P');
                const pedacos = []; for (let i = 0; i < texto.length; i += 250) pedacos.push(texto.slice(i, i + 250));
                const ultimo = pedacos.pop() || '';
                ents.push(base('MTEXT', 'AcDbMText', n, [[10, L.x0 + L.pad], [20, L.y1 - L.pad], [30, 0], [40, L.h], [41, L.w - 2 * L.pad + L.h], [71, 1], [72, 5],
                    ...pedacos.map(t => [3, t]), [1, ultimo], [7, 'Standard']]));
            }
            total++;
        }
        return total;
    }
    async function exportar() {
        if (!notas.length) return dizer('Nenhuma nota para exportar.');
        if (typeof items === 'undefined' || !items.length) return dizer('Abra um desenho para exportar.');
        try {
            const copia = structuredClone(data);
            const n = paraDxf(copia);
            const bruto = outputDxf27(copia, typeof source27 !== 'undefined' ? source27 : null);
            const blob = bruto && typeof bruto.then === 'function' ? await bruto : bruto;
            const veioDeDwg = !!(data && data.origemDwg), veioDePdf = Array.isArray(data.folhasPdf);
            download27(blob, name27(typeof projectName27 === 'string' && projectName27 ? projectName27 : 'desenho', '_correcoes.dxf'));
            dizer(n + ' nota(s) exportada(s) em ' + name27(projectName27 || 'desenho', '_correcoes.dxf') + ' (layer ' + LAYER + ')' + (veioDeDwg ? ' · o DWG sai como DXF com as notas' : '') +
                (veioDePdf ? ' · PDF vetorizado: o PDF original com anotações é outra exportação' : '') + '.');
        } catch (e) { dizer('Não foi possível exportar: ' + (e.message || e)); }
    }


    // ── exportar o PDF ORIGINAL com as notas como anotações do PDF (TASK-276) ──
    // pdf-lib (MIT, embutida no HTML como texto e lida só na 1ª exportação) acrescenta as anotações às páginas; o conteúdo das páginas não é tocado. Cada anotação leva
    // aparência própria (AP) para aparecer em qualquer leitor, /T = autor, /NM = «orcacore:<id>» e a data.
    function carregarPdfLib() {
        if (window.PDFLib) return window.PDFLib;
        const t = document.getElementById('pdfLib260');
        if (!t) throw new Error('a biblioteca de PDF não está neste OrçaView');
        (0, eval)(t.textContent);                                                          // UMD: cria window.PDFLib
        return window.PDFLib;
    }
    const rgb01 = hex => { const n = rgbInt(hex); return [((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255]; };
    const num = v => (Math.round(v * 1000) / 1000).toString();
    const dataPdf = iso => { const d = new Date(iso || Date.now()), z = n => String(n).padStart(2, '0'); return 'D:' + d.getUTCFullYear() + z(d.getUTCMonth() + 1) + z(d.getUTCDate()) + z(d.getUTCHours()) + z(d.getUTCMinutes()) + z(d.getUTCSeconds()) + 'Z'; };
    async function exportarPdf() {
        const origem = window.__pdfOrigem260;
        if (!origem || !origem.arquivo || !Array.isArray(data.folhasPdf)) return dizer('Abra o PDF original (Abrir PDF) para exportar o PDF com as correções.');
        if (!notas.length) return dizer('Nenhuma nota para exportar.');
        try {
            const L = carregarPdfLib(), { PDFDocument, PDFString, PDFHexString, StandardFonts } = L;
            let pdf;
            try { pdf = await PDFDocument.load(await origem.arquivo.arrayBuffer()); }
            catch (e) { return dizer('Não foi possível abrir o PDF para anotar (' + (/encrypt/i.test(String(e && e.message)) ? 'está protegido por senha' : (e.message || e)) + '). Exporte o DXF com correções.'); }
            const fonte = await pdf.embedStandardFont(StandardFonts.Helvetica), ctxo = pdf.context, paginas = pdf.getPages(), folhas = data.folhasPdf;
            const texto = t => String(t).split('').map(c => { try { fonte.encodeText(c); return c; } catch (e) { return '?'; } }).join('');
            let feitas = 0, fora = 0;
            const folhaIdx = x => { const i = folhas.findIndex(q => x >= q.x0 - 1e-6 && x <= q.x0 + q.w + 1e-6); return i < 0 ? 0 : i; };
            for (const n of notas) {
                const ref0 = n.tipo === 'balao' ? n.pontos[1] : n.pontos[0], f = folhas[folhaIdx(ref0[0])], page = paginas[(f.pagina || (folhas.indexOf(f) + 1)) - 1];
                if (!page) { fora++; continue; }
                const cb = page.getCropBox(), rot = (((page.getRotation().angle % 360) + 360) % 360);
                const pp = (xm, ym) => { const vx = xm - f.x0, vy = ym; return rot === 90 ? [cb.x + cb.width - vy, cb.y + vx] : rot === 180 ? [cb.x + cb.width - vx, cb.y + cb.height - vy] : rot === 270 ? [cb.x + vy, cb.y + cb.height - vx] : [cb.x + vx, cb.y + vy]; };
                const P = n.pontos.map(q => pp(q[0], q[1])), c = rgb01(n.cor), w = 0.5 + (n.espessura || 2) * 0.6, corS = c.map(num).join(' ');
                const caminho = (pts, fechar) => pts.map((q, i) => num(q[0]) + ' ' + num(q[1]) + (i ? ' l' : ' m')).join(' ') + (fechar ? ' h' : '');
                const caixa = pts => { const xs = pts.map(q => q[0]), ys = pts.map(q => q[1]), m = w + 1; return [Math.min(...xs) - m, Math.min(...ys) - m, Math.max(...xs) + m, Math.max(...ys) + m]; };
                const nomeTipo = TIPOS[n.tipo];
                let sub, rect, extra = {}, conteudo, recursos = {};
                if (n.tipo === 'linha') { sub = 'Line'; rect = caixa(P); extra.L = [P[0][0], P[0][1], P[1][0], P[1][1]]; conteudo = corS + ' RG ' + num(w) + ' w 1 J ' + caminho(P) + ' S'; }
                else if (n.tipo === 'polilinha') { sub = 'PolyLine'; rect = caixa(P); extra.Vertices = P.flat(); conteudo = corS + ' RG ' + num(w) + ' w 1 J 1 j ' + caminho(P) + ' S'; }
                else if (n.tipo === 'livre') { sub = 'Ink'; rect = caixa(P); extra.InkList = [P.flat()]; conteudo = corS + ' RG ' + num(w) + ' w 1 J 1 j ' + caminho(P) + ' S'; }
                else if (n.tipo === 'retangulo') {
                    sub = 'Square';
                    const [a, b] = n.pontos, cantos = [a, [b[0], a[1]], b, [a[0], b[1]]].map(q => pp(q[0], q[1]));
                    rect = caixa(cantos); conteudo = corS + ' RG ' + num(w) + ' w ' + caminho(cantos, true) + ' S';
                } else {
                    sub = 'FreeText';
                    const Lb = layoutBalao(n), ponta = pontaDaSeta(n, Lb), cantos = [[Lb.x0, Lb.y1], [Lb.x1, Lb.y1], [Lb.x1, Lb.y0], [Lb.x0, Lb.y0]].map(q => pp(q[0], q[1]));
                    const A = pp(ponta[0], ponta[1]), B = P[0], cab = setaFechada(ponta, n.pontos[0], Lb.h).map(q => pp(q[0], q[1]));
                    rect = caixa(cantos.concat([A, B, cab[0], cab[2]]));
                    extra.IT = 'FreeTextCallout'; extra.CL = [A[0], A[1], B[0], B[1]]; extra.LE = 'OpenArrow';
                    extra.DA = PDFString.of('/Helv ' + num(Lb.h) + ' Tf ' + corS + ' rg');
                    const d0 = pp(0 + f.x0, 0), d1 = pp(1 + f.x0, 0), dx = d1[0] - d0[0], dy = d1[1] - d0[1], mod = Math.hypot(dx, dy) || 1, ca = dx / mod, sa = dy / mod;
                    const txt = Lb.linhas.map((ln, i) => { const q = pp(Lb.x0 + Lb.pad, Lb.y1 - Lb.pad - Lb.h * (0.9 + i * 1.3)); return 'BT /Helv ' + num(Lb.h) + ' Tf ' + corS + ' rg ' + [ca, sa, -sa, ca, q[0], q[1]].map(num).join(' ') + ' Tm ' + fonte.encodeText(texto(ln)).toString() + ' Tj ET'; }).join(' ');
                    conteudo = '1 1 1 rg ' + caminho(cantos, true) + ' f ' + corS + ' RG ' + num(w) + ' w ' + caminho(cantos, true) + ' S ' + caminho([A, B], false) + ' S ' + caminho(cab, false) + ' S ' + txt;
                    recursos = { Font: { Helv: fonte.ref } };
                }
                const ap = ctxo.register(ctxo.stream(conteudo, { Type: 'XObject', Subtype: 'Form', BBox: rect, Resources: recursos }));
                const dict = ctxo.obj(Object.assign({ Type: 'Annot', Subtype: sub, Rect: rect, C: c, F: 4, BS: { W: w }, AP: { N: ap } }, extra));
                dict.set(L.PDFName.of('T'), PDFHexString.fromText(n.autor || ''));
                dict.set(L.PDFName.of('Contents'), PDFHexString.fromText(n.tipo === 'balao' ? String(n.texto || '') : nomeTipo));
                dict.set(L.PDFName.of('NM'), PDFString.of('orcacore:' + n.id));
                dict.set(L.PDFName.of('M'), PDFString.of(dataPdf(n.data)));
                dict.set(L.PDFName.of('CreationDate'), PDFString.of(dataPdf(n.data)));
                page.node.addAnnot(ctxo.register(dict));
                feitas++;
            }
            const bytes = await pdf.save();
            const nome = String(origem.arquivo.name || 'documento.pdf').replace(/\.pdf$/i, '') + '_correcoes.pdf';
            download27(new Blob([bytes], { type: 'application/pdf' }), nome);
            dizer(feitas + ' nota(s) gravada(s) como anotações em ' + nome + (fora ? ' · ' + fora + ' fora das folhas do PDF' : '') + '. O conteúdo das páginas não foi alterado.');
        } catch (e) { dizer('Não foi possível exportar o PDF: ' + (e.message || e)); }
    }

    // ── abrir/fechar ──
    let botaoTopo = null;
    function atualizarBotaoTopo() { if (botaoTopo) botaoTopo.textContent = 'Notas' + (notas.length ? ' · ' + notas.length : ''); }
    function abrirPainel(on) {
        aberto = on; painel.hidden = !on;
        if (botaoTopo) botaoTopo.setAttribute('aria-pressed', String(on));
        if (!on) escolher(null);
        else { carregar(); listar(); }
        draw(false);
    }
    function montar() {
        const main = cv.closest('main') || document.body;
        document.head.append(estilo);
        main.append(painel);
        botaoTopo = el('button', { id: 'notas-botao', type: 'button', text: 'Notas', 'aria-pressed': 'false', title: 'Notas de correção: balão com seta, linha, polilinha, retângulo e mão livre; exporta o arquivo com as correções' });
        botaoTopo.onclick = () => abrirPainel(!aberto);
        const ref = document.getElementById('auditarlayers-botao') || document.getElementById('montarprojeto-botao');
        const topo = document.getElementById('quick262') || document.querySelector('header');
        if (ref && ref.parentNode) ref.after(botaoTopo); else if (topo) topo.append(botaoTopo);
        carregar(); atualizarBotaoTopo();
        if (typeof loadProject27 === 'function') {                                      // outro arquivo: as notas daquele arquivo
            const antes = loadProject27;
            loadProject27 = function (j, n) { const r = antes.apply(this, arguments); carregar(); listar(); atualizarBotaoTopo(); return r; };
        }
    }
    window.OrcaViewNotas = { notas: () => notas, adicionar: n => mudar(() => notas.push(Object.assign({ id: novoId(), cor, espessura, autor: autor || 'teste', data: new Date().toISOString(), folha: 0 }, n))), abrir: on => abrirPainel(on !== false),
        escolher, exportar, exportarPdf, paraDxf, layoutBalao, simplificar, limpar: () => { notas = []; salvar(); listar(); } };
    montar();
})();
