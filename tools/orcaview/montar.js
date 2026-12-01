/* OrçaView · «Montar projeto» (TASK-260).
 *
 * Painel para montar, em cima do desenho, o projeto no estilo que o OrçaCore lê na aba de projetos: pontos (postes) com as linhas de
 * cada um (operações I, R, M e as de linha viva *I, *R, *M; F = fictício), cabos com a geometria e a metragem, e o vínculo cabo ↔ estrutura
 * (calculado pelas mesmas regras do «Exportar .obra», `montarObraCad`). Três origens: do zero, pela leitura do Leitor ou pela leitura
 * Leitor + RN (as mesmas do «Exportar .obra»). As cores seguem a AuditaLayers (I vermelho, R magenta, M azul; linha viva em tom mais escuro);
 * tudo o mais fica branco. Saída: arquivo `.obra` (o mesmo formato do plugin do nanoCAD) — baixado ou enviado ao OrçaCore.
 *
 * Só usa funções/variáveis globais do próprio OrçaView (`cv`, `draw`, `build`, `world`, `screen`, `snap`, `montarObraCad`, `prepararExportacao41`…).
 * Se alguma não existir, não faz nada. Não altera o desenho: o projeto montado vive num modelo à parte e é pintado por cima.
 */
(function () {
    'use strict';
    if (typeof cv === 'undefined' || typeof draw !== 'function' || typeof build !== 'function' || typeof world !== 'function' ||
        typeof screen !== 'function' || typeof montarObraCad !== 'function') return;

    // ── Cores da AuditaLayers (plugin nanoCAD: I=1, R=6, M=5; linha viva = tom mais escuro). O mesmo quadro do «AL» do OrçaView. ──
    const COR = { 'I': '#ff0000', '*I': '#960000', 'R': '#ff00ff', '*R': '#8c008c', 'M': '#0000ff', '*M': '#000096', 'F': '#ffffff' };
    const OPS = ['F', 'I', '*I', 'R', '*R', 'M', '*M'];
    const NOME_OP = { 'F': 'Fictício', 'I': 'Instalar', '*I': 'Instalar (linha viva)', 'R': 'Remover', '*R': 'Remover (linha viva)', 'M': 'Manter', '*M': 'Manter (linha viva)' };
    const POR_LAYER = { POSTE_INSTALANDO: '#ff0000', POSTE_INSTALANDO_LV: '#960000', POSTE_REAPLICANDO: '#0000ff', POSTE_REAPLICANDO_LV: '#000096',
        POSTE_REMOVENDO: '#ff00ff', POSTE_REMOVENDO_LV: '#8c008c' };
    // no fundo escuro do OrçaView, os tons escuros ganham um pouco de branco só na tela (a cor exportada é a da operação)
    const CLARO = { 'I': 0.1, '*I': 0.42, 'R': 0.1, '*R': 0.42, 'M': 0.45, '*M': 0.6, 'F': 0 };
    const mistura = (hex, t) => {
        const n = parseInt(hex.slice(1), 16), m = v => Math.round(v + (255 - v) * t);
        return '#' + [(n >> 16) & 255, (n >> 8) & 255, n & 255].map(m).map(v => v.toString(16).padStart(2, '0')).join('');
    };
    const corTela = op => mistura(COR[op] || '#ffffff', CLARO[op] || 0);

    // ── modelo ──
    let proj = { nome: '', numero: '', pontos: [], cabos: [] };
    let opPadrao = 'I', ferramenta = null, selecao = null, rascunho = [], cursor = null, coresLigadas = true, aberto = false;
    const desfazer = [], refazer = [];
    const LIM_PONTOS = 3000, LIM_CABOS = 3000;
    const r2 = n => Math.round(n * 100) / 100;
    const comp = pts => { let s = 0; for (let i = 1; i < pts.length; i++) s += Math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1]); return s; };
    const fmtM = n => String(r2(n)).replace('.', ',');
    const proximo = (lista, letra) => {
        let n = 0;
        for (const x of lista) { const m = /^[A-Z]+(\d+)$/.exec(x.numero); if (m) n = Math.max(n, +m[1]); }
        return letra + (n + 1);
    };
    const ehPoste = t => /^(?:DT|RC|CV|FV)\d{1,2}\/\d{2,4}\b|^\d{3,5}[A-Z]{1,2}\b/i.test(String(t).trim());
    const gravar = () => { try { localStorage.setItem('orcaview-montar-v1', JSON.stringify({ proj, opPadrao })); } catch (e) { /* sem armazenamento */ } };
    function mudar(fn, estrutural) {
        desfazer.push(JSON.stringify(proj)); if (desfazer.length > 60) desfazer.shift(); refazer.length = 0;
        fn(); gravar();
        if (estrutural !== false) listar(); else atualizarResumo();
        redesenhar();
    }
    function voltar(de, para) {
        if (!de.length) return;
        para.push(JSON.stringify(proj)); proj = JSON.parse(de.pop()); selecao = null; gravar(); listar(); redesenhar();
    }
    const redesenhar = () => { try { draw(false); } catch (e) { /* tela ainda não pronta */ } };

    // ── leitura (as mesmas do «Exportar .obra») → modelo ──
    function deLeitura(linhas) {
        const pontos = [], cabos = [], mapaPontos = new Map();
        let semPosicao = 0, semGeometria = 0;
        const chave = (xy, f) => xy.map(n => Math.round(n / f) * f).join(',');
        const campoDe = (d, origem) => ({ texto: String(d.ativo || ''), op: OPS.includes(d.operacao) ? d.operacao : 'I', entidade: d.entidade || 'ESTRUTURA', origem, raw: d });
        const lista = (linhas || []).filter(r => r && r.dado);
        const exatos = lista.filter(r => r.tipo !== 'Cabo' && Array.isArray(r.dado._poste));
        const aprox = lista.filter(r => r.tipo !== 'Cabo' && !Array.isArray(r.dado._poste));
        const novoPonto = (xy, aproximado) => {
            const p = { numero: 'P' + (pontos.length + 1), nome: '', comentario: '', x: r2(xy[0]), y: r2(xy[1]), aproximado: !!aproximado, campos: [] };
            pontos.push(p); return p;
        };
        for (const r of exatos) {
            const k = chave(r.dado._poste, 0.1);
            let p = mapaPontos.get(k);
            if (!p) { p = novoPonto(r.dado._poste, false); mapaPontos.set(k, p); }
            p.campos.push(campoDe(r.dado, 'leitura'));
        }
        for (const r of aprox) {
            const d = r.dado, xy = Number.isFinite(d._x) && Number.isFinite(d._y) ? [d._x, d._y] : null;
            if (!xy) { semPosicao++; continue; }
            let melhor = null, dm = 6;                                                   // até 6 unidades de um poste lido: é dele
            for (const p of pontos) { const dist = Math.hypot(p.x - xy[0], p.y - xy[1]); if (dist <= dm) { dm = dist; melhor = p; } }
            if (!melhor) { const k = 'a' + chave(xy, 3); melhor = mapaPontos.get(k); if (!melhor) { melhor = novoPonto(xy, true); mapaPontos.set(k, melhor); } }
            melhor.campos.push(campoDe(d, 'leitura'));
        }
        const porGeo = new Map();
        for (const r of lista.filter(x => x.tipo === 'Cabo')) {
            const d = r.dado;
            if (!Array.isArray(d._geo) || d._geo.length < 2) { semGeometria++; continue; }
            const k = JSON.stringify(d._geo);
            let c = porGeo.get(k);
            const m = /^(.*?)\s+([\d.,]+)\s*m\s*$/i.exec(String(d.ativo || ''));
            const texto = m ? m[1].trim() : String(d.ativo || ''), metros = m ? Number(m[2].replace(',', '.')) : 0;
            if (!c) {
                c = { numero: 'C' + (cabos.length + 1), tipo: d._geoTipo === 'BT' ? 'BT' : 'MT', pontos: d._geo.map(q => [r2(q[0]), r2(q[1])]), metros: metros || 0, campos: [] };
                porGeo.set(k, c); cabos.push(c);
            }
            if (!c.metros && metros) c.metros = metros;
            c.campos.push({ texto, op: OPS.includes(d.operacao) ? d.operacao : 'I', entidade: 'CABO', origem: 'leitura', raw: d });
        }
        for (const c of cabos) { c.medido = r2(comp(c.pontos)); if (!c.metros) c.metros = Math.round(c.medido); }
        return { pontos, cabos, semPosicao, semGeometria };
    }

    async function lerDoDesenho(modo) {
        if (typeof prepararExportacao41 !== 'function') throw new Error('Este OrçaView não tem o Leitor.');
        if (typeof items === 'undefined' || !items.length) throw new Error('Abra um desenho (DXF, DWG, PDF ou JSON) para ler.');
        // 1º as notas estruturadas (ANOTAPOSTE, como o «Exportar .obra»); se o desenho não tem, os textos soltos pelas mesmas regras
        let r = deLeitura(await prepararExportacao41(modo, true));
        r.textosSoltos = false;
        if (!r.pontos.length && !r.cabos.length) { r = deLeitura(await prepararExportacao41(modo, false)); r.textosSoltos = true; }
        if (!r.pontos.length && !r.cabos.length) throw new Error('A leitura não encontrou postes nem cabos neste desenho com as regras em uso.');
        return r;
    }

    // ── modelo → .obra ──
    function linhasDoModelo() {
        const outros = [], cabos = [];
        for (const p of proj.pontos) {
            const campos = p.campos.filter(c => String(c.texto).trim());
            if (!campos.length) continue;
            const gid = 'ov-' + p.numero;
            outros.push({ entidade: '0', operacao: 'I', ativo: '@' + (p.nome || p.numero) + (p.comentario ? ' - ' + p.comentario : ''), grupoDecl: true, congelada: true, gid });
            for (const c of campos) {
                const texto = String(c.texto).trim();
                const base = c.raw ? JSON.parse(JSON.stringify(c.raw)) : { entidade: c.entidade || (ehPoste(texto) ? 'POSTE' : 'ESTRUTURA'), entidadeManual: true };
                const linha = Object.assign(base, { ativo: texto, grupoDe: gid, operacao: c.op });
                if (!linha.textoOriginal || (c.raw && c.raw.ativo !== texto)) linha.textoOriginal = texto;
                delete linha._poste; delete linha._posteAprox;
                linha[p.aproximado ? '_posteAprox' : '_poste'] = [p.x, p.y];
                if (c.op === 'F') { linha.congelada = true; linha._congeladaPorF = true; }
                else { delete linha.congelada; delete linha._congeladaPorF; }
                outros.push(linha);
            }
        }
        for (const k of proj.cabos) {
            for (const c of k.campos.filter(x => String(x.texto).trim())) {
                const texto = String(c.texto).trim(), ativo = /\s[\d.,]+\s*m$/i.test(texto) ? texto : texto + ' ' + fmtM(k.metros) + ' m';
                const base = c.raw ? JSON.parse(JSON.stringify(c.raw)) : { entidadeManual: true };
                cabos.push(Object.assign(base, { entidade: 'CABO', ativo, textoOriginal: ativo, operacao: c.op === 'F' ? 'I' : c.op, _geo: k.pontos.map(q => [q[0], q[1]]), _geoTipo: k.tipo }));
            }
        }
        return { cabos, outros };
    }

    function gerarObra(nome, numero) {
        const { cabos, outros } = linhasDoModelo();
        if (!cabos.length && !outros.length) throw new Error('Nada para exportar: adicione pontos com linhas e/ou cabos com o ativo.');
        const base = String(nome || proj.nome || 'Montagem').trim().slice(0, 120) || 'Montagem';
        const obra = montarObraCad(base, String(numero || proj.numero || ''), cabos, outros, {});
        obra.arquivo.origem = 'OrçaView · Montar projeto';
        obra.arquivo.orcaview_montagem = { versao: 1, pontos: proj.pontos, cabos: proj.cabos };
        return obra;
    }

    // ── tela: cores e camada de projeto ──
    const corPath = a => {
        let layer = '';
        try { layer = String(val(a.r, 8) || ''); } catch (e) { /* entidade sem layer */ }
        return POR_LAYER[layer] || '#ffffff';
    };
    const buildAntes = build;
    build = function () {
        buildAntes();
        if (aberto && coresLigadas) for (const a of paths) a.col = corPath(a);
    };
    const drawAntes = draw;
    draw = function (rebuild) {
        drawAntes(rebuild);
        if (aberto) pintar();
    };
    function opDominante(campos) {
        const c = campos.find(x => x.op !== 'F') || campos[0];
        return c ? c.op : 'F';
    }
    function pintar() {
        ctx.save();
        ctx.setTransform(devicePixelRatio, 0, 0, devicePixelRatio, 0, 0);
        ctx.lineJoin = 'round'; ctx.lineCap = 'round';
        const sel = selecao;
        proj.cabos.forEach((k, i) => {
            if (k.pontos.length < 2) return;
            const op = opDominante(k.campos), cor = corTela(op), ativoSel = sel && sel.tipo === 'cabo' && sel.i === i;
            ctx.strokeStyle = ativoSel ? '#ffab55' : cor; ctx.lineWidth = ativoSel ? 4 : 3;
            ctx.setLineDash(op.startsWith('*') ? [9, 5] : []);
            ctx.beginPath(); k.pontos.map(screen).forEach((q, j) => j ? ctx.lineTo(q[0], q[1]) : ctx.moveTo(q[0], q[1])); ctx.stroke();
            ctx.setLineDash([]);
            const meio = screen(k.pontos[Math.floor(k.pontos.length / 2)]);
            ctx.fillStyle = cor; ctx.font = 'bold 11px system-ui,sans-serif'; ctx.fillText(k.numero + ' · ' + fmtM(k.metros) + ' m', meio[0] + 6, meio[1] - 6);
        });
        proj.pontos.forEach((p, i) => {
            const [x, y] = screen([p.x, p.y]), op = opDominante(p.campos), cor = corTela(op), ativoSel = sel && sel.tipo === 'ponto' && sel.i === i;
            ctx.beginPath(); ctx.arc(x, y, ativoSel ? 9 : 7, 0, 7);
            ctx.fillStyle = cor; ctx.fill();
            ctx.lineWidth = 2; ctx.strokeStyle = ativoSel ? '#ffab55' : p.aproximado ? '#ffd24a' : '#ffffff'; ctx.stroke();
            ctx.fillStyle = '#ffffff'; ctx.font = 'bold 12px system-ui,sans-serif';
            ctx.fillText(p.numero + (p.campos.length ? ' · ' + p.campos.filter(c => c.texto.trim()).map(c => (c.op === 'I' ? '' : c.op + ' ') + c.texto.trim()).join(', ').slice(0, 40) : ''), x + 11, y + 4);
        });
        if (ferramenta === 'cabo' && rascunho.length) {
            ctx.strokeStyle = corTela(opPadrao); ctx.lineWidth = 3; ctx.setLineDash([6, 4]);
            ctx.beginPath(); rascunho.map(screen).forEach((q, j) => j ? ctx.lineTo(q[0], q[1]) : ctx.moveTo(q[0], q[1]));
            if (cursor) { const q = screen(cursor); ctx.lineTo(q[0], q[1]); }
            ctx.stroke(); ctx.setLineDash([]);
            ctx.fillStyle = '#ffffff'; ctx.font = '11px system-ui,sans-serif';
            const alvo = cursor ? rascunho.concat([cursor]) : rascunho, q = screen(alvo.at(-1));
            ctx.fillText(fmtM(comp(alvo)) + ' m', q[0] + 8, q[1] - 8);
        }
        if (ferramenta && cursor) { const q = screen(cursor); ctx.strokeStyle = '#ffab55'; ctx.lineWidth = 1.5; ctx.strokeRect(q[0] - 5, q[1] - 5, 10, 10); }
        ctx.restore();
    }

    // ── mouse/toque: só com uma ferramenta escolhida; sem ela o OrçaView age como sempre ──
    const mundo = (x, y, base) => {
        let p = null;
        const alcance = 12 / scale;
        let d = alcance;
        for (const q of proj.pontos) { const dist = Math.hypot(q.x - world(x, y)[0], q.y - world(x, y)[1]); if (dist < d) { d = dist; p = [q.x, q.y]; } }
        if (p) return p;
        try { const s = snap(world(x, y), base || null); if (s && Number.isFinite(s[0]) && Number.isFinite(s[1])) return [r2(s[0]), r2(s[1])]; } catch (e) { /* sem snap */ }
        const w = world(x, y); return [r2(w[0]), r2(w[1])];
    };
    function acertar(x, y) {
        const [wx, wy] = world(x, y), tol = 12 / scale;
        let melhor = null, d = tol;
        proj.pontos.forEach((p, i) => { const dist = Math.hypot(p.x - wx, p.y - wy); if (dist < d) { d = dist; melhor = { tipo: 'ponto', i }; } });
        if (melhor) return melhor;
        d = tol;
        proj.cabos.forEach((k, i) => {
            for (let j = 1; j < k.pontos.length; j++) {
                const a = k.pontos[j - 1], b = k.pontos[j], dx = b[0] - a[0], dy = b[1] - a[1], l2 = dx * dx + dy * dy;
                const t = l2 ? Math.max(0, Math.min(1, ((wx - a[0]) * dx + (wy - a[1]) * dy) / l2)) : 0;
                const dist = Math.hypot(wx - (a[0] + t * dx), wy - (a[1] + t * dy));
                if (dist < d) { d = dist; melhor = { tipo: 'cabo', i }; }
            }
        });
        return melhor;
    }
    function aoClicar(x, y) {
        if (ferramenta === 'ponto') {
            if (proj.pontos.length >= LIM_PONTOS) return dizer('Limite de pontos atingido.');
            const p = mundo(x, y);
            if (proj.pontos.some(q => Math.hypot(q.x - p[0], q.y - p[1]) < 0.01)) { selecao = { tipo: 'ponto', i: proj.pontos.findIndex(q => Math.hypot(q.x - p[0], q.y - p[1]) < 0.01) }; listar(); redesenhar(); return; }
            mudar(() => { proj.pontos.push({ numero: proximo(proj.pontos, 'P'), nome: '', comentario: '', x: p[0], y: p[1], aproximado: false, campos: [] }); selecao = { tipo: 'ponto', i: proj.pontos.length - 1 }; });
            const caixa = painel.querySelector('[data-novo="ponto-' + selecao.i + '"]'); if (caixa) caixa.focus();
        } else if (ferramenta === 'cabo') {
            const p = mundo(x, y, rascunho.at(-1));
            if (rascunho.length && Math.hypot(rascunho.at(-1)[0] - p[0], rascunho.at(-1)[1] - p[1]) * scale < 6) { concluirCabo(); return; }   // segundo clique no mesmo lugar = concluir
            rascunho.push(p); redesenhar();
        } else if (ferramenta === 'selecionar' || ferramenta === 'apagar') {
            const h = acertar(x, y);
            if (ferramenta === 'apagar') {
                if (!h) return;
                mudar(() => { (h.tipo === 'ponto' ? proj.pontos : proj.cabos).splice(h.i, 1); selecao = null; });
            } else { selecao = h; listar(); redesenhar(); rolarParaSelecao(); }
        }
    }
    function concluirCabo() {
        if (rascunho.length < 2) { rascunho = []; redesenhar(); return; }
        if (proj.cabos.length >= LIM_CABOS) { rascunho = []; return dizer('Limite de cabos atingido.'); }
        const pts = rascunho.slice(); rascunho = [];
        const medido = r2(comp(pts));
        mudar(() => {
            proj.cabos.push({ numero: proximo(proj.cabos, 'C'), tipo: 'MT', pontos: pts, medido, metros: Math.round(medido), campos: [] });
            selecao = { tipo: 'cabo', i: proj.cabos.length - 1 };
        });
        const caixa = painel.querySelector('[data-novo="cabo-' + selecao.i + '"]'); if (caixa) caixa.focus();
    }
    const pai = cv.parentElement, dedos = new Map();
    let toque = null, ultimoCursorQuadro = 0;
    const ativoFerr = e => aberto && ferramenta && e.target === cv && !(e.pointerType === 'mouse' && e.button !== 0);
    pai.addEventListener('pointerdown', e => {
        if (!ativoFerr(e)) return;
        e.stopImmediatePropagation(); e.preventDefault();
        try { cv.setPointerCapture(e.pointerId); } catch (x) { /* ponteiro já solto */ }
        dedos.set(e.pointerId, { x: e.offsetX, y: e.offsetY });
        toque = dedos.size === 1 ? { x: e.offsetX, y: e.offsetY, moveu: false } : null;
    }, true);
    pai.addEventListener('pointermove', e => {
        if (!aberto || !ferramenta) return;
        if (!dedos.has(e.pointerId)) {
            if (e.target !== cv) return;
            const agora = performance.now();
            if (agora - ultimoCursorQuadro < 30) return;
            ultimoCursorQuadro = agora;
            cursor = mundo(e.offsetX, e.offsetY, rascunho.at(-1)); redesenhar(); return;
        }
        e.stopImmediatePropagation();
        const antes = dedos.get(e.pointerId), depois = { x: e.offsetX, y: e.offsetY };
        if (dedos.size === 2) {                                                          // pinça: zoom e arrasto com dois dedos
            const ids = [...dedos.keys()], outro = dedos.get(ids.find(i => i !== e.pointerId));
            const d0 = Math.hypot(antes.x - outro.x, antes.y - outro.y), d1 = Math.hypot(depois.x - outro.x, depois.y - outro.y);
            if (toque) toque.moveu = true;
            ox += (depois.x - antes.x) / 2; oy += (depois.y - antes.y) / 2;
            if (d0 > 0 && d1 > 0) zoom(d1 / d0, (depois.x + outro.x) / 2, (depois.y + outro.y) / 2); else redesenhar();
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
        if (!cancelado && t && !t.moveu && !dedos.size) aoClicar(t.x, t.y);
    };
    pai.addEventListener('pointerup', e => soltar(e, false), true);
    pai.addEventListener('pointercancel', e => soltar(e, true), true);
    document.addEventListener('keydown', e => {
        if (!aberto || !ferramenta) return;
        const alvo = e.target && e.target.tagName;
        if (alvo === 'INPUT' || alvo === 'TEXTAREA' || alvo === 'SELECT') return;
        if (e.key === 'Enter' && ferramenta === 'cabo') { e.stopImmediatePropagation(); e.preventDefault(); concluirCabo(); }
        else if (e.key === 'Escape') { e.stopImmediatePropagation(); e.preventDefault(); if (rascunho.length) { rascunho = []; redesenhar(); } else escolher(null); }
        else if (e.key === 'Backspace' && ferramenta === 'cabo' && rascunho.length) { e.stopImmediatePropagation(); e.preventDefault(); rascunho.pop(); redesenhar(); }
    }, true);

    // ── painel ──
    const el = (tag, attrs, filhos) => {
        const n = document.createElement(tag);
        Object.entries(attrs || {}).forEach(([k, v]) => { if (k === 'text') n.textContent = v; else n.setAttribute(k, v); });
        (filhos || []).forEach(f => n.append(f));
        return n;
    };
    const dizer = t => { try { msg(t); } catch (e) { /* sem barra de mensagens */ } if (aviso) aviso.textContent = t; };
    const painel = el('section', { id: 'montarProjeto', hidden: '', role: 'dialog', 'aria-label': 'Montar projeto' });
    let aviso = null, lista = null, resumoEl = null;
    const estilo = el('style', { text: `
 #montarProjeto{position:absolute;z-index:22;top:8px;right:8px;width:min(430px,calc(100% - 16px));max-height:calc(100% - 16px);display:flex;flex-direction:column;color:#e4e8ee;background:#222a35;border:1px solid #65758a;border-radius:8px;box-shadow:0 6px 20px #0008;font:13px system-ui,sans-serif}
 #montarProjeto[hidden]{display:none}
 #montarProjeto .mp-barra{display:flex;align-items:center;gap:8px;padding:7px 10px;background:#303b49;border-radius:8px 8px 0 0}
 #montarProjeto h3{margin:0;flex:1;font-size:15px;color:#ffbf65}
 #montarProjeto .mp-corpo{overflow:auto;min-height:0;padding:8px 10px;display:grid;gap:8px}
 #montarProjeto fieldset{margin:0;border:1px solid #526174;border-radius:6px;display:flex;flex-wrap:wrap;gap:6px 12px;align-items:center;padding:6px 8px}
 #montarProjeto legend{color:#c0ccda;font-size:12px;padding:0 4px}
 #montarProjeto button,#montarProjeto select,#montarProjeto input[type=text],#montarProjeto input[type=number]{font:inherit;color:#eee;background:#10151c;border:1px solid #526174;border-radius:5px;padding:4px 7px;min-height:28px}
 #montarProjeto button{cursor:pointer;width:auto;min-width:0} #montarProjeto button[aria-pressed=true]{background:#37506b;border-color:#8ab4df}
 #montarProjeto button:disabled{opacity:.5;cursor:default}
 #montarProjeto input[type=text]{min-width:0;flex:1}
 #montarProjeto .mp-linha{display:flex;gap:5px;align-items:center;margin:3px 0}
 #montarProjeto .mp-linha select{flex:0 0 auto;width:74px;font-weight:600}
 #montarProjeto details{border:1px solid #46566b;border-radius:6px;padding:4px 7px;background:#1b222c}
 #montarProjeto details[data-sel]{border-color:#ffab55}
 #montarProjeto summary{cursor:pointer;display:flex;gap:6px;align-items:center}
 #montarProjeto .mp-op{display:inline-block;width:10px;height:10px;border-radius:50%;flex:none}
 #montarProjeto .mp-leg span:before{content:'';display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:4px;background:var(--c)}
 #montarProjeto .mp-leg{display:flex;flex-wrap:wrap;gap:4px 10px;font-size:12px}
 #montarProjeto .mp-rodape{border-top:1px solid #46566b;background:#202935;padding:7px 10px;display:grid;gap:6px;border-radius:0 0 8px 8px}
 #montarProjeto .mp-aviso{min-height:1.2em;color:#ffd7a6;margin:0}
 #montarProjeto small{color:#b9c6d6}
 #montarProjeto .mp-dim{color:#9fb0c4;font-size:12px}
 #montarProjeto input[type=text]:focus,#montarProjeto select:focus,#montarProjeto button:focus-visible{outline:2px solid #8ab4df;outline-offset:1px}
 #montarprojeto-botao[aria-pressed=true]{background:#37506b}
 #montarProjeto.mini .mp-corpo>:not([data-mini]),#montarProjeto.mini .mp-rodape{display:none}
 #montarProjeto.mini .mp-corpo{padding:6px 10px}
 @media (max-width:700px){#montarProjeto{top:auto;bottom:8px;max-height:58%}}
` });

    const botao = (texto, onclick, attrs) => { const b = el('button', Object.assign({ type: 'button', text: texto }, attrs || {})); b.onclick = onclick; return b; };
    const fonteRadios = ['zero:Do zero', 'leitor:Pela leitura (Leitor)', 'combinado:Pela leitura (Leitor + RN)'].map((s, i) => {
        const [v, t] = s.split(':');
        const r = el('input', { type: 'radio', name: 'mp-fonte', value: v }); if (!i) r.checked = true;
        return el('label', {}, [r, document.createTextNode(' ' + t)]);
    });
    const botaoLer = botao('Ler e pré-montar', async () => {
        const modo = painel.querySelector('input[name=mp-fonte]:checked').value;
        if (modo === 'zero') {
            if ((proj.pontos.length || proj.cabos.length) && !confirm('Começar do zero apaga a montagem atual. Continuar?')) return;
            mudar(() => { proj = { nome: proj.nome, numero: proj.numero, pontos: [], cabos: [] }; selecao = null; });
            return dizer('Montagem vazia. Use + Ponto e + Cabo.');
        }
        if ((proj.pontos.length || proj.cabos.length) && !confirm('A leitura substitui a montagem atual. Continuar?')) return;
        botaoLer.disabled = true; dizer('Lendo o desenho…');
        try {
            const r = await lerDoDesenho(modo);
            mudar(() => { proj.pontos = r.pontos; proj.cabos = r.cabos; selecao = null; });
            const falhas = [r.semPosicao ? r.semPosicao + ' linha(s) sem posição' : '', r.semGeometria ? r.semGeometria + ' cabo(s) sem geometria' : ''].filter(Boolean);
            dizer(r.pontos.length + ' ponto(s) e ' + r.cabos.length + ' cabo(s) lidos' + (r.textosSoltos ? ' dos textos do desenho (sem notas estruturadas)' : '') + (falhas.length ? ' · fora: ' + falhas.join(', ') : '') + '. Confira e complete.');
            if (typeof fit === 'function' && proj.pontos.length) { /* o desenho já está enquadrado */ }
        } catch (e) { dizer(e.message || String(e)); } finally { botaoLer.disabled = false; }
    }, { title: 'Do zero: limpa a montagem. Pela leitura: usa as regras do Leitor (e as notas RN) como o Exportar .obra' });

    const ferrBotoes = {};
    const defFerr = [['ponto', '+ Ponto', 'Clique no desenho para criar um ponto (poste). Pode encaixar no OSNAP.'], ['cabo', '+ Cabo', 'Clique os vértices; segundo clique no mesmo lugar, Enter ou Concluir termina. Backspace volta um vértice.'],
        ['selecionar', 'Selecionar', 'Clique num ponto ou cabo para editar na lista.'], ['apagar', 'Apagar', 'Clique num ponto ou cabo para apagá-lo.']];
    const barraFerr = el('fieldset', { 'data-mini': '' }, [el('legend', { text: 'Ferramenta' })]);
    for (const [id, t, dica] of defFerr) { const b = botao(t, () => escolher(ferramenta === id ? null : id), { 'aria-pressed': 'false', title: dica }); ferrBotoes[id] = b; barraFerr.append(b); }
    const botaoConcluir = botao('Concluir cabo', () => concluirCabo(), { hidden: '' });
    barraFerr.append(botaoConcluir);
    function escolher(id) {
        ferramenta = id; rascunho = []; cursor = null;
        for (const k in ferrBotoes) ferrBotoes[k].setAttribute('aria-pressed', String(k === id));
        botaoConcluir.hidden = id !== 'cabo';
        if (id && window.matchMedia && matchMedia('(max-width:700px)').matches) minimizar(true);   // celular: libera o desenho para tocar
        cv.style.cursor = id ? 'crosshair' : '';
        if (id) dizer(defFerr.find(f => f[0] === id)[2] + ' Esc sai da ferramenta.');
        redesenhar();
    }

    const opSel = el('select', { 'aria-label': 'Operação padrão das linhas novas' }, OPS.filter(o => !o.startsWith('*')).map(o => el('option', { value: o, text: o + ' · ' + NOME_OP[o] })));
    opSel.value = 'I';
    const lv = el('input', { type: 'checkbox', id: 'mp-lv' });
    const sincOp = () => { opPadrao = (lv.checked && opSel.value !== 'F' ? '*' : '') + opSel.value; gravar(); };
    opSel.onchange = lv.onchange = sincOp;
    const legenda = el('div', { class: 'mp-leg' }, ['I', '*I', 'R', '*R', 'M', '*M'].map(o => { const s = el('span', { text: o + ' ' + NOME_OP[o].replace(/ \(linha viva\)/, ' LV') }); s.style.setProperty('--c', corTela(o)); return s; }));
    const blocoOp = el('fieldset', { 'data-mini': '' }, [el('legend', { text: 'Operação das linhas novas' }), opSel, el('label', {}, [lv, document.createTextNode(' Linha viva (*)')]), legenda]);

    const chkCores = el('input', { type: 'checkbox', checked: '' });
    chkCores.onchange = () => { coresLigadas = chkCores.checked; redesenhar(); draw(true); };
    const inNome = el('input', { type: 'text', maxlength: '120', placeholder: 'Nome da obra', 'aria-label': 'Nome da obra' });
    const inNumero = el('input', { type: 'text', maxlength: '40', placeholder: 'Número', 'aria-label': 'Número da obra', style: 'flex:0 0 90px' });
    inNome.oninput = () => { proj.nome = inNome.value; gravar(); }; inNumero.oninput = () => { proj.numero = inNumero.value; gravar(); };
    resumoEl = el('p', { class: 'mp-dim' }); aviso = el('p', { class: 'mp-aviso', role: 'status' });
    lista = el('div', { class: 'mp-lista' });

    function baixarTexto(nomeArquivo, texto) {
        const a = el('a', { download: nomeArquivo });
        a.href = URL.createObjectURL(new Blob([texto], { type: 'application/json' }));
        document.body.append(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    }
    function exportar(enviar) {
        try {
            const obra = gerarObra(inNome.value, inNumero.value);
            const texto = JSON.stringify(obra.arquivo);
            const pend = (obra.diagnostico || []).slice(0, 4);
            const nomeArq = (obra.nome_arquivo || 'montagem.obra').replace(/[^\w.\- ]+/g, '_').replace(/\.obra$/i, '') + '.obra';
            if (enviar) {
                const ponte = window.OrcaViewPonte;
                if (!ponte || !ponte.enviar(nomeArq, texto)) { dizer('Abra o OrçaView pelo OrçaCore para enviar; por aqui, baixe o .obra.'); return; }
                dizer('Obra enviada ao OrçaCore.' + (pend.length ? ' Pendências: ' + pend.join(' · ') : ''));
            } else {
                baixarTexto(nomeArq, texto);
                dizer('Arquivo ' + nomeArq + ' gerado.' + (pend.length ? ' Pendências: ' + pend.join(' · ') : ' Sem pendências de vínculo.'));
            }
        } catch (e) { dizer(e.message || String(e)); }
    }
    const botaoBaixar = botao('Baixar .obra', () => exportar(false));
    const botaoEnviar = botao('Enviar ao OrçaCore', () => exportar(true), { title: 'Entrega ao Importar do Resumo (só quando o OrçaView foi aberto pelo OrçaCore)' });
    const botaoAbrir = botao('Abrir .obra…', () => entradaArq.click(), { title: 'Continua uma montagem salva pelo OrçaView' });
    const entradaArq = el('input', { type: 'file', accept: '.obra,.json,application/json', hidden: '' });
    entradaArq.onchange = async () => {
        const f = entradaArq.files[0]; entradaArq.value = '';
        if (!f) return;
        try {
            const o = JSON.parse(await f.text()), m = o && o.orcaview_montagem;
            if (!m || !Array.isArray(m.pontos) || !Array.isArray(m.cabos)) throw new Error('Este arquivo não foi salvo pelo Montar projeto do OrçaView.');
            if ((proj.pontos.length || proj.cabos.length) && !confirm('Abrir substitui a montagem atual. Continuar?')) return;
            mudar(() => { proj = { nome: String(o.nome || ''), numero: '', pontos: m.pontos, cabos: m.cabos }; selecao = null; });
            inNome.value = proj.nome; dizer('Montagem aberta: ' + proj.pontos.length + ' ponto(s), ' + proj.cabos.length + ' cabo(s).');
        } catch (e) { dizer(e.message || String(e)); }
    };
    const botaoDesfazer = botao('Desfazer', () => voltar(desfazer, refazer)), botaoRefazer = botao('Refazer', () => voltar(refazer, desfazer));
    const botaoLimpar = botao('Limpar', () => {
        if (!(proj.pontos.length || proj.cabos.length)) return;
        if (confirm('Apagar toda a montagem?')) mudar(() => { proj.pontos = []; proj.cabos = []; selecao = null; });
    });

    const botaoMini = botao('▾', () => minimizar(!painel.classList.contains('mini')), { 'aria-label': 'Recolher ou expandir o painel', title: 'Recolher (deixa só as ferramentas e libera o desenho)' });
    function minimizar(on) { painel.classList.toggle('mini', on); botaoMini.textContent = on ? '▴' : '▾'; }
    painel.append(
        el('div', { class: 'mp-barra' }, [el('h3', { text: 'Montar projeto' }), botaoMini, botao('×', () => abrirPainel(false), { 'aria-label': 'Fechar', title: 'Fechar (a montagem fica guardada)' })]),
        el('div', { class: 'mp-corpo' }, [
            el('fieldset', {}, [el('legend', { text: 'Origem' }), ...fonteRadios, botaoLer]),
            barraFerr, blocoOp,
            el('label', { class: 'mp-dim' }, [chkCores, document.createTextNode(' Cores da AuditaLayers (o resto do desenho fica branco)')]),
            el('div', { class: 'mp-linha' }, [botaoDesfazer, botaoRefazer, botaoLimpar]),
            resumoEl, lista]),
        el('div', { class: 'mp-rodape' }, [
            el('div', { class: 'mp-linha' }, [inNome, inNumero]),
            el('div', { class: 'mp-linha' }, [botaoBaixar, botaoEnviar, botaoAbrir, entradaArq]),
            aviso]));
    painel.addEventListener('keydown', e => e.stopPropagation());
    painel.addEventListener('keyup', e => e.stopPropagation());

    // ── lista editável ──
    function linhaCampo(campos, idx, onMudou, tipoAlvo) {
        const c = campos[idx];
        const sel = el('select', { 'aria-label': 'Operação' }, OPS.map(o => el('option', { value: o, text: o }))); sel.value = c.op;
        sel.style.color = corTela(c.op);
        sel.onchange = () => { mudar(() => { c.op = sel.value; }, false); sel.style.color = corTela(c.op); };
        const tx = el('input', { type: 'text', value: c.texto, 'aria-label': 'Ativo / texto da linha', spellcheck: 'false' });
        tx.oninput = () => { c.texto = tx.value; gravar(); redesenhar(); atualizarResumo(); };
        const del = botao('×', () => mudar(() => { campos.splice(idx, 1); }), { 'aria-label': 'Apagar a linha', title: 'Apagar a linha' });
        return el('div', { class: 'mp-linha' }, [sel, tx, del]);
    }
    function entradaNovo(campos, chave, entidade) {
        const tx = el('input', { type: 'text', placeholder: 'Novo item + Enter', 'data-novo': chave, spellcheck: 'false', 'aria-label': 'Novo item' });
        tx.onkeydown = e => {
            if (e.key !== 'Enter') return;
            e.preventDefault();
            const partes = tx.value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
            if (!partes.length) return;
            mudar(() => { for (const t of partes) campos.push({ texto: t, op: opPadrao, entidade: entidade || undefined, origem: 'manual' }); });
            const novo = painel.querySelector('[data-novo="' + chave + '"]'); if (novo) novo.focus();
        };
        tx.onpaste = e => {
            const t = (e.clipboardData && e.clipboardData.getData('text')) || '';
            if (!/\r?\n/.test(t)) return;
            e.preventDefault();
            const partes = t.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
            mudar(() => { for (const p of partes) campos.push({ texto: p, op: opPadrao, entidade: entidade || undefined, origem: 'manual' }); });
        };
        return tx;
    }
    function listar() {
        if (!lista) return;
        lista.replaceChildren();
        const LIM = 250;
        proj.pontos.slice(0, LIM).forEach((p, i) => {
            const aberto_ = selecao && selecao.tipo === 'ponto' && selecao.i === i;
            const d = el('details', { 'data-chave': 'ponto-' + i }); if (aberto_) { d.open = true; d.setAttribute('data-sel', ''); }
            const bolinha = el('span', { class: 'mp-op' }); bolinha.style.background = corTela(opDominante(p.campos));
            const resumoTxt = p.campos.length ? p.campos.length + ' linha(s)' : 'sem linhas';
            d.append(el('summary', {}, [bolinha, el('b', { text: p.numero }), el('span', { class: 'mp-dim', text: (p.comentario ? p.comentario + ' · ' : '') + resumoTxt + (p.aproximado ? ' · posição aproximada' : '') })]));
            const cab = el('div', { class: 'mp-linha' });
            const nome = el('input', { type: 'text', value: p.nome, placeholder: 'Nome (ex.: PX)', 'aria-label': 'Nome do ponto', style: 'flex:0 0 90px' });
            const com = el('input', { type: 'text', value: p.comentario, placeholder: 'Comentário (rua, referência)', 'aria-label': 'Comentário do ponto' });
            nome.oninput = () => { p.nome = nome.value; gravar(); }; com.oninput = () => { p.comentario = com.value; gravar(); };
            cab.append(nome, com, botao('Ir', () => irPara(p.x, p.y), { title: 'Centralizar no desenho' }), botao('×', () => mudar(() => { proj.pontos.splice(i, 1); selecao = null; }), { 'aria-label': 'Apagar o ponto', title: 'Apagar o ponto' }));
            d.append(cab);
            p.campos.forEach((_, k) => d.append(linhaCampo(p.campos, k)));
            d.append(entradaNovo(p.campos, 'ponto-' + i));
            d.addEventListener('toggle', () => { if (d.open && !(selecao && selecao.tipo === 'ponto' && selecao.i === i)) { selecao = { tipo: 'ponto', i }; redesenhar(); } });
            lista.append(d);
        });
        proj.cabos.slice(0, LIM).forEach((k, i) => {
            const aberto_ = selecao && selecao.tipo === 'cabo' && selecao.i === i;
            const d = el('details', { 'data-chave': 'cabo-' + i }); if (aberto_) { d.open = true; d.setAttribute('data-sel', ''); }
            const bolinha = el('span', { class: 'mp-op' }); bolinha.style.background = corTela(opDominante(k.campos));
            d.append(el('summary', {}, [bolinha, el('b', { text: k.numero }), el('span', { class: 'mp-dim', text: k.tipo + ' · ' + fmtM(k.metros) + ' m · ' + k.campos.length + ' linha(s)' })]));
            const cab = el('div', { class: 'mp-linha' });
            const tipo = el('select', { 'aria-label': 'Rede' }, ['MT', 'BT'].map(t => el('option', { value: t, text: t }))); tipo.value = k.tipo; tipo.style.width = '64px';
            tipo.onchange = () => { k.tipo = tipo.value; gravar(); };
            const met = el('input', { type: 'number', min: '0', step: '0.01', value: String(k.metros), 'aria-label': 'Metros do cabo', style: 'width:90px;flex:0 0 90px' });
            met.oninput = () => { const v = Number(met.value.replace(',', '.')); if (Number.isFinite(v) && v >= 0) { k.metros = v; gravar(); redesenhar(); } };
            cab.append(tipo, met, el('span', { class: 'mp-dim', text: 'medido ' + fmtM(k.medido || comp(k.pontos)) + ' m' }),
                botao('Medida', () => mudar(() => { k.metros = Math.round(k.medido || comp(k.pontos)); }), { title: 'Usar a medida do desenho' }),
                botao('×', () => mudar(() => { proj.cabos.splice(i, 1); selecao = null; }), { 'aria-label': 'Apagar o cabo', title: 'Apagar o cabo' }));
            d.append(cab);
            k.campos.forEach((_, j) => d.append(linhaCampo(k.campos, j)));
            d.append(entradaNovo(k.campos, 'cabo-' + i, 'CABO'));
            d.addEventListener('toggle', () => { if (d.open && !(selecao && selecao.tipo === 'cabo' && selecao.i === i)) { selecao = { tipo: 'cabo', i }; redesenhar(); } });
            lista.append(d);
        });
        if (proj.pontos.length > LIM || proj.cabos.length > LIM) lista.append(el('p', { class: 'mp-dim', text: 'Lista limitada a ' + LIM + ' pontos e ' + LIM + ' cabos; o restante continua no desenho e na exportação.' }));
        atualizarResumo();
    }
    function atualizarResumo() {
        if (!resumoEl) return;
        const sem = proj.pontos.filter(p => !p.campos.some(c => String(c.texto).trim())).length;
        const semAtivo = proj.cabos.filter(k => !k.campos.some(c => String(c.texto).trim())).length;
        const n = proj.pontos.reduce((s, p) => s + p.campos.filter(c => String(c.texto).trim()).length, 0);
        resumoEl.textContent = proj.pontos.length + ' ponto(s) · ' + n + ' linha(s) · ' + proj.cabos.length + ' cabo(s)' +
            (sem ? ' · ' + sem + ' ponto(s) sem linhas (não saem)' : '') + (semAtivo ? ' · ' + semAtivo + ' cabo(s) sem ativo (não saem)' : '');
        botaoDesfazer.disabled = !desfazer.length; botaoRefazer.disabled = !refazer.length;
    }
    function rolarParaSelecao() {
        if (!selecao) return;
        const d = lista.querySelector('[data-chave="' + selecao.tipo + '-' + selecao.i + '"]');
        if (d) { d.open = true; d.scrollIntoView({ block: 'nearest' }); }
    }
    function irPara(x, y) {
        const [sx, sy] = screen([x, y]);
        ox += W / 2 - sx; oy += H / 2 - sy; redesenhar();
    }

    // ── abrir/fechar ──
    let botaoTopo = null;
    function abrirPainel(on) {
        aberto = on; painel.hidden = !on;
        if (botaoTopo) botaoTopo.setAttribute('aria-pressed', String(on));
        if (!on) escolher(null);
        draw(true);
        if (on) listar();
    }
    function montar() {
        const main = cv.closest('main') || document.body;
        document.head.append(estilo);
        main.append(painel);
        botaoTopo = el('button', { id: 'montarprojeto-botao', type: 'button', text: 'Montar projeto', 'aria-pressed': 'false', title: 'Monta o projeto (pontos, cabos, operações I/R/M e linha viva) para o OrçaCore' });
        botaoTopo.onclick = () => abrirPainel(!aberto);
        const topo = document.getElementById('quick262') || document.querySelector('header');
        const ref = document.getElementById('toggle262');
        if (ref && ref.parentNode === topo) ref.after(botaoTopo); else if (topo) topo.append(botaoTopo);
        try {
            const salvo = JSON.parse(localStorage.getItem('orcaview-montar-v1') || 'null');
            if (salvo && salvo.proj && Array.isArray(salvo.proj.pontos) && Array.isArray(salvo.proj.cabos)) {
                proj = salvo.proj;
                if (OPS.includes(salvo.opPadrao)) { opPadrao = salvo.opPadrao; opSel.value = opPadrao.replace('*', ''); lv.checked = opPadrao.startsWith('*'); }
                inNome.value = proj.nome || ''; inNumero.value = proj.numero || '';
            }
        } catch (e) { /* armazenamento indisponível ou corrompido: começa vazio */ }
        atualizarResumo();
        const ponte = window.OrcaViewPonte;
        botaoEnviar.disabled = !(ponte && ponte.integrado && ponte.integrado());
        setInterval(() => { const p = window.OrcaViewPonte; botaoEnviar.disabled = !(p && p.integrado && p.integrado()); }, 1500);
    }
    window.OrcaViewMontar = {
        COR, OPS, deLeitura, linhasDoModelo, gerarObra, lerDoDesenho,
        estado: () => proj, definir: p => { proj = p; selecao = null; listar(); redesenhar(); },
        abrir: on => abrirPainel(on !== false), escolher
    };
    montar();
})();
