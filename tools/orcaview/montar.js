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
    let opPadrao = 'I', opBase = 'I', lvOn = false, ferramenta = null, selecao = null, rascunho = [], cursor = null, coresLigadas = true, mostrarLayers = false, aberto = false;
    let modoMont = 'texto', atual = null, semSimbolo = true, marcas = new Map();
    let selTextos = [], janelaAberta = false;                                        // TASK-271: «Poste + textos» como o plugin — anotações escolhidas (amarelas) até o Enter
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
        aplicarCores(); redesenhar();
    }
    function voltar(de, para) {
        if (!de.length) return;
        para.push(JSON.stringify(proj)); proj = JSON.parse(de.pop()); selecao = null; atual = null; gravar(); listar(); aplicarCores(); redesenhar();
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
                const linha = Object.assign(base, { entidade: 'CABO', ativo, textoOriginal: ativo, operacao: c.op === 'F' ? 'I' : c.op, _geoTipo: k.tipo });
                if (k.pontos.length > 1) linha._geo = k.pontos.map(q => [q[0], q[1]]);
                cabos.push(linha);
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
        const l = layer.trim().toUpperCase(), lv = /_LV$/.test(l);                       // TASK-269: também pela layer com o nome (01_INSTALANDO, MT_REMOVENDO_LV…)
        return POR_LAYER[l] || (/INSTALANDO/.test(l) ? (lv ? '#960000' : '#ff0000') : /REMOVENDO/.test(l) ? (lv ? '#8c008c' : '#ff00ff')
            : /REALOCANDO|REAPLICANDO/.test(l) ? (lv ? '#000096' : '#0000ff') : '#ffffff');
    };
    const buildAntes = build;
    // Cada texto já escolhido para o projeto ganha a cor da sua operação na hora; o resto fica branco.
    function reindexar() {
        marcas = new Map();
        for (const p of proj.pontos) for (const c of p.campos) if (c.h) marcas.set(c.h, c.op);
        for (const k of proj.cabos) for (const c of k.campos) if (c.h) marcas.set(c.h, c.op);
    }
    function aplicarCores() {
        if (!aberto) return;
        reindexar();
        const escolhidos = new Set(selTextos.map(handleDe));
        for (const a of paths) {
            const h = (marcas.size || escolhidos.size) && ehTexto(a.r) ? handleDe(a.r) : '';
            const op = h && marcas.size ? marcas.get(h) : undefined;
            a.col = h && escolhidos.has(h) ? '#ffd24a' : op ? corTela(op) : coresLigadas ? (mostrarLayers ? corPath(a) : '#ffffff') : a.col;
        }
    }
    build = function () {
        buildAntes();
        aplicarCores();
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

    // ── textos, postes e cabos do desenho (como «Selecionar poste / cabo» do plugin do nanoCAD) ──
    const ehTexto = r => !!r && (r.type === 'TEXT' || r.type === 'MTEXT');
    const handleDe = r => { try { return String(val(r, 5) || ''); } catch (e) { return ''; } };
    const linhasDoTexto = r => { try { return apClean(textRaw(r)); } catch (e) { return []; } };
    const ehSimboloPoste = r => !!r && (r.type === 'INSERT' || r.type === 'CIRCLE') && !(typeof nid === 'function' && nid(r));
    const TIPOS_CABO = ['LINE', 'LWPOLYLINE', 'POLYLINE', 'SPLINE', 'ARC'];
    function textoEm(x, y, folga) {
        let melhor = null, bd = folga === undefined ? 10 : folga;
        for (const a of nearby29(x, y, 14)) {
            if (a.text === null || !ehTexto(a.r)) continue;
            if (typeof textVisible29 === 'function' && !textVisible29(a)) continue;
            for (const q of hitQuads29(a)) {
                const z = q.map((p, i) => { const b = q[(i + 1) % 4]; return (b[0] - p[0]) * (y - p[1]) - (b[1] - p[1]) * (x - p[0]); });
                if (z.every(v => v >= 0) || z.every(v => v <= 0)) return a.r;
                const d = Math.min(...q.map((p, i) => segDist([x, y], p, q[(i + 1) % 4])));
                if (d < bd) { bd = d; melhor = a.r; }
            }
        }
        return melhor;
    }
    function simboloEm(x, y, tol) {
        const alvo = tol || 14;
        let melhor = null, bd = alvo;
        for (const a of nearby29(x, y, alvo + 2)) {
            if (a.text !== null || !ehSimboloPoste(a.r)) continue;
            const p = a.p.map(screen);
            let d = p.length === 1 ? Math.hypot(p[0][0] - x, p[0][1] - y) : Infinity;
            for (let i = 1; i < p.length; i++) d = Math.min(d, segDist([x, y], p[i - 1], p[i]));
            if (d < bd) { bd = d; melhor = a.r; }
        }
        return melhor;
    }
    const posSimbolo = r => { const q = anchor(r); return [r2(q[0]), r2(q[1])]; };
    function redeTipo(r) {
        try {
            const cfg = pacoteObraCad.desenho, layer = String(val(r, 8) || '');
            const tem = (lista, v) => (lista || []).some(x => v.toUpperCase().includes(String(x).toUpperCase()));
            if (tem(cfg.layers_rede_bt, layer)) return 'BT';
            if (tem(cfg.layers_rede_mt, layer)) return 'MT';
            const aci = num(r, 62, 256), cor = aci === 256 ? (layers[layer] && layers[layer].color) : aci;
            if (cor === 3) return 'BT';
        } catch (e) { /* sem regra de rede: MT */ }
        return 'MT';
    }
    // LINE vale inteira; polilinha vale o trecho clicado (de vértice a vértice), como no plugin
    function geometriaCabo(r, w) {
        let v = [];
        if (r.type === 'LINE') v = [pt(r), pt(r, 11)];
        else if (r.type === 'LWPOLYLINE') {
            v = verts(r);
            if (v.length > 2) {
                let bi = 1, bd = Infinity;
                for (let i = 1; i < v.length; i++) { const d = segDist(w, v[i - 1], v[i]); if (d < bd) { bd = d; bi = i; } }
                v = [v[bi - 1], v[bi]];
            }
        } else {
            const a = (spatial29().roots.get(r) || {}).paths;
            const pts = (a && a[0] && a[0].p) || [];
            v = pts.filter((_, i, l) => l.length < 61 || i % Math.ceil(l.length / 60) === 0 || i === l.length - 1);
        }
        return v.length > 1 ? v.map(q => [r2(q[0]), r2(q[1])]) : null;
    }
    function caboEm(x, y, tol) {
        const alvo = tol || 12, w = world(x, y);
        let melhor = null, bd = alvo;
        for (const a of nearby29(x, y, alvo + 2)) {
            const r = a.r;
            if (a.text !== null || !TIPOS_CABO.includes(r.type) || (r.type === 'LWPOLYLINE' && (num(r, 70) & 1))) continue;
            if (typeof nid === 'function' && nid(r)) continue;
            const p = a.p.map(screen);
            for (let i = 1; i < p.length; i++) { const d = segDist([x, y], p[i - 1], p[i]); if (d < bd) { bd = d; melhor = r; } }
        }
        if (!melhor) return null;
        const pontos = geometriaCabo(melhor, w);
        return pontos ? { r: melhor, pontos, tipo: redeTipo(melhor) } : null;
    }
    const iguais = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    function pontoPerto(pos, aprox) {
        const lim = aprox ? 6 : 0.05;
        let bi = -1, bd = lim;
        proj.pontos.forEach((q, i) => { const d = Math.hypot(q.x - pos[0], q.y - pos[1]); if (d <= bd) { bd = d; bi = i; } });
        return bi;
    }
    const criarPonto = (pos, aprox) => {
        proj.pontos.push({ numero: proximo(proj.pontos, 'P'), nome: '', comentario: '', x: pos[0], y: pos[1], aproximado: !!aprox, campos: [] });
        return proj.pontos.length - 1;
    };
    const criarCabo = c => {
        const medido = r2(comp(c.pontos));
        proj.cabos.push({ numero: proximo(proj.cabos, 'C'), tipo: c.tipo, pontos: c.pontos, medido, metros: Math.round(medido), campos: [] });
        return proj.cabos.length - 1;
    };
    // dono = {tipo, obj}: o ponto/cabo que está recebendo textos (referência ao objeto; o índice muda quando algo é apagado)
    const indiceDe = d => (d.tipo === 'ponto' ? proj.pontos : proj.cabos).indexOf(d.obj);
    const selecionarDono = d => { const i = d ? indiceDe(d) : -1; selecao = i >= 0 ? { tipo: d.tipo, i } : null; };
    function concluirAtual() {
        selTextos = [];
        if (atual && !atual.obj.campos.length) {
            const lista = atual.tipo === 'ponto' ? proj.pontos : proj.cabos, i = lista.indexOf(atual.obj);
            if (i >= 0) lista.splice(i, 1);
        }
        atual = null; selecao = null;
    }
    function camposComHandle(h) {
        const out = [];
        for (const p of proj.pontos) for (const c of p.campos) if (c.h === h) out.push({ dono: p, lista: p.campos, c, tipo: 'ponto' });
        for (const k of proj.cabos) for (const c of k.campos) if (c.h === h) out.push({ dono: k, lista: k.campos, c, tipo: 'cabo' });
        return out;
    }
    function removerMarca(h) {
        const donos = new Set();
        for (const x of camposComHandle(h)) { x.lista.splice(x.lista.indexOf(x.c), 1); donos.add(x); }
        for (const x of donos) {
            if (x.dono.campos.length || (atual && atual.obj === x.dono)) continue;
            const lista = x.tipo === 'ponto' ? proj.pontos : proj.cabos, i = lista.indexOf(x.dono);
            if (i >= 0) lista.splice(i, 1);
        }
        selecao = null;
    }
    const comprimentoDoTexto = t => { const m = /(\d+(?:[.,]\d+)?)\s*m\s*$/i.exec(String(t)); return m ? Number(m[1].replace(',', '.')) : 0; };
    function destinoDoTexto(r) {
        if (modoMont === 'pt') {
            if (!atual || indiceDe(atual) < 0) { dizer('Clique primeiro ' + (ferramenta === 'pt-c' ? 'na linha do cabo' : 'no poste') + ', depois nos textos dele.'); return null; }
            return { dono: atual };
        }
        const a = pt(r), raio = Math.max(4 * num(r, 40, 1), 3), [sx, sy] = screen(a), tol = Math.max(14, Math.min(500, raio * scale));
        if (ferramenta === 'texto-c') {
            const c = caboEm(sx, sy, tol);
            if (!c) { dizer('Nenhuma linha de cabo perto deste texto. Use «Texto + ponto/cabo» e clique na linha.'); return null; }
            return { cabo: c };
        }
        const s = simboloEm(sx, sy, tol);
        return { poste: s ? posSimbolo(s) : [r2(a[0]), r2(a[1])], aprox: !s };
    }
    // Clique num texto: entra no projeto com a operação escolhida e fica colorido; de novo na mesma operação tira; em outra, troca a operação.
    function marcarTexto(r) {
        const h = handleDe(r);
        if (!h) return dizer('Este texto não tem identificador no desenho.');
        const linhas = linhasDoTexto(r);
        if (!linhas.length) return dizer('Este texto está vazio.');
        const ja = camposComHandle(h);
        if (ja.length) {
            if (ja[0].c.op === opPadrao) { mudar(() => removerMarca(h)); return dizer('Texto tirado do projeto.'); }
            mudar(() => { for (const x of ja) x.c.op = opPadrao; });
            return dizer('Operação do texto trocada para ' + opPadrao + '.');
        }
        const d = destinoDoTexto(r);
        if (!d) return;
        if (!d.dono && (proj.pontos.length >= LIM_PONTOS || proj.cabos.length >= LIM_CABOS)) return dizer('Limite de itens atingido.');
        mudar(() => {
            let dono = d.dono;
            if (!dono) {
                if (d.cabo) {
                    let i = proj.cabos.findIndex(k => iguais(k.pontos, d.cabo.pontos));
                    if (i < 0) i = criarCabo(d.cabo);
                    dono = { tipo: 'cabo', obj: proj.cabos[i] };
                } else {
                    let i = pontoPerto(d.poste, d.aprox);
                    if (i < 0) i = criarPonto(d.poste, d.aprox);
                    dono = { tipo: 'ponto', obj: proj.pontos[i] };
                }
            }
            const novas = linhas.map(t => ({ texto: t, op: opPadrao, origem: 'texto', h }));
            if (dono.tipo === 'cabo' && !dono.obj.campos.length) {
                const m = novas.map(n => comprimentoDoTexto(n.texto)).find(Boolean);
                if (m) dono.obj.metros = m;
            }
            dono.obj.campos.push(...novas);
            selecionarDono(dono);
        });
        const dn = selecao ? (selecao.tipo === 'ponto' ? proj.pontos[selecao.i] : proj.cabos[selecao.i]) : null;
        dizer((dn ? dn.numero + ': ' : '') + linhas.join(' / ') + ' · ' + opPadrao + (modoMont === 'pt' ? ' · Enter vai ao próximo.' : ''));
    }
    // TASK-271 (como o «montar do zero» do plugin): no «Poste + textos» o texto clicado só entra na SELEÇÃO do poste (amarelo; de novo tira);
    // o Enter lê as anotações com as regras do projeto (a operação vem da layer: instalando, removendo, reaplicando e as LV; sem regra = F)
    // e abre a janela de campos para conferir/trocar a operação de cada linha.
    function escolherTexto(r) {
        const h = handleDe(r);
        if (!h) return dizer('Este texto não tem identificador no desenho.');
        if (camposComHandle(h).length) return dizer('Este texto já está em ' + camposComHandle(h)[0].dono.numero + ' (use «Apagar» para tirá-lo de lá).');
        const i = selTextos.findIndex(x => handleDe(x) === h);
        if (i >= 0) selTextos.splice(i, 1); else selTextos.push(r);
        aplicarCores(); redesenhar();
        dizer((atual ? atual.obj.numero + ': ' : '') + selTextos.length + ' anotação(ões) escolhida(s) · Enter lê e abre a janela para conferir as operações.');
    }
    function clicarPt(x, y) {
        const esperando = !atual || indiceDe(atual) < 0;                              // ainda sem poste/cabo escolhido: o clique é no poste/cabo, mesmo sobre um texto
        const dentro = textoEm(x, y, 0);
        if (ferramenta === 'pt-p') {
            if (!esperando && dentro) return escolherTexto(dentro);
            if (esperando && dentro && !simboloEm(x, y)) {                              // clicar direto numa anotação = poste sem símbolo, na posição dela
                const a = pt(dentro);
                mudar(() => { concluirAtual(); const i = criarPonto([r2(a[0]), r2(a[1])], true); atual = { tipo: 'ponto', obj: proj.pontos[i] }; selecionarDono(atual); });
                return escolherTexto(dentro);
            }
        }
        if (dentro && !(esperando && (ferramenta === 'pt-c' ? caboEm(x, y) : simboloEm(x, y)))) return marcarTexto(dentro);
        if (ferramenta === 'pt-c') {
            const c = caboEm(x, y);
            if (!c) { const perto = textoEm(x, y); return perto ? marcarTexto(perto) : dizer('Clique sobre a linha do cabo (ou sobre um texto).'); }
            mudar(() => {
                concluirAtual();
                let i = proj.cabos.findIndex(k => iguais(k.pontos, c.pontos));
                if (i < 0) i = criarCabo(c);
                atual = { tipo: 'cabo', obj: proj.cabos[i] }; selecionarDono(atual);
            });
            return dizer(selecao ? proj.cabos[selecao.i].numero + ' escolhido: clique nos textos dele e tecle Enter.' : '');
        }
        const s = simboloEm(x, y);
        if (!s) { const perto = textoEm(x, y); if (perto) return marcarTexto(perto); }     // sem símbolo: texto por perto
        const pos = s ? posSimbolo(s) : (semSimbolo ? mundo(x, y) : null);
        if (!pos) return dizer('Clique no símbolo do poste (ou ligue «sem símbolo»).');
        mudar(() => {
            concluirAtual();
            let i = pontoPerto(pos, false);
            if (i < 0) i = criarPonto(pos, false);
            atual = { tipo: 'ponto', obj: proj.pontos[i] }; selecionarDono(atual);
        });
        dizer(selecao ? proj.pontos[selecao.i].numero + ' escolhido' + (s ? '' : ' (sem símbolo)') + ': clique nas anotações dele e tecle Enter para conferir as operações.' : '');
    }
    async function concluir() {
        if (ferramenta === 'pt-p' && atual && indiceDe(atual) >= 0) return confirmarPoste();
        if (modoMont === 'pt' && atual) {
            const n = atual.obj.numero, q = atual.obj.campos.length;
            mudar(() => concluirAtual());
            dizer(q ? n + ' concluído (' + q + ' linha(s)). Clique no próximo ' + (ferramenta === 'pt-c' ? 'cabo.' : 'poste.') : 'Nada marcado: ' + n + ' descartado. Clique no próximo.');
        } else if (ferramenta === 'cabo') concluirCabo();
    }

    // ── TASK-271: leitura das anotações escolhidas (MapaManual.CamposDosTextos do plugin) ──
    const OPS_REAIS = ['I', '*I', 'R', '*R', 'M', '*M'];
    const limparTexto = t => String(t || '').replace(/\\P/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
    function paragrafos(r) {
        let raw = '';
        try { raw = textRaw(r); } catch (e) { return []; }
        return String(raw).replace(/\^J|\\P/g, '\n').split(/\r?\n/)
            .map(t => t.replace(/\\[a-z][^;]*;/gi, '').replace(/[{}]/g, '').trim()).filter(Boolean);
    }
    function corDoTexto(r) {
        try {
            const layer = String(val(r, 8, '0')), aci = num(r, 62, 256), hex = num(r, 420, -1);
            if (hex >= 0) return '#' + hex.toString(16).padStart(6, '0');
            const a = aci === 256 ? ((layers[layer] && layers[layer].color) ?? 7) : aci;
            return a === 7 ? '#000000' : (pacoteObraCad.aci[Math.abs(a)] || '#000000');
        } catch (e) { return '#000000'; }
    }
    // operação pela layer sem o Leitor (fallback): o nome da layer (TASK-269)
    function opPelaLayer(layer) {
        const l = String(layer || '').trim().toUpperCase(), lv = /_LV$/.test(l) ? '*' : '';
        return /INSTALANDO/.test(l) ? lv + 'I' : /REMOVENDO|REMOVER/.test(l) ? lv + 'R' : /REALOCANDO|REAPLICANDO/.test(l) ? lv + 'M' : null;
    }
    /** Textos → campos {l, texto, op, origem, entidade, h}: ordem de leitura (de cima para baixo, da esquerda para a direita), um por parágrafo;
     * com as regras do projeto o ativo e a operação vêm do Leitor; sem regra = F; continuação do mesmo MTEXT sem regra junta ao campo de cima;
     * parágrafo que a regra já juntou ao ativo de cima (vizinhança: «linhas de baixo do mesmo MTEXT») não vira campo. */
    async function camposDosTextos(textos) {
        const ordem = textos.slice().sort((a, b) => pt(b)[1] - pt(a)[1] || pt(a)[0] - pt(b)[0]);
        const itens = [];
        for (const r of ordem) {
            const p = pt(r), layer = String(val(r, 8, '0')), cor = corDoTexto(r), h = handleDe(r);
            paragrafos(r).forEach((texto, parte) => itens.push({ texto, cor, layer, pagina: 1, _x: p[0], _y: p[1], _sel: itens.length, _h: h, _parte: parte }));
        }
        const lidos = new Map(), opsDaLayer = new Map();
        let comRegras = false;
        try {
            if (typeof lerObraCad === 'function' && typeof regrasObraCad !== 'undefined' && typeof pacoteObraCad !== 'undefined') {
                const perfil = regrasObraCad.carregar() || {};
                const proc = perfil.processamento ?? pacoteObraCad.processamento, cls = perfil.classificacao ?? pacoteObraCad.classificacao;
                const r = await lerObraCad(itens.map((x, i) => Object.assign({}, x, { index: i })), proc, cls);
                const exp = r.exportados || [];                                                  // exportados[i] ↔ itens[i]; _raw das linhas = o exportado
                exp.forEach((e, i) => { if (e && OPS_REAIS.includes(e.operacao)) opsDaLayer.set(i, e.operacao); });
                for (const l of (r.outros || []).concat(r.cabos || [])) { const i = l && l._raw ? exp.indexOf(l._raw) : -1; if (i >= 0) lidos.set(i, l); }
                comRegras = true;
            }
        } catch (e) { dizer('Leitor indisponível (' + (e.message || e) + '): a operação vem do nome da layer.'); }
        const campos = [];
        let anterior = null, itemAnterior = null;
        for (const it of itens) {
            const l = lidos.get(it._sel);
            let ativo = l ? String(l.ativo || '').trim() : '', op = l && OPS_REAIS.includes(l.operacao) ? l.operacao : null, ent = l ? String(l.entidade || '') : '';
            if (!comRegras) { op = opPelaLayer(it.layer); ativo = op ? limparTexto(it.texto) : ''; ent = ''; }
            const temRegra = !!(ativo && op);
            const limpo = limparTexto(it.texto);
            if (!temRegra && anterior && itemAnterior && itemAnterior._h === it._h && anterior.texto.includes(limpo)) { itemAnterior = it; continue; }   // já está no ativo de cima
            if (!temRegra && anterior && itemAnterior && it._parte > 0 && itemAnterior._h === it._h) {                                              // continuação do mesmo MTEXT
                if (limpo) anterior.texto = anterior.texto.replace(/[\s,/]+$/, '') + ', ' + limpo;
                itemAnterior = it; continue;
            }
            const opLayer = !temRegra && comRegras && opPelaLayer(it.layer) ? opsDaLayer.get(it._sel) : null;   // layer de operação, mas nenhuma regra classifica o texto
            const c = temRegra ? { l: campos.length + 1, texto: ativo, op, origem: 'regra', entidade: ent && ent !== '0' ? ent : undefined, h: it._h }
                : opLayer ? { l: campos.length + 1, texto: limpo, op: opLayer, origem: 'layer', h: it._h }
                : { l: campos.length + 1, texto: limpo, op: 'F', origem: 'sem regra', h: it._h };
            if (!c.texto) continue;
            campos.push(c); anterior = c; itemAnterior = it;
        }
        return campos;
    }
    async function confirmarPoste() {
        const p = atual && atual.obj;
        if (!p) return;
        if (!selTextos.length && !p.campos.length) { mudar(() => concluirAtual()); return dizer('Nenhuma anotação escolhida: ' + p.numero + ' descartado. Clique no próximo poste.'); }
        dizer('Lendo as anotações com as regras do projeto…');
        const novos = selTextos.length ? await camposDosTextos(selTextos) : [];
        const base = p.campos.map((c, i) => Object.assign({ l: c.l || i + 1 }, c));
        const desloc = base.reduce((m, c) => Math.max(m, c.l || 0), 0);
        const r = await janelaCampos('Ponto ' + p.numero + (p.aproximado ? ' · sem símbolo (posição da anotação)' : ' · poste'), base.concat(novos.map(c => Object.assign(c, { l: c.l + desloc }))), p.nome, p.comentario, false);
        if (!r) return dizer(p.numero + ': janela cancelada — continue escolhendo as anotações (Enter abre de novo; Esc descarta).');
        mudar(() => { p.campos = r.campos; p.nome = r.nome; p.comentario = r.comentario; concluirAtual(); });
        dizer(p.numero + ' concluído: ' + resumoCampos(p.campos) + '. Clique no próximo poste.');
    }
    const resumoCampos = cs => cs.map(c => (c.op === 'I' ? '' : c.op + ' ') + c.texto).join(' / ').slice(0, 160) || 'sem linhas';
    async function editarPonto(i) {
        const p = proj.pontos[i];
        if (!p) return;
        const r = await janelaCampos('Ponto ' + p.numero, p.campos.map((c, k) => Object.assign({ l: c.l || k + 1 }, c)), p.nome, p.comentario, true);
        if (!r) return;
        if (r.excluir) return mudar(() => { proj.pontos.splice(proj.pontos.indexOf(p), 1); selecao = null; });
        mudar(() => { p.campos = r.campos; p.nome = r.nome; p.comentario = r.comentario; });
    }

    // ── TASK-271: janela de campos (TelaCamposMapa do plugin): nome - comentário; linhas L com o texto e a operação; «Todos»; + Novo campo / + Nova linha ──
    function janelaCampos(titulo, campos, nome, comentario, podeExcluir) {
        return new Promise(resolve => {
            janelaAberta = true;
            const linhas = campos.map(c => Object.assign({}, c));
            const fundo = el('div', { id: 'mpJanela', role: 'dialog', 'aria-modal': 'true', 'aria-label': titulo });
            const caixa = el('div', { class: 'mpj-caixa' });
            const inNome = el('input', { type: 'text', value: nome || '', placeholder: 'Nome', 'aria-label': 'Nome do ponto', style: 'flex:0 0 120px' });
            const inCom = el('input', { type: 'text', value: comentario || '', placeholder: 'Comentário (rua, referência)', 'aria-label': 'Comentário' });
            const corpo = el('div', { class: 'mpj-linhas' });
            const resumo = el('p', { class: 'mpj-dim' });
            const fechar = r => { document.removeEventListener('keydown', teclas, true); fundo.remove(); janelaAberta = false; aplicarCores(); redesenhar(); resolve(r); };
            const confirmar = () => {
                const saida = linhas.filter(c => String(c.texto || '').trim()).map(c => Object.assign({}, c, { texto: String(c.texto).trim().toUpperCase() }));
                fechar({ campos: saida, nome: inNome.value.trim(), comentario: inCom.value.trim() });
            };
            function desenhar() {
                corpo.replaceChildren();
                linhas.forEach((c, i) => {
                    const l = el('input', { type: 'number', min: '1', max: '99', value: String(c.l || 1), 'aria-label': 'Linha do texto', class: 'mpj-l' });
                    l.oninput = () => { const v = Math.max(1, Math.min(99, Math.round(Number(l.value) || 1))); c.l = v; };
                    const tx = el('input', { type: 'text', value: c.texto || '', 'aria-label': 'Ativo da linha ' + (i + 1), spellcheck: 'false' });
                    tx.oninput = () => { c.texto = tx.value; atualizar(); };
                    const ops = el('div', { class: 'mpj-ops', role: 'radiogroup', 'aria-label': 'Operação' });
                    for (const o of OPS) {
                        const b = botao(o, () => { c.op = o; c.origem = 'manual'; desenhar(); }, { role: 'radio', 'aria-checked': String(c.op === o), title: NOME_OP[o] });
                        b.style.setProperty('--c', corTela(o)); ops.append(b);
                    }
                    const origem = el('span', { class: 'mpj-dim', text: c.origem === 'regra' ? 'regra' : c.origem === 'sem regra' ? 'sem regra' : '' });
                    const del = botao('×', () => { linhas.splice(i, 1); desenhar(); }, { title: 'Apagar o campo', 'aria-label': 'Apagar o campo' });
                    corpo.append(el('div', { class: 'mpj-linha' }, [l, tx, ops, origem, del]));
                });
                atualizar();
            }
            const atualizar = () => {
                const v = linhas.filter(c => String(c.texto || '').trim());
                const n = {}; for (const c of v) n[c.op] = (n[c.op] || 0) + 1;
                resumo.textContent = v.length + ' campo(s) · ' + (OPS.filter(o => n[o]).map(o => o + ' ' + n[o]).join(' · ') || 'nenhum') +
                    (n.F ? ' · F = fictício (não orça; texto sem regra entra assim)' : '');
            };
            const todos = el('div', { class: 'mpj-ops' }, [el('span', { class: 'mpj-dim', text: 'Todos:' })].concat(OPS.map(o => {
                const b = botao(o, () => { for (const c of linhas) { c.op = o; c.origem = 'manual'; } desenhar(); }, { title: 'Todos os campos: ' + NOME_OP[o] });
                b.style.setProperty('--c', corTela(o)); return b;
            })));
            const ultimo = () => linhas[linhas.length - 1];
            const rodapeCampos = el('div', { class: 'mpj-barra' }, [
                botao('+ Novo campo', () => { const u = ultimo(); linhas.push({ l: u ? u.l : 1, texto: '', op: u ? u.op : 'I', origem: 'manual' }); desenhar(); focarUltimo(); }),
                botao('+ Nova linha', () => { const u = ultimo(); linhas.push({ l: linhas.reduce((m, c) => Math.max(m, c.l || 0), 0) + 1, texto: '', op: u ? u.op : 'I', origem: 'manual' }); desenhar(); focarUltimo(); }),
                resumo]);
            const focarUltimo = () => { const t = corpo.querySelectorAll('input[type=text]'); if (t.length) t[t.length - 1].focus(); };
            const acoes = el('div', { class: 'mpj-barra mpj-fim' }, [
                el('span', { class: 'mpj-dim', text: 'Ctrl+Enter confirma · Esc cancela' }),
                ...(podeExcluir ? [botao('Excluir ponto', () => { if (confirm('Excluir este ponto da montagem?')) fechar({ excluir: true }); })] : []),
                botao('Cancelar', () => fechar(null)),
                botao('Confirmar ponto (Ctrl+Enter)', confirmar, { class: 'mpj-ok' })]);
            caixa.append(el('h3', { text: titulo }), el('div', { class: 'mpj-barra' }, [inNome, el('b', { text: '-' }), inCom]),
                el('div', { class: 'mpj-barra' }, [el('b', { text: 'CAMPOS (L = linha do texto)' }), todos]), corpo, rodapeCampos, acoes);
            fundo.append(caixa);
            function teclas(e) {
                if (e.key === 'Escape') { e.preventDefault(); e.stopImmediatePropagation(); fechar(null); }
                else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); e.stopImmediatePropagation(); confirmar(); }
                else e.stopPropagation();                                                // as teclas do OrçaView não valem com a janela aberta
            }
            document.addEventListener('keydown', teclas, true);
            fundo.addEventListener('keyup', e => e.stopPropagation());
            if (!linhas.length) linhas.push({ l: 1, texto: '', op: 'I', origem: 'manual' });
            desenhar();
            (cv.closest('main') || document.body).append(fundo);
            const primeiro = corpo.querySelector('input[type=text]'); if (primeiro) primeiro.focus();
        });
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
        if (ferramenta === 'texto-p' || ferramenta === 'texto-c') {
            const r = textoEm(x, y);
            if (!r) return dizer('Clique num texto do desenho.');
            marcarTexto(r);
        } else if (ferramenta === 'pt-p' || ferramenta === 'pt-c') {
            clicarPt(x, y);
        } else if (ferramenta === 'ponto') {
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
            const rt = textoEm(x, y), ht = rt ? handleDe(rt) : '', dt = ht ? camposComHandle(ht) : [];
            if (dt.length) {                                                              // clicou num texto que já está no projeto
                if (ferramenta === 'apagar') { mudar(() => removerMarca(ht)); return dizer('Texto tirado do projeto.'); }
                selecao = { tipo: dt[0].tipo, i: (dt[0].tipo === 'ponto' ? proj.pontos : proj.cabos).indexOf(dt[0].dono) }; listar(); redesenhar(); rolarParaSelecao(); return;
            }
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
        if (!ativoFerr(e) || janelaAberta) return;
        e.stopImmediatePropagation(); e.preventDefault();
        const foco = document.activeElement;
        if (foco && foco !== document.body && foco.blur) foco.blur();                      // as teclas I R M F L P C Enter Esc passam a valer no desenho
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
        if (!aberto || !ferramenta || janelaAberta) return;
        const alvo = e.target && e.target.tagName;
        const digitando = alvo === 'TEXTAREA' || alvo === 'SELECT' || (alvo === 'INPUT' && !/^(radio|checkbox|button)$/i.test(e.target.type || ''));
        if (digitando) return;
        if (e.ctrlKey || e.metaKey || e.altKey) return;
        const k = e.key, parar = () => { e.stopImmediatePropagation(); e.preventDefault(); };
        if (k === 'Enter' && (ferramenta === 'cabo' || ferramenta === 'pt-p' || ferramenta === 'pt-c')) { parar(); concluir(); }
        else if (k === 'Escape') {
            parar();
            if (atual) mudar(() => concluirAtual());
            else if (rascunho.length) { rascunho = []; redesenhar(); } else escolher(null);
        }
        else if (k === 'Backspace' && ferramenta === 'cabo' && rascunho.length) { parar(); rascunho.pop(); redesenhar(); }
        else if (/^[irmf]$/i.test(k)) { parar(); definirOp(k.toUpperCase()); }
        else if (k === 'l' || k === 'L') { parar(); alternarLV(); }
        else if ((k === 'p' || k === 'P') && (modoMont === 'texto' || modoMont === 'pt')) { parar(); escolher(modoMont === 'texto' ? 'texto-p' : 'pt-p'); }
        else if ((k === 'c' || k === 'C') && (modoMont === 'texto' || modoMont === 'pt')) { parar(); escolher(modoMont === 'texto' ? 'texto-c' : 'pt-c'); }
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
 #mpJanela{position:absolute;inset:0;z-index:40;background:#0009;display:flex;align-items:center;justify-content:center;font:13px system-ui,sans-serif;color:#e4e8ee}
 #mpJanela .mpj-caixa{width:min(960px,calc(100% - 16px));max-height:calc(100% - 16px);display:flex;flex-direction:column;gap:8px;background:#222a35;border:1px solid #65758a;border-radius:8px;box-shadow:0 8px 28px #000a;padding:10px 12px}
 #mpJanela h3{margin:0;color:#ffbf65;font-size:15px}
 #mpJanela .mpj-barra{display:flex;flex-wrap:wrap;gap:6px 8px;align-items:center}
 #mpJanela .mpj-fim{justify-content:flex-end;border-top:1px solid #46566b;padding-top:8px}
 #mpJanela .mpj-linhas{overflow:auto;min-height:60px;display:grid;gap:3px;border:1px solid #46566b;border-radius:6px;padding:6px;background:#1b222c}
 #mpJanela .mpj-linha{display:flex;gap:6px;align-items:center}
 #mpJanela .mpj-linha input[type=text]{flex:1;min-width:120px}
 #mpJanela .mpj-l{width:54px;flex:0 0 54px}
 #mpJanela .mpj-ops{display:flex;gap:3px;flex-wrap:wrap;align-items:center}
 #mpJanela .mpj-ops button{min-width:38px;padding:3px 4px;border-left:4px solid var(--c)}
 #mpJanela .mpj-ops button[aria-checked=true]{background:#37506b;border-color:#8ab4df;border-left-color:var(--c);font-weight:700}
 #mpJanela button,#mpJanela input{font:inherit;color:#eee;background:#10151c;border:1px solid #526174;border-radius:5px;padding:4px 7px;min-height:28px}
 #mpJanela button{cursor:pointer} #mpJanela .mpj-ok{background:#2f5d3a;border-color:#6fbf86;font-weight:600}
 #mpJanela input:focus,#mpJanela button:focus-visible{outline:2px solid #8ab4df;outline-offset:1px}
 #mpJanela .mpj-dim{color:#9fb0c4;font-size:12px;margin:0}
 @media (max-width:700px){#mpJanela .mpj-linha{flex-wrap:wrap}}
` });

    const botao = (texto, onclick, attrs) => { const b = el('button', Object.assign({ type: 'button', text: texto }, attrs || {})); b.onclick = onclick; return b; };
    async function preMontar(modo) {
        if ((proj.pontos.length || proj.cabos.length) && !confirm('A leitura substitui a montagem atual. Continuar?')) return;
        botaoLeitor.disabled = botaoLeitorRN.disabled = true; dizer('Lendo o desenho…');
        try {
            const r = await lerDoDesenho(modo);
            mudar(() => { proj.pontos = r.pontos; proj.cabos = r.cabos; selecao = null; atual = null; });
            const falhas = [r.semPosicao ? r.semPosicao + ' linha(s) sem posição' : '', r.semGeometria ? r.semGeometria + ' cabo(s) sem geometria' : ''].filter(Boolean);
            dizer(r.pontos.length + ' ponto(s) e ' + r.cabos.length + ' cabo(s) lidos' + (r.textosSoltos ? ' dos textos do desenho (sem notas estruturadas)' : '') + (falhas.length ? ' · fora: ' + falhas.join(', ') : '') + '. Confira e complete.');
        } catch (e) { dizer(e.message || String(e)); } finally { botaoLeitor.disabled = botaoLeitorRN.disabled = false; }
    }
    const botaoLeitor = botao('Ler (Leitor)', () => preMontar('leitor'), { title: 'Pré-monta com as regras do Leitor, como o Exportar .obra' });
    const botaoLeitorRN = botao('Ler (Leitor + RN)', () => preMontar('combinado'), { title: 'Pré-monta com o Leitor e as notas RN, como o Exportar .obra (Leitor + RN)' });

    // ── modos e ferramentas ──
    const MODOS = {
        texto: { nome: 'Só texto', ferr: [
            ['texto-p', 'Texto → Poste', 'Escolha a operação e clique nos textos dos postes (ex.: 9200D, N1): cada um entra no poste mais perto e fica colorido na hora. Clicar de novo tira (ou troca a operação).'],
            ['texto-c', 'Texto → Cabo', 'Escolha a operação e clique nos textos dos cabos: cada um entra na linha de cabo mais perta e fica colorido na hora.']] },
        pt: { nome: 'Texto + ponto/cabo', ferr: [
            ['pt-p', 'Poste + textos', 'Como no plugin: clique no poste (ou direto numa anotação, para poste sem símbolo) e nas anotações dele (ficam amarelas; de novo tira). Enter lê com as regras do projeto (a operação vem da layer: instalando, removendo, reaplicando e as LV; sem regra = F) e abre a janela para conferir e trocar a operação de cada linha.'],
            ['pt-c', 'Cabo + textos', 'Clique na linha do cabo (na polilinha vale o trecho clicado), depois nos textos dele; Enter conclui e vai para o próximo.']] },
        digitar: { nome: 'Digitar', ferr: [
            ['ponto', '+ Ponto', 'Clique no desenho para criar um ponto (poste) e digite as linhas na lista. Pode encaixar no OSNAP.'],
            ['cabo', '+ Cabo', 'Clique os vértices; segundo clique no mesmo lugar, Enter ou Concluir termina. Backspace volta um vértice.']] }
    };
    const COMUNS = [['selecionar', 'Selecionar', 'Clique num ponto, cabo ou texto marcado para editar na lista.'], ['apagar', 'Apagar', 'Clique num ponto, cabo ou texto marcado para tirá-lo do projeto.']];
    const DICAS = {};
    for (const m of Object.values(MODOS)) for (const f of m.ferr) DICAS[f[0]] = f[2];
    for (const f of COMUNS) DICAS[f[0]] = f[2];
    const ferrBotoes = {};
    const ferrArea = el('div', { class: 'mp-linha', style: 'flex-wrap:wrap' });
    const radiosModo = Object.keys(MODOS).map(k => {
        const r = el('input', { type: 'radio', name: 'mp-modo', value: k }); if (k === modoMont) r.checked = true;
        r.onchange = () => { modoMont = k; renderFerr(); escolher(MODOS[k].ferr[0][0]); };
        return el('label', {}, [r, document.createTextNode(' ' + MODOS[k].nome)]);
    });
    const botaoConcluir = botao('Concluir ⏎ próximo', () => concluir(), { hidden: '', title: 'Enter: conclui este poste/cabo e passa ao próximo' });
    const chkSimbolo = el('input', { type: 'checkbox', checked: '' });
    chkSimbolo.onchange = () => { semSimbolo = chkSimbolo.checked; };
    const rotSimbolo = el('label', { class: 'mp-dim', title: 'Em Poste + textos: clicar onde não há símbolo cria o ponto naquele lugar' }, [chkSimbolo, document.createTextNode(' Poste sem símbolo: criar o ponto onde clicar')]);
    function renderFerr() {
        ferrArea.replaceChildren();
        for (const k in ferrBotoes) delete ferrBotoes[k];
        for (const [id, t, dica] of MODOS[modoMont].ferr.concat(COMUNS)) {
            const b = botao(t, () => escolher(ferramenta === id ? null : id), { 'aria-pressed': String(id === ferramenta), title: dica });
            ferrBotoes[id] = b; ferrArea.append(b);
        }
        ferrArea.append(botaoConcluir);
        rotSimbolo.hidden = modoMont !== 'pt';
    }
    const barraFerr = el('fieldset', { 'data-mini': '' }, [el('legend', { text: 'Modo' }), ...radiosModo, ferrArea, rotSimbolo]);
    function escolher(id) {
        if (atual && id !== ferramenta) mudar(() => concluirAtual());
        ferramenta = id; rascunho = []; cursor = null;
        for (const k in ferrBotoes) ferrBotoes[k].setAttribute('aria-pressed', String(k === id));
        botaoConcluir.hidden = !(id === 'cabo' || id === 'pt-p' || id === 'pt-c');
        if (id && window.matchMedia && matchMedia('(max-width:700px)').matches) minimizar(true);   // celular: libera o desenho para tocar
        cv.style.cursor = id ? 'crosshair' : '';
        if (id) dizer(DICAS[id] + ' Teclas: I R M F operação · L linha viva · P/C poste/cabo · Esc sai.');
        redesenhar();
    }

    // operação das linhas novas: I R M F + linha viva (*)
    const NOMES_BASE = { I: 'Instalar', R: 'Remover', M: 'Manter', F: 'Fictício' };
    const opBotoes = {};
    const lv = el('input', { type: 'checkbox', id: 'mp-lv' });
    function sincOp() {
        opPadrao = (lvOn && opBase !== 'F' ? '*' : '') + opBase;
        for (const k in opBotoes) opBotoes[k].setAttribute('aria-pressed', String(k === opBase));
        lv.checked = lvOn; lv.disabled = opBase === 'F';
        gravar();
    }
    function definirOp(b) { opBase = b; sincOp(); dizer('Operação: ' + opPadrao + ' · ' + NOME_OP[opPadrao]); }
    function alternarLV() { if (opBase === 'F') return; lvOn = !lvOn; sincOp(); dizer('Operação: ' + opPadrao + ' · ' + NOME_OP[opPadrao]); }
    lv.onchange = () => { lvOn = lv.checked; sincOp(); };
    const linhaOps = el('div', { class: 'mp-linha', style: 'flex-wrap:wrap' });
    for (const b of ['I', 'R', 'M', 'F']) {
        const bt = botao(b + ' · ' + NOMES_BASE[b], () => definirOp(b), { 'aria-pressed': String(b === opBase), title: 'Tecla ' + b });
        bt.style.borderLeft = '5px solid ' + corTela(b); opBotoes[b] = bt; linhaOps.append(bt);
    }
    const legenda = el('div', { class: 'mp-leg' }, ['I', '*I', 'R', '*R', 'M', '*M'].map(o => { const s = el('span', { text: o + ' ' + NOME_OP[o].replace(/ \(linha viva\)/, ' LV') }); s.style.setProperty('--c', corTela(o)); return s; }));
    const blocoOp = el('fieldset', { 'data-mini': '' }, [el('legend', { text: 'Operação dos textos novos' }), linhaOps, el('label', {}, [lv, document.createTextNode(' Linha viva (*) · tecla L')]), legenda]);
    renderFerr(); sincOp();

    const chkCores = el('input', { type: 'checkbox', checked: '' });
    chkCores.onchange = () => { coresLigadas = chkCores.checked; draw(true); };
    const chkLayers = el('input', { type: 'checkbox' });
    chkLayers.onchange = () => { mostrarLayers = chkLayers.checked; draw(true); };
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
                const ponte = window.OrcaViewPonte, via = enviar === 'ir' ? 'ir' : 'enviar';
                if (!ponte || !ponte[via](nomeArq, texto)) { dizer('Abra o OrçaView pelo OrçaCore para enviar; por aqui, baixe o .obra.'); return; }
                dizer((via === 'ir' ? 'Indo para o OrçaCore…' : 'Obra enviada ao OrçaCore.') + (pend.length ? ' Pendências: ' + pend.join(' · ') : ''));
            } else {
                baixarTexto(nomeArq, texto);
                dizer('Arquivo ' + nomeArq + ' gerado.' + (pend.length ? ' Pendências: ' + pend.join(' · ') : ' Sem pendências de vínculo.'));
            }
        } catch (e) { dizer(e.message || String(e)); }
    }
    const botaoBaixar = botao('Baixar .obra', () => exportar(false));
    const botaoIr = botao('Ir para o OrçaCore', () => exportar('ir'), { title: 'Abre o Resumo do OrçaCore já preenchido com esta montagem (nas tabelas da tela, sem salvar: lá você salva numa obra ou não)' });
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
        if (confirm('Apagar toda a montagem?')) mudar(() => { proj.pontos = []; proj.cabos = []; selecao = null; atual = null; });
    });

    const botaoMini = botao('▾', () => minimizar(!painel.classList.contains('mini')), { 'aria-label': 'Recolher ou expandir o painel', title: 'Recolher (deixa só as ferramentas e libera o desenho)' });
    function minimizar(on) { painel.classList.toggle('mini', on); botaoMini.textContent = on ? '▴' : '▾'; }
    painel.append(
        el('div', { class: 'mp-barra' }, [el('h3', { text: 'Montar projeto' }), botaoMini, botao('×', () => abrirPainel(false), { 'aria-label': 'Fechar', title: 'Fechar (a montagem fica guardada)' })]),
        el('div', { class: 'mp-corpo' }, [
            barraFerr, blocoOp,
            el('fieldset', {}, [el('legend', { text: 'Pré-montar pela leitura' }), botaoLeitor, botaoLeitorRN]),
            el('label', { class: 'mp-dim' }, [chkCores, document.createTextNode(' Cores da AuditaLayers (só o que está no projeto; o resto fica branco)')]),
            el('label', { class: 'mp-dim' }, [chkLayers, document.createTextNode(' Mostrar também as notas já coloridas pelas layers POSTE_*')]),
            el('div', { class: 'mp-linha' }, [botaoDesfazer, botaoRefazer, botaoLimpar]),
            resumoEl, lista]),
        el('div', { class: 'mp-rodape' }, [
            el('div', { class: 'mp-linha' }, [inNome, inNumero]),
            el('div', { class: 'mp-linha' }, [botaoIr, botaoBaixar, botaoEnviar, botaoAbrir, entradaArq]),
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
            cab.append(nome, com, botao('Janela…', () => editarPonto(i), { title: 'Abrir a janela de campos do ponto (como no plugin)' }), botao('Ir', () => irPara(p.x, p.y), { title: 'Centralizar no desenho' }), botao('×', () => mudar(() => { proj.pontos.splice(i, 1); selecao = null; }), { 'aria-label': 'Apagar o ponto', title: 'Apagar o ponto' }));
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
        if (!on) { if (atual) mudar(() => concluirAtual()); escolher(null); }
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
                if (OPS.includes(salvo.opPadrao)) { opBase = salvo.opPadrao.replace('*', ''); lvOn = salvo.opPadrao.startsWith('*'); sincOp(); }
                inNome.value = proj.nome || ''; inNumero.value = proj.numero || '';
            }
        } catch (e) { /* armazenamento indisponível ou corrompido: começa vazio */ }
        atualizarResumo();
        const sincIntegrado = () => { const p = window.OrcaViewPonte, on = !!(p && p.integrado && p.integrado()); botaoEnviar.disabled = botaoIr.disabled = !on; botaoIr.hidden = !on; };
        sincIntegrado();
        setInterval(sincIntegrado, 1500);
    }
    window.OrcaViewMontar = {
        COR, OPS, deLeitura, linhasDoModelo, gerarObra, lerDoDesenho,
        estado: () => proj, definir: p => { proj = p; selecao = null; listar(); redesenhar(); },
        abrir: on => abrirPainel(on !== false), escolher, definirOp, alternarLV, marcarTexto, concluir,
        camposDosTextos, janelaCampos, escolherTexto, selecionados: () => selTextos.slice()
    };
    montar();
})();
