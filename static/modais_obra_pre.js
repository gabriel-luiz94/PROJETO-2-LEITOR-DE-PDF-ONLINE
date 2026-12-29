/*
 * modais_obra_pre.js (TASK-348/349) — "Preencher pela obra" dos modais Conexões e Apoios: calcula o que a obra pede a partir das estruturas, dos cabos, dos
 * vínculos e dos trafos, e o que ainda falta, descontando o que já está em Demais Ativos.
 * Conexões segue a macro atualizarTudo (Ctrl+Shift+K) e Apoios a ValidarPostes (Ctrl+Shift+U) da planilha da Paraíba, sem repetir o que a base já gera
 * (GLV da chave, H1 do aterramento, suporte e terminais dos trafos de 15 a 45 kVA) e sem os erros delas (ver .ai/tasks/TASK-348 e TASK-349).
 * Sem DOM; testado em Node (tests/test_modais_obra_pre_348.py e tests/test_modais_obra_pre_349.py).
 */
(function (raiz) {
    'use strict';
    const D = (typeof module !== 'undefined' && module.exports) ? require('./modais_obra_dados.js') : raiz.ModaisObraDados;

    /* f = família do cabo; a = alças (a2: metade é do 2º cabo); l = laços, ld = laço duplo, p = isoladores pilar (o laço não passa deles);
     * ct / cm = cunha tri / mono; cx = conexão multiplex; h1 = conector do neutro; rol = laço de roldana do neutro; tr = transição nu/protegido. */
    const ESTRUTURAS = {
        N1: { f: 'NU', l: 3, p: 3 }, N2: { f: 'NU', l: 3, ld: 1, p: 6 }, N3: { f: 'NU', a: 3, l: 1.5, p: 1, ct: 0.5 }, N4: { f: 'NU', a: 6, a2: 1, l: 3, p: 3, ct: 1 },
        N120: { f: 'NU', l: 2, p: 2 }, N220: { f: 'NU', l: 2, ld: 1, p: 4 }, N320: { f: 'NU', a: 2, l: 1, p: 1, cm: 1 }, N420: { f: 'NU', a: 4, a2: 1, l: 2, p: 2, cm: 2 },
        ISOL: { f: 'NU', a: 1, l: 1, p: 1, cm: 1 }, S0T: { f: 'NU', a: 2, a2: 1 },
        U1: { f: 'NU', l: 1, p: 1, rol: 1 }, U2: { f: 'NU', l: 1, ld: 1, p: 2, rol: 1 }, U3: { f: 'NU', a: 2, cm: 0.5, h1: 0.5 }, U4: { f: 'NU', a: 4, a2: 1, l: 1, p: 1, cm: 1, h1: 1 },
        S22: { f: 'CA', a: 4, a2: 1 }, S33: { f: 'CA', a: 6, a2: 1 }, S44: { f: 'CA', a: 8, a2: 1 }, S55: { f: 'CA', a: 10, a2: 1 },
        CE3: { f: 'PR', a: 3, ct: 0.5 }, CE4: { f: 'PR', a: 6, a2: 1, ct: 1 }, CE3U: { f: 'PR', a: 1, cm: 0.5 }, CE4U: { f: 'PR', a: 2, a2: 1, cm: 1 }, ISOLP: { f: 'PR', a: 3 },
        N3CE3: { tr: 1, a: 3, ct: 1 },
        SI3: { f: 'MULT', a: 1, cx: 0.5 }, SI4: { f: 'MULT', a: 2, a2: 1, cx: 1 }, BI2: { f: 'MULT', a: 1 }, BI3: { f: 'MULT', a: 2, a2: 1 }, BI4: { f: 'MULT', a: 2, a2: 1 }, BI5: { f: 'MULT', a: 1 },
        BI6: { f: 'MULT', a: 1 }, BI7: { f: 'MULT', a: 2, a2: 1 }, BI8: { f: 'MULT', a: 3 }, BI9: { f: 'MULT', a: 4, a2: 1 }
    };
    const IGUAIS = { TE: 'N4', HTE: 'N4', R3: 'N320', R4: 'N420', B320: 'N320', B420: 'N420', B120: 'N120', B220: 'N220', CE23: 'CE3', CEJ4: 'CE4', CE3CFU: 'CE3', B3CE3: 'N3CE3', N3CE3CFU: 'N3CE3', N3CE3PR: 'N3CE3', B3CE3PR: 'N3CE3' };
    const semVersao = nome => nome.replace(/(IV|PP300)$/, '');
    function estruturaDe(nome) {
        const n = semVersao(nome), x = IGUAIS[n] || (/^B[1-4]$/.test(n) ? 'N' + n[1] : n);
        return Object.prototype.hasOwnProperty.call(ESTRUTURAS, x) ? ESTRUTURAS[x] : null;
    }

    /** Texto do cabo ("3xCAA2 45m", "M3x1x70+70NI 30") → [{f, k, fases}]: família NU/CA/PR/MULT e o nome usado nos parâmetros da base (CAA2, P50, M3X70NI). */
    function cabosDoTexto(texto) {
        const t = String(texto == null ? '' : texto).toUpperCase().replace(/[[\]]/g, ''), saida = [];
        const re = /(?<![A-Z])(?:(\d+)\s*[X-]?\s*)?(?:(CAA|CAL|CA)\s*(336(?:[.,]4)?|1\/0|2\/0|4\/0|10|20|40|2|4)(?![\d/])|P\s*(50|120|185)(?!\d)(?:DP)?|M\s*([123])\s*X\s*(?:1\s*X\s*)?(\d+)(?:\s*\+\s*\d+)?\s*(NI)?|(MAM)(?![A-Z]))/g;
        for (const m of t.matchAll(re)) {
            const fases = m[1] ? Number(m[1]) : 1;
            if (m[2]) saida.push({ f: m[2] === 'CA' ? 'CA' : 'NU', k: m[2] + m[3].replace('/', '').replace(/[.,]4$/, ''), fases });
            else if (m[4]) saida.push({ f: 'PR', k: 'P' + m[4], fases });
            else if (m[8]) saida.push({ f: 'MULT', k: 'M2X10', fases: 1 });
            else saida.push({ f: 'MULT', k: `M${m[5] === '1' ? '2' : m[5]}X${m[6]}${m[7] || ''}`, fases: 1 });
        }
        return saida;
    }
    const cabo1 = v => cabosDoTexto(v)[0] || null;

    /* ───────────── onde cada coisa cai na grade ───────────── */
    const SEC = D.GRADES.conexoes.secoes.concat(D.GRADES.apoios.secoes);          // os nomes das seções não se repetem entre os dois modais
    const chaveDe = (secao, ativo, col) => {
        const s = SEC.find(x => x.nome === secao), i = s ? s.linhas.findIndex(l => (col == null ? l[2].includes(ativo) : l[2][col] === ativo)) : -1;
        return i < 0 ? null : `${secao}/${i}/${col == null ? s.linhas[i][2].indexOf(ativo) : col}`;
    };
    const chaveDaLinha = (secao, nome) => { const s = SEC.find(x => x.nome === secao), i = s.linhas.findIndex(l => l[0] === nome); return `${secao}/${i}/${s.linhas[i][2].findIndex(Boolean)}`; };
    const bitola = k => k.replace(/^(CAA|CAL|CA)/, '');
    function chaveAlca(c) {
        if (c.f === 'PR') return chaveDe('Grampo de ancoragem e cordoalha', `ALCA(${c.k})`);
        if (c.f !== 'MULT') return chaveDe('Alça para cabo nu', `ALCA(CAA${bitola(c.k)})`);
        return chaveDe('Alça para multiplex', `ALCA(M3X${c.k.slice(3).replace(/^120/, '70')})`);
    }
    const chaveLaco = (c, duplo) => (c.f === 'CA' ? chaveDe('Laço de roldana', `LACO(${c.k},ROLDANA)`) : c.f === 'NU' ? chaveDe('Laço', `LACO(${c.k}${duplo ? ',DUPLO' : ''})`) : null);
    /** Linha da Cunha com os dois cabos, em qualquer ordem. CAL e CA usam a mesma cunha do CAA. */
    function chaveCunha(a, b, col) {
        const n = c => (c.f === 'PR' ? c.k : 'CAA' + bitola(c.k)), x = n(a), y = n(b);
        for (const [p, q] of [[x, y], [y, x]]) { const k = chaveDe('Cunha', `CONC(${p},${q})`, 0); if (k) return k.replace(/\d$/, String(col)); }
        return null;
    }
    const mm2 = k => parseInt(k.slice(3), 10), ni = k => /NI$/.test(k);
    const chaveConexao = (c, d) => chaveDe('Conexões multiplex', `CONBT(${d && c.k[1] === '3' && d.k[1] === '3' && !ni(c.k) && !ni(d.k) && (mm2(c.k) >= 50) !== (mm2(d.k) >= 50) ? 'M3X70-35' : ni(c.k) ? 'M3X35NI' : c.k[1] === '2' ? (mm2(c.k) >= 35 ? 'M2X35' : 'M2X25') : mm2(c.k) >= 50 ? 'M3X70' : 'M3X35'})`);
    const chaveRabicho = c => chaveDe('Rabichos', c.k[1] === '2' ? (mm2(c.k) >= 35 ? 'RB' : 'RB25') : ni(c.k) ? 'RTNI' : mm2(c.k) >= 50 ? 'RT70' : 'RT');

    /** Divide `n` inteiros na proporção dos pesos (maiores restos). */
    function repartir(n, pesos) {
        const tot = pesos.reduce((s, x) => s + x, 0), exatos = pesos.map(p => n * p / tot), r = exatos.map(Math.floor);
        let falta = n - r.reduce((s, x) => s + x, 0);
        exatos.map((x, i) => [x - r[i], i]).sort((a, b) => b[0] - a[0] || a[1] - b[1]).forEach(([, i]) => { if (falta-- > 0) r[i]++; });
        return r;
    }

    const TRAFO = /^TR([123])(\d+)A?$/;
    const ELO = { 110: 'EF1H', 330: 'EF1H', 115: 'EF2H', 345: 'EF2H', 125: 'EF3H', 375: 'EF3H', 3112: 'EF5H', 3150: 'EF6K', 3225: 'EF10K', 3300: 'EF12K' };

    /* ───────────── o que a obra já tem ───────────── */
    const MESMO = { PRBTT: 'PR220T', PRBT: 'PR220', 'M3X1X70+70': 'M370', 'M3X1X70+70NI': 'M370NI', 'M3X1X120+70': 'M3120', 'M3X1X120+70NI': 'M3120NI', 'M2X1X35+35': 'M235' };
    const ativoDaChave = k => { const [sec, i, j] = k.split('/').length === 3 ? k.split('/') : [k.slice(0, k.lastIndexOf('/', k.lastIndexOf('/') - 1)), ...k.split('/').slice(-2)]; return D.geraDe(SEC.find(x => x.nome === sec).linhas[i][2][j])[0]; };
    /** O mesmo ativo escrito de outro jeito vira um nome só: "CONC(CAA2,cabo2=CAA10)" = "CONC(CAA10,CAA2)", "ALCA(M3X1X120+70)" = "ALCA(M3X70)". */
    function canonico(ativo) {
        const t = String(ativo).toUpperCase().replace(/[[\]\s]/g, ''), i = t.indexOf('('), nome = i < 0 ? t : t.slice(0, i);
        if (i < 0) return MESMO[nome] || nome;
        const args = t.slice(i + 1, t.lastIndexOf(')')).split(',').map(a => a.replace(/^[A-Z0-9_]+=/, '')).filter(a => a && a !== 'TOPO'), cs = args.map(cabo1);
        const chave = nome === 'ALCA' && cs[0] ? chaveAlca(cs[0]) : nome === 'CONC' && cs[0] && cs[1] ? chaveCunha(cs[0], cs[1], 0) : null;
        return chave ? ativoDaChave(chave).ativo : `${nome}(${args.join(',')})`;
    }

    /** Fecha a conta de um modal. `soma` = {chave: {n, de, extra}}; `fixo` = {chave: quantidade que já existe, quando não é o próprio ativo que diz}.
     *  → { valores: {chave: tudo o que a obra pede}, falta: {chave: o que falta}, tem: {chave: n}, de: {chave: origem}, avisos } */
    function fechar(soma, fixo, obra, avisos, descrever) {
        const estoque = new Map(), saida = { valores: {}, falta: {}, tem: {}, de: {}, avisos: [...new Set(avisos)] }, arred = n => Math.round(n * 100) / 100;
        (obra.existentes || (obra.linhas || []).flat().map(i => ({ ativo: i.nome, qtd: i.qtd }))).forEach(x => { const k = canonico(x.ativo); estoque.set(k, (estoque.get(k) || 0) + x.qtd); });
        soma.forEach((x, k) => {
            const inteiro = !/\(m\)\//.test(k), n = inteiro ? Math.ceil(Math.round(x.n * 1000) / 1000) : arred(x.n);
            if (!n) return;
            const g = ativoDaChave(k), a = canonico(g.ativo), ha = fixo.has(k) ? fixo.get(k) * g.vezes : estoque.get(a) || 0, usa = Math.min(ha, n * g.vezes), resta = arred(n * g.vezes - usa);
            if (!fixo.has(k)) estoque.set(a, ha - usa);
            saida.valores[k] = String(n); saida.tem[k] = arred(ha / g.vezes);
            saida.de[k] = descrever(new Map([...x.de].filter(([, q]) => q > 0))) + (x.extra ? `, ${x.extra}` : '');
            const mono = /^Cunha\/\d+\/1$/.test(k) && g.vezes === 3 ? k.replace(/1$/, '0') : null;          // da tri que falta em parte, o resto vai para a coluna mono
            const cheias = mono ? Math.floor(resta / 3) : inteiro ? Math.ceil(resta / g.vezes) : resta;
            if (cheias) saida.falta[k] = String(cheias);
            if (mono && resta % 3) { saida.falta[mono] = String(Number(saida.falta[mono] || 0) + resta % 3); if (!saida.de[mono]) { saida.de[mono] = saida.de[k]; saida.tem[mono] = 0; } }
        });
        return saida;
    }
    const conta = () => {
        const soma = new Map();
        const fonte = (mapa, nome, q, nota) => { const k = nome + '|' + (nota || ''); mapa.set(k, (mapa.get(k) || 0) + q); };
        const descrever = mapa => [...mapa].map(([k, q]) => { const [n, nota] = k.split('|'); return `${q} ${n}${nota ? ' ' + nota : ''}`; }).join(' + ');
        /** Soma (pode ser fração) num campo, com a origem; o arredondamento para cima é no fim. */
        function por(chave, n, nome, q, extra, nota) {
            if (!chave || !(n > 0)) return;
            const x = soma.get(chave) || { n: 0, de: new Map(), extra: '' };
            x.n += n; if (nome) fonte(x.de, nome, q, nota); if (extra) x.extra = extra;
            soma.set(chave, x);
        }
        return { soma, fonte, descrever, por };
    };
    const vaosDe120 = vaos => (vaos || []).filter(v => /^\*?I$/.test(v.op) && cabosDoTexto(v.texto).some(c => /^M3X120/.test(c.k))).length;

    /**
     * obra = { linhas: [[{nome, qtd, params, cabos}]], vaos: [{texto, op, comp}], existentes: [{ativo, qtd}], retensNaBase }
     *   linhas = o que se instala em cada linha de Demais Ativos (um ponto por linha), sem as linhas lançadas pelos modais; `cabos` = [[textos]] dos cabos
     *   vinculados a cada unidade da estrutura; existentes = tudo o que já está instalando em Demais Ativos, inclusive o que os modais lançaram.
     * → ver `fechar`; as chaves são as da grade do modal Conexões.
     */
    function preencher(obra) {
        const { soma, fonte, descrever, por } = conta(), avisos = [], semCabo = new Map(), fixo = new Map(), retens = new Map();

        /* cabos instalando, por família: vãos e teto de alças (2 por fase de cada vão) */
        const redes = new Map(), rab = new Map();
        (obra.vaos || []).forEach(v => {
            const inst = /^\*?I$/.test(v.op), mantem = /^\*?M$/.test(v.op);
            if (!inst && !mantem) return;
            if (mantem && obra.retensNaBase) return;                      // base de antes da v16: o RETENS_MAT ainda gera a alça e o rabicho
            if (mantem) {                                                  // retensionamento: 1 alça por fase de cada vão
                const cz = /CAZ\s*(9[.,]5|3X2[.,]?25)/i.exec(v.texto), alvos = cabosDoTexto(v.texto).map(c => [chaveAlca(c), c.fases, c.k]);
                if (cz) alvos.push([chaveDe('Grampo de ancoragem e cordoalha', cz[1][0] === '9' ? 'ALCA(CAZ9.5)' : 'ALCA(CAZ3X225)'), 1, 'CAZ']);
                alvos.forEach(([k, n, nome]) => { if (!k) { avisos.push(`${nome}: a alça do retensionamento não tem campo, preencha à mão`); return; } por(k, n, 'do retensionamento', n); retens.set(k, (retens.get(k) || 0) + n); });
            }
            cabosDoTexto(v.texto).forEach(c => {
                if (inst) { const x = redes.get(c.k) || Object.assign({ vaos: 0, teto: 0 }, c); x.vaos++; x.teto += 2 * c.fases; redes.set(c.k, x); }
                if (c.f === 'MULT') { const x = rab.get(c.k) || { c, n: 0, m: 0 }; x.n++; if (mantem) x.m++; rab.set(c.k, x); }
            });
        });
        const itens = (obra.linhas || []).flat(), qtdDe = re => itens.filter(i => re.test(i.nome)).reduce((s, i) => s + i.qtd, 0);
        const daFamilia = (f, liga) => {
            let l = [...redes.values()].filter(c => c.f === f);
            if (f === 'NU') { const pref = l.filter(c => /^CAL/.test(c.k) === !!liga); if (pref.length) l = pref; if (!l.length) l = [...redes.values()].filter(c => c.f === 'CA'); }
            if (f === 'CA' && !l.length) l = [...redes.values()].filter(c => c.f === 'NU');
            return l;
        };
        const principal = (f, liga) => daFamilia(f, liga).sort((a, b) => b.vaos - a.vaos)[0] || null;
        const faltaCabo = (nome, q) => semCabo.set(nome, (semCabo.get(nome) || 0) + q);

        /* bolos a repartir pelos vãos: alças, laços e conexões das estruturas sem cabo escrito */
        const bolos = new Map();
        const bolo = (tipo, f, liga, n, nome, q, nota) => {
            const k = [tipo, f, liga ? 1 : 0].join('/'), b = bolos.get(k) || { tipo, f, liga, n: 0, de: new Map() };
            b.n += n; fonte(b.de, nome, q, nota); bolos.set(k, b);
        };
        const cunha = (a, b, col, n, nome, q, meia, nota) => {
            const k = chaveCunha(a, b, col);
            if (k) por(k, n, nome, q, '', meia ? '(½ cada)' : nota || ''); else avisos.push(`${nome}: não há linha de cunha para ${a.k} com ${b.k}, preencha à mão`);
        };

        let temp = 0, h2 = 0;
        const cordoalha = { 3: 0, 4: 0 }, fonteTemp = new Map(), fonteH2 = new Map(), fonteH3 = new Map();
        const NOTA = 'por vínculo', ehMT = nome => /^(N|B[1-4]|U|CE|H?TE|ISOL|R[1-4])/.test(nome), ehMult = nome => /^(SI|BI)/.test(nome), sozinhas = new Map();
        const serve = (nome, c) => (ehMult(nome) ? c.f === 'MULT' : ehMT(nome) ? c.f !== 'MULT' : c.f !== 'PR' && c.f !== 'MULT');
        /** Cada estrutura com vínculo vira uma unidade com os seus cabos; sem vínculo, o item segue inteiro. */
        const unidades = it => ((it.cabos || []).some(l => l.length) && Number.isInteger(it.qtd) ? Array.from({ length: it.qtd }, (_, u) => Object.assign({}, it, { qtd: 1, ligados: (it.cabos[u] || []).flatMap(cabosDoTexto).filter(c => serve(it.nome, c)) })) : [it]);
        for (const linha of obra.linhas || []) {
          const meias = [], passam = [];                                   // com vínculo: estruturas de meia conexão do ponto e cabos que passam nele
          for (const it of linha.flatMap(unidades)) {
            const e = estruturaDe(it.nome), q = it.qtd, p = it.params || {}, lig = cabo1(p.CABO) ? [] : it.ligados || [], V = lig.length ? NOTA : '';
            if (!(q > 0)) continue;
            if (lig.length && !(e && (e.ct === 0.5 || e.cm === 0.5 || e.cx === 0.5))) passam.push({ nome: it.nome, c: lig[0] });
            if (!e) continue;
            const liga = /IV$/.test(it.nome), sim = n => String(p[n] || '').toUpperCase() === 'S';
            const c1 = cabo1(p.CABO) || lig[0] || null, c2 = cabo1(p.CABO2) || lig.slice(1).reverse().find(c => c.k !== lig[0].k) || lig[1] || c1, fam = e.tr ? null : e.f;
            if (/^CE(3|4|J4|23)/.test(it.nome) && !sim('CON')) { cordoalha[/4/.test(it.nome) ? 4 : 3] += q; fonte(fonteH3, it.nome, q, '(½ cada)'); }
            if (e.tr || /^CE3CFU/.test(it.nome)) {
                if (!sim('TEMP')) { temp += q; fonte(fonteTemp, it.nome, q); }
                if (!sim('CON')) { h2 += q; fonte(fonteH2, it.nome, q); }
            }
            if (e.tr) {
                const lados = (lig.length ? lig : [c1, cabo1(p.CABO2)]).filter(Boolean), nu = lados.find(c => c.f !== 'PR') || null, pr = lados.find(c => c.f === 'PR') || null;
                if (!sim('ALCA')) [[nu, 'NU'], [pr, 'PR']].forEach(([c, f]) => { if (c) por(chaveAlca(c), e.a * q, it.nome, q, '', V); else bolo('alca', f, liga, e.a * q, it.nome, q); });
                if (!sim('CON')) { const a = nu || principal('NU', liga), b = pr || principal('PR'); if (a && b) cunha(a, b, 1, q, it.nome, q, false, V); else if (b) cunha(b, b, 1, q, it.nome, q, false, V); else faltaCabo(it.nome, q); }
                continue;
            }
            if (e.a && !sim('ALCA')) {
                const n = e.a * (e.h1 && String(p.NEUTRO || 'S').toUpperCase() === 'N' ? 0.5 : 1) * q;
                if (!c1) bolo('alca', fam, liga, n, it.nome, q);
                else if (e.a2) { por(chaveAlca(c1), n / 2, it.nome, q, '', V); por(chaveAlca(c2), n / 2, it.nome, c1.k === c2.k ? 0 : q, '', V); }
                else por(chaveAlca(c1), n, it.nome, q, '', V);
            }
            if (e.l && !sim('LACO')) {
                const n = Math.min(Math.floor(e.l * q), e.p * q);
                if (c1) por(chaveLaco(c1, e.ld), n, it.nome, q, '', V); else bolo(e.ld ? 'duplo' : 'laco', fam, liga, n, it.nome, q);
            }
            if (e.rol && !sim('LACO') && String(p.NEUTRO || 'S').toUpperCase() !== 'N') por(chaveDe('Laço de roldana', 'LACO(CA2,ROLDANA)'), q, it.nome, q);
            if (sim('CON')) continue;
            const metade = e.cx === 0.5 || e.ct === 0.5 || e.cm === 0.5;
            if (metade && lig.length) meias.push({ nome: it.nome, c: c1, bt: !!e.cx, col: e.ct ? 1 : 0 });
            else {
                if (e.cx) { if (c1) por(chaveConexao(c1, c2), e.cx * q, it.nome, q, '', e.cx < 1 ? '(½ cada)' : V); else bolo('conexao', fam, liga, e.cx * q, it.nome, q, e.cx < 1 ? '(½ cada)' : ''); }
                if (e.ct || e.cm) { const a = c1 || principal(fam, liga), b = c1 ? c2 : a; if (a) cunha(a, b, e.ct ? 1 : 0, (e.ct || e.cm) * q, it.nome, q, metade, V); else faltaCabo(it.nome, q); }
            }
            if (e.h1 && String(p.NEUTRO || 'S').toUpperCase() !== 'N') por(chaveDaLinha('Perfuração e compressão', 'H1 neutro'), e.h1 * q, it.nome, q, '', e.h1 < 1 ? '(½ cada)' : '');
          }
          /* com vínculo, a conexão é entre o que existe no poste: fim de linha com fim de linha, ou com a estrutura que passa; sozinha não leva conexão */
          for (const bt of [false, true]) {
            const m = meias.filter(x => x.bt === bt);
            while (m.length) {
                const a = m.shift(), k = m.findIndex(x => bt || x.col === a.col), b = k >= 0 ? m.splice(k, 1)[0] : passam.find(x => (bt ? ehMult(x.nome) : ehMT(x.nome)));
                if (!b) { sozinhas.set(a.nome, (sozinhas.get(a.nome) || 0) + 1); continue; }
                const nomes = k >= 0 && a.nome === b.nome ? [[a.nome, 2]] : [[a.nome, 1], [b.nome, 1]];
                if (bt) { const ch = chaveConexao(a.c, b.c); por(ch, 1); nomes.forEach(([n, q]) => fonte(soma.get(ch).de, n, q, NOTA)); }
                else { const ch = chaveCunha(a.c, b.c, a.col); if (!ch) avisos.push(`${a.nome}: não há linha de cunha para ${a.c.k} com ${b.c.k}, preencha à mão`); else { por(ch, 1); nomes.forEach(([n, q]) => fonte(soma.get(ch).de, n, q, NOTA)); } }
            }
          }
        }
        if (sozinhas.size) avisos.push(`${[...sozinhas].map(([n, q]) => `${q} ${n}`).join(', ')} sem outro cabo no poste pelos vínculos: sem conexão`);

        for (const b of bolos.values()) {
            const cs = daFamilia(b.f, b.liga);
            if (!cs.length) { b.de.forEach((q, k) => { const n = k.split('|')[0]; if (!semCabo.has(n)) semCabo.set(n, q); }); continue; }
            const total = Math.ceil(b.n), vaos = cs.reduce((s, c) => s + c.vaos, 0), partes = repartir(total, cs.map(c => c.vaos));
            cs.forEach((c, i) => {
                let n = partes[i];
                if (b.tipo === 'alca' && n > c.teto) { avisos.push(`Alça do ${c.k}: as estruturas pedem ${n}, mas os vãos instalados só comportam ${c.teto}; entraram ${c.teto}, confira`); n = c.teto; }
                const chave = b.tipo === 'alca' ? chaveAlca(c) : b.tipo === 'conexao' ? chaveConexao(c) : chaveLaco(c, b.tipo === 'duplo');
                if (!chave) { if (n) avisos.push(`${c.k}: ${n} ${b.tipo === 'alca' ? 'alça(s)' : 'laço(s)'} sem campo para este cabo, preencha à mão`); return; }
                if (!n) return;
                por(chave, n);
                b.de.forEach((q, k) => { const [nome, nota] = k.split('|'); fonte(soma.get(chave).de, nome, q, nota); });
                if (cs.length > 1) soma.get(chave).extra = `${c.vaos} dos ${vaos} vãos`;
            });
        }
        if (semCabo.size) avisos.push(`Sem cabo instalando para ${[...semCabo].map(([n, q]) => `${q} ${n}`).join(', ')}: escreva o cabo na estrutura ou preencha à mão`);

        const juntar = (chave, n, mapa) => { if (n > 0) { por(chave, n); mapa.forEach((q, k) => { const [a, b] = k.split('|'); fonte(soma.get(chave).de, a, q, b); }); } };
        const prot = principal('PR'), grosso = !!prot && prot.k !== 'P50';
        juntar(chaveDaLinha('Cunha', grosso ? 'Aterramento temporário 120' : 'Aterramento temporário 50'), temp, fonteTemp);
        const terra = qtdDe(/^TERRA3$/);
        juntar(chaveDaLinha('Perfuração e compressão', 'H2 aterramento da cordoalha'), terra > 0 ? Math.min(h2, terra) : h2, fonteH2);
        juntar(chaveDaLinha('Perfuração e compressão', 'H3 cordoalha'), Math.ceil(cordoalha[3] / 2) + Math.ceil(cordoalha[4] / 2), fonteH3);

        /* rabichos: 1 por vão multiplex, instalando ou retensionando */
        rab.forEach(({ c, n, m }) => { const k = chaveRabicho(c); por(k, n, `vão${n > 1 ? 's' : ''} ${c.k}`, n); if (m) retens.set(k, (retens.get(k) || 0) + m); });

        /* trafos: elo, para-raio BT e terminais do 75 e 112,5 (os menores já saem da base) */
        const elos = new Map(), trafos = new Map(), dobra = vaosDe120(obra.vaos) > 1 ? 2 : 1;
        for (const it of itens) {
            const m = TRAFO.exec(it.nome);
            if (!m || !(it.qtd > 0)) continue;
            const kva = m[1] + m[2], q = it.qtd, tri = m[1] === '3';
            fonte(trafos, it.nome, q);
            if (ELO[kva]) { const x = elos.get(ELO[kva]) || { n: 0, de: new Map() }; x.n += q * (tri ? 3 : 1); fonte(x.de, it.nome, q); elos.set(ELO[kva], x); }
            else avisos.push(`${it.nome}: a planilha não diz o elo deste trafo, preencha à mão`);
            if (kva === '375' || kva === '3112') { por(chaveDe('Estrangulamento', 'TERM(P120)'), 3 * q * dobra, it.nome, q); por(chaveDe('Estrangulamento', 'TERM(CAA10)'), q * dobra, it.nome, q); }
        }
        elos.forEach((x, ef) => juntar(chaveDe('Elo', ef, 0), x.n, x.de));
        const daClasse = i => TRAFO.exec(i.nome), prBt = itens.reduce((s, i) => { const m = daClasse(i); return s + (m ? i.qtd * (m[1] === '3' ? 3 * (/^(75|112)$/.test(m[2]) ? dobra : 1) : 2) : 0); }, 0);
        juntar(chaveDe('Para-raios', 'PR220', 0), prBt, trafos);
        /* para-raio de MT: 1 por fase do trafo; o que o desenho pôs em outro ponto não conta para ele */
        const kPr = chaveDe('Para-raios', 'PR15', 0), pr15 = l => l.filter(i => i.nome === 'PR15').reduce((s, i) => s + i.qtd, 0), foraDoTrafo = (obra.linhas || []).filter(l => !l.some(daClasse)).reduce((s, l) => s + pr15(l), 0);
        juntar(kPr, itens.reduce((s, i) => { const m = daClasse(i); return s + (m ? i.qtd * Number(m[1]) : 0); }, 0), trafos);
        const todosPr15 = (obra.existentes || itens.map(i => ({ ativo: i.nome, qtd: i.qtd }))).filter(x => canonico(x.ativo) === 'PR15').reduce((s, x) => s + x.qtd, 0);
        fixo.set(kPr, Math.max(0, todosPr15 - foraDoTrafo));
        /* para-raio de BT na transição de rede nua para multiplex: 1 com S2/S3, 3 com S4/S5 */
        transicoes(obra.linhas).forEach(([n, nome]) => por(chaveDe('Para-raios', 'PR220T', 0), n, nome, 1));

        /* GLV: a chave já traz o dela na base; faltam os trafos e os para-raios de MT em ponto sem chave */
        for (const linha of obra.linhas || []) {
            if (linha.some(i => /^R?CFU/.test(i.nome))) continue;
            const c = principal(linha.some(i => { const e = estruturaDe(i.nome); return e && (e.f === 'PR' || e.tr); }) ? 'PR' : 'NU');
            const tr = linha.filter(i => /^R?TR[123]\d*A?$/.test(i.nome)), alvo = tr.length ? tr : linha.filter(i => /^R?PR15$/.test(i.nome) || i.nome === 'RPR');
            alvo.forEach(i => { if (c) { const k = chaveCunha(c, c, 2); if (k) por(k, tr.length ? i.qtd * Number(/TR([123])/.exec(i.nome)[1]) : i.qtd, i.nome, i.qtd, 'sem chave no ponto'); } });
        }

        if (obra.retensNaBase && (obra.vaos || []).some(v => /^\*?M$/.test(v.op))) avisos.push('A base deste projeto ainda gera a alça e o rabicho no retensionamento: importe a base v16 para eles saírem daqui');
        const r = fechar(soma, fixo, obra, avisos, descrever);
        r.faltaRetens = [...retens].reduce((s, [k, n]) => s + Math.min(n, Number(r.falta[k] || 0)), 0);          // alças e rabichos do retensionamento que ninguém lançou
        return r;
    }

    /** Linhas com multiplex (SI) e rede aberta (S2 a S5) no mesmo ponto → [[para-raios BT, nomes]]. */
    const transicoes = linhas => (linhas || []).map(l => {
        const si = l.find(i => /^SI/.test(i.nome)), s = l.find(i => /^S[45]\d?$/.test(i.nome)) || l.find(i => /^S[23]\d?$/.test(i.nome));
        return si && s ? [/^S[45]/.test(s.nome) ? 3 : 1, `${si.nome} com ${s.nome}`] : null;
    }).filter(Boolean);

    /* ───────────── Apoios (macro ValidarPostes) ───────────── */
    const RETENSIONAR = [[/^CA[24]$/, 'CA2', 10.76], [/^CA10$/, 'CA10', 6.76], [/^CAA[24]$/, 'CAA2', 7.36], [/^CAA10$/, 'CAA10', 6], [/^CAA[24]0$/, 'CAA40', 6], [/^CAA336$/, '[CAA336,4]', 6]];          // metros a cada 5 vãos
    /** obra = a mesma de `preencher`, com postes: [{nome, qtd}] e corrosao. → ver `fechar`; as chaves são as da grade do modal Apoios. */
    function preencherApoios(obra) {
        const { soma, descrever, por } = conta(), avisos = [], fixo = new Map(), itens = (obra.linhas || []).flat(), vaos = obra.vaos || [];
        const todos = obra.existentes || itens.map(i => ({ ativo: i.nome, qtd: i.qtd })), ha = (...nomes) => todos.filter(x => nomes.includes(canonico(x.ativo))).reduce((s, x) => s + x.qtd, 0);
        const cabosDe = re => vaos.filter(v => re.test(v.op)).flatMap(v => cabosDoTexto(v.texto).slice(0, 1).map(c => Object.assign({ comp: Number(v.comp) || 0 }, c)));
        const inst = cabosDe(/^\*?I$/), mant = cabosDe(/^\*?M$/);

        /* cava: 1 por poste instalado; as já lançadas, de qualquer tipo, descontam */
        (obra.postes || []).forEach(x => { const m = /(\d+)\/\d+/.exec(x.nome); if (m) por(chaveDe('Cava', Number(m[1]) > 14 ? 'CAVAN2' : 'CAVAN'), x.qtd, x.nome, x.qtd); });
        fixo.set(chaveDe('Cava', 'CAVAN'), ha('CAVA', 'CAVAM', 'CAVAN')); fixo.set(chaveDe('Cava', 'CAVAN2'), ha('CAVA2', 'CAVAM2', 'CAVAN2'));

        /* aterramento: 1 TERRA3 a cada 3 para-raios BT de transição, ou 1 na obra; TERRA1 a cada 300 m de CAA2 monofásico novo */
        const prt = Math.max(ha('PR220T'), transicoes(obra.linhas).reduce((s, x) => s + x[0], 0)), k3 = chaveDe('Aterramento', 'TERRA3');
        if (itens.length) { if (prt) por(k3, Math.ceil(prt / 3), 'para-raios BT de transição', prt); else { por(k3, 1, 'por obra', 1); fixo.set(k3, ha('TERRA3', 'TERRA1')); } }
        const tri = inst.concat(mant).some(c => (c.f === 'NU' || c.f === 'PR') && c.fases >= 3), metros = inst.filter(c => c.k === 'CAA2' && c.fases < 3).reduce((s, c) => s + c.comp, 0);
        if (!tri) por(chaveDe('Aterramento', 'TERRA1'), Math.floor(metros / 300), 'm de CAA2 monofásico', Math.round(metros));

        /* descida do trafo: P50 no lado de MT e multiplex no de BT */
        const muitos = vaosDe120(vaos) > 1, N = obra.corrosao ? 'NI' : '';
        (obra.linhas || []).forEach(l => {
            const tr = l.filter(i => TRAFO.test(i.nome)), pr = l.filter(i => i.nome === 'PR15').reduce((s, i) => s + i.qtd, 0), p50 = chaveDe('Descida do trafo (m)', 'P50');
            if (!tr.length) { if (pr) por(p50, 2 + pr, 'PR15', pr); return; }
            tr.forEach(i => {
                const m = TRAFO.exec(i.nome), kva = m[1] + m[2], t = m[1] === '3';
                por(p50, i.qtd * (t ? 6 : 2) + (i === tr[0] && pr ? pr : i.qtd * Number(m[1])), i.nome, i.qtd);
                const c = kva === '125' ? ['M235', 3] : /^3(30|45)$/.test(kva) ? ['M370' + N, 3] : /^3(75|112)$/.test(kva) ? ['M3120' + N, muitos ? 5 : 3] : null;
                if (c) por(chaveDe('Descida do trafo (m)', c[0]), c[1] * i.qtd, i.nome, i.qtd); else avisos.push(`${i.nome}: a planilha não diz o cabo de descida da BT, preencha à mão`);
            });
        });

        /* cabo para refazer amarrações do retensionamento: um pedaço a cada 5 vãos */
        let ca = false;
        RETENSIONAR.forEach(([re, ativo, m]) => { const n = mant.filter(c => re.test(c.k)).length; if (n) { if (/^CA\d/.test(ativo)) ca = true; por(chaveDe('Cabo para retensionar (m)', ativo), Math.ceil(n / 5) * m, `vão${n > 1 ? 's' : ''} retensionando`, n); } });
        if (!ca && prt) por(chaveDe('Cabo para retensionar (m)', 'CA2'), Math.ceil(prt / 9) * 10.76, 'para-raios BT de transição', prt);

        if (itens.length && (inst.length || mant.length)) por(chaveDe('Manobras', tri ? 'ATR3' : 'ATR1'), 1, tri ? 'rede trifásica' : 'rede monofásica', 1);
        return fechar(soma, fixo, obra, avisos, descrever);
    }

    const api = { ESTRUTURAS, estruturaDe, cabosDoTexto, repartir, canonico, preencher, preencherApoios };
    if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.ModaisObraPre = api;
})(typeof window !== 'undefined' ? window : globalThis);
