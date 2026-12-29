/*
 * modais_obra_pre.js (TASK-348) — "Pré-preencher pela obra" do modal Conexões: calcula alças, laços, cunhas, conexões, rabichos, estrangulamento, elo e
 * para-raio BT a partir das estruturas, dos cabos e dos trafos da obra. Segue a macro atualizarTudo (Ctrl+Shift+K) da planilha da Paraíba, sem repetir o
 * que a base já gera (GLV da chave, H1 do aterramento, suporte e terminais dos trafos de 15 a 45 kVA) e sem os erros dela (ver .ai/tasks/TASK-348).
 * Sem DOM; testado em Node (tests/test_modais_obra_pre_348.py).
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
        const re = /(?<![A-Z])(?:(\d+)\s*[X-]?\s*)?(?:(CAA|CAL|CA)\s*(336(?:[.,]4)?|1\/0|2\/0|4\/0|10|20|40|2|4)(?![\d/])|P\s*(50|120|185)(?!\d)(?:DP)?|M\s*([123])\s*X\s*(?:1\s*X\s*)?(\d+)(?:\s*\+\s*\d+)?\s*(NI)?)/g;
        for (const m of t.matchAll(re)) {
            const fases = m[1] ? Number(m[1]) : 1;
            if (m[2]) saida.push({ f: m[2] === 'CA' ? 'CA' : 'NU', k: m[2] + m[3].replace('/', '').replace(/[.,]4$/, ''), fases });
            else if (m[4]) saida.push({ f: 'PR', k: 'P' + m[4], fases });
            else saida.push({ f: 'MULT', k: `M${m[5] === '1' ? '2' : m[5]}X${m[6]}${m[7] || ''}`, fases: 1 });
        }
        return saida;
    }
    const cabo1 = v => cabosDoTexto(v)[0] || null;

    /* ───────────── onde cada coisa cai na grade ───────────── */
    const SEC = D.GRADES.conexoes.secoes;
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
    const chaveConexao = c => chaveDe('Conexões multiplex', `CONBT(${ni(c.k) ? 'M3X35NI' : c.k[1] === '2' ? (mm2(c.k) >= 35 ? 'M2X35' : 'M2X25') : mm2(c.k) >= 50 ? 'M3X70' : 'M3X35'})`);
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

    /**
     * obra = { linhas: [[{nome, qtd, params}]], vaos: [{texto, op}] }: `linhas` = o que se instala em cada linha de Demais Ativos (um ponto por linha).
     * → { valores: {chave: qtd}, de: {chave: origem}, avisos: [] }, com as chaves da grade do modal Conexões.
     */
    function preencher(obra) {
        const soma = new Map(), avisos = [], semCabo = new Map();
        const fonte = (mapa, nome, q, nota) => { const k = nome + '|' + (nota || ''); mapa.set(k, (mapa.get(k) || 0) + q); };
        const descrever = mapa => [...mapa].map(([k, q]) => { const [n, nota] = k.split('|'); return `${q} ${n}${nota ? ' ' + nota : ''}`; }).join(' + ');
        /** Soma (pode ser fração) num campo, com a origem; o arredondamento para cima é no fim. */
        function por(chave, n, nome, q, extra, nota) {
            if (!chave || !(n > 0)) return;
            const x = soma.get(chave) || { n: 0, de: new Map(), extra: '' };
            x.n += n; if (nome) fonte(x.de, nome, q, nota); if (extra) x.extra = extra;
            soma.set(chave, x);
        }

        /* cabos instalando, por família: vãos e teto de alças (2 por fase de cada vão) */
        const redes = new Map(), rab = new Map();
        (obra.vaos || []).forEach(v => {
            const inst = /^\*?I$/.test(v.op), mantem = /^\*?M$/.test(v.op);
            if (!inst && !mantem) return;
            cabosDoTexto(v.texto).forEach(c => {
                if (inst) { const x = redes.get(c.k) || Object.assign({ vaos: 0, teto: 0 }, c); x.vaos++; x.teto += 2 * c.fases; redes.set(c.k, x); }
                if (c.f === 'MULT') { const x = rab.get(c.k) || { c, n: 0 }; x.n++; rab.set(c.k, x); }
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
        const cunha = (a, b, col, n, nome, q, meia) => {
            const k = chaveCunha(a, b, col);
            if (k) por(k, n, nome, q, '', meia ? '(½ cada)' : ''); else avisos.push(`${nome}: não há linha de cunha para ${a.k} com ${b.k}, preencha à mão`);
        };

        let temp = 0, h2 = 0;
        const cordoalha = { 3: 0, 4: 0 }, fonteTemp = new Map(), fonteH2 = new Map(), fonteH3 = new Map();
        for (const it of itens) {
            const e = estruturaDe(it.nome), q = it.qtd, p = it.params || {};
            if (!e || !(q > 0)) continue;
            const liga = /IV$/.test(it.nome), sim = n => String(p[n] || '').toUpperCase() === 'S';
            const c1 = cabo1(p.CABO), c2 = cabo1(p.CABO2) || c1, fam = e.tr ? null : e.f;
            if (/^CE(3|4|J4|23)/.test(it.nome) && !sim('CON')) { cordoalha[/4/.test(it.nome) ? 4 : 3] += q; fonte(fonteH3, it.nome, q, '(½ cada)'); }
            if (e.tr || /^CE3CFU/.test(it.nome)) {
                if (!sim('TEMP')) { temp += q; fonte(fonteTemp, it.nome, q); }
                if (!sim('CON')) { h2 += q; fonte(fonteH2, it.nome, q); }
            }
            if (e.tr) {
                const lados = [c1, cabo1(p.CABO2)].filter(Boolean), nu = lados.find(c => c.f !== 'PR') || null, pr = lados.find(c => c.f === 'PR') || null;
                if (!sim('ALCA')) [[nu, 'NU'], [pr, 'PR']].forEach(([c, f]) => { if (c) por(chaveAlca(c), e.a * q, it.nome, q); else bolo('alca', f, liga, e.a * q, it.nome, q); });
                if (!sim('CON')) { const a = nu || principal('NU', liga), b = pr || principal('PR'); if (a && b) cunha(a, b, 1, q, it.nome, q); else if (b) cunha(b, b, 1, q, it.nome, q); else faltaCabo(it.nome, q); }
                continue;
            }
            if (e.a && !sim('ALCA')) {
                const n = e.a * (e.h1 && String(p.NEUTRO || 'S').toUpperCase() === 'N' ? 0.5 : 1) * q;
                if (!c1) bolo('alca', fam, liga, n, it.nome, q);
                else if (e.a2) { por(chaveAlca(c1), n / 2, it.nome, q); por(chaveAlca(c2), n / 2, it.nome, c1.k === c2.k ? 0 : q); }
                else por(chaveAlca(c1), n, it.nome, q);
            }
            if (e.l && !sim('LACO')) {
                const n = Math.min(Math.floor(e.l * q), e.p * q);
                if (c1) por(chaveLaco(c1, e.ld), n, it.nome, q); else bolo(e.ld ? 'duplo' : 'laco', fam, liga, n, it.nome, q);
            }
            if (e.rol && !sim('LACO') && String(p.NEUTRO || 'S').toUpperCase() !== 'N') por(chaveDe('Laço de roldana', 'LACO(CA2,ROLDANA)'), q, it.nome, q);
            if (sim('CON')) continue;
            if (e.cx) { if (c1) por(chaveConexao(c1), e.cx * q, it.nome, q, '', e.cx < 1 ? '(½ cada)' : ''); else bolo('conexao', fam, liga, e.cx * q, it.nome, q, e.cx < 1 ? '(½ cada)' : ''); }
            if (e.ct || e.cm) { const a = c1 || principal(fam, liga), b = c1 ? c2 : a; if (a) cunha(a, b, e.ct ? 1 : 0, (e.ct || e.cm) * q, it.nome, q, (e.ct || e.cm) < 1); else faltaCabo(it.nome, q); }
            if (e.h1 && String(p.NEUTRO || 'S').toUpperCase() !== 'N') por(chaveDaLinha('Perfuração e compressão', 'H1 neutro'), e.h1 * q, it.nome, q, '', e.h1 < 1 ? '(½ cada)' : '');
        }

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

        /* rabichos: 1 por vão multiplex, se o desenho não trouxe os dele */
        const temBi = qtdDe(/^RB(25)?$/) > 0, temTri = qtdDe(/^RT(70|NI)?$/) > 0;
        rab.forEach(({ c, n }) => { if (c.k[1] === '2' ? !temBi : !temTri) por(chaveRabicho(c), n, `vão${n > 1 ? 's' : ''} ${c.k}`, n); });

        /* trafos: elo, para-raio BT e terminais do 75 e 112,5 (os menores já saem da base) */
        const elos = new Map(), trafos = new Map(), dobra = [...redes.values()].filter(c => /^M3X120/.test(c.k)).reduce((s, c) => s + c.vaos, 0) > 1 ? 2 : 1;
        for (const it of itens) {
            const m = TRAFO.exec(it.nome);
            if (!m || !(it.qtd > 0)) continue;
            const kva = m[1] + m[2], q = it.qtd, tri = m[1] === '3';
            fonte(trafos, it.nome, q);
            if (ELO[kva]) { const x = elos.get(ELO[kva]) || { n: 0, de: new Map() }; x.n += q * (tri ? 3 : 1); fonte(x.de, it.nome, q); elos.set(ELO[kva], x); }
            else avisos.push(`${it.nome}: a planilha não diz o elo deste trafo, preencha à mão`);
            if (kva === '375' || kva === '3112') { por(chaveDe('Estrangulamento', 'TERM(P120)'), 3 * q * dobra, it.nome, q); por(chaveDe('Estrangulamento', 'TERM(CAA10)'), q * dobra, it.nome, q); }
        }
        elos.forEach((x, ef) => juntar(chaveDe('Elo', ef, 0), x.n - qtdDe(new RegExp(`^${ef}$`)), x.de));
        const prBt = itens.reduce((s, i) => { const m = TRAFO.exec(i.nome); return s + (m ? i.qtd * (m[1] === '3' ? 3 : 2) : 0); }, 0);
        juntar(chaveDe('Para-raios', 'PR220', 0), prBt - qtdDe(/^PR220T?$/), trafos);

        /* GLV: a chave já traz o dela na base; faltam os trafos e os para-raios de MT em ponto sem chave */
        for (const linha of obra.linhas || []) {
            if (linha.some(i => /^R?CFU/.test(i.nome))) continue;
            const c = principal(linha.some(i => { const e = estruturaDe(i.nome); return e && (e.f === 'PR' || e.tr); }) ? 'PR' : 'NU');
            const tr = linha.filter(i => /^R?TR[123]\d*A?$/.test(i.nome)), alvo = tr.length ? tr : linha.filter(i => /^R?PR15$/.test(i.nome) || i.nome === 'RPR');
            alvo.forEach(i => { if (c) { const k = chaveCunha(c, c, 2); if (k) por(k, tr.length ? i.qtd * Number(/TR([123])/.exec(i.nome)[1]) : i.qtd, i.nome, i.qtd, 'sem chave no ponto'); } });
        }

        const valores = {}, de = {};
        soma.forEach((x, k) => { const n = Math.ceil(Math.round(x.n * 1000) / 1000); if (!n) return; valores[k] = String(n); de[k] = descrever(new Map([...x.de].filter(([, q]) => q > 0))) + (x.extra ? `, ${x.extra}` : ''); });
        return { valores, de, avisos: [...new Set(avisos)] };
    }

    const api = { ESTRUTURAS, estruturaDe, cabosDoTexto, repartir, preencher };
    if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.ModaisObraPre = api;
})(typeof window !== 'undefined' ? window : globalThis);
