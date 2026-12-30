/*
 * modais_obra_dados.js (TASK-346) — conteúdo e contas dos modais Conexões, Ramais, Apoios e Linha viva para as bases que têm os ativos de peça da
 * Paraíba (CONC, CONP_*, CONH_*, RAMAL...). Segue as abas CONECTOR, RAMAIS, PROJETOADICIONAIS e LINHA VIVA da planilha de orçamento.
 * Sem DOM; testado em Node (tests/test_modais_obra_346.py). A leitura dos ramais tem a MESMA lógica de services/autonomo/ramais.py (paridade testada).
 * A tela fica em modais_obra.js.
 */
(function (raiz) {
    'use strict';

    /* ───────────── grades de quantidades ─────────────
     * Linha = [nome, texto do ativo na tela, [o que cada coluna gera]]; '' = a coluna não vale para a linha.
     * O que a coluna gera: "ATIVO", "ATIVO*3" (vezes a quantidade), "-ATIVO" (removendo); "+" junta mais de um. */
    const cabo = c => c.replace('/', '');
    const cunha = (a, b) => { const p = `CONC(${cabo(a)},${cabo(b)})`; return [`${a} – ${b}`, p, [p, p + '*3', `CONE(${cabo(a)})`]]; };
    const cunhaCobre = t => [t.replace('_', ' / '), `CONCU(${t})`, [`CONCU(${t})`, `CONCU(${t})*3`]];
    const um = (nome, ativo) => [nome, ativo, [ativo]];
    const instRet = (nome, ativo) => [nome, ativo, [ativo, '-' + ativo]];
    const deriv = (ativo, nome) => [nome, ativo, [ativo + '*2', ativo + '*3', ativo]];
    const soUm = (ativo, nome) => [nome, ativo, ['', '', ativo]];
    const lv = (nome, cod) => um(nome, 'LV_' + cod);
    const par = (nome, a, b) => [nome, `${a} · ${b}`, [a, b]];
    const laco = c => { const a = `LACO(${cabo(c)}`; return [c, a + ')', [a + ')', a + ',DUPLO)']]; };
    const QTD = ['Qtd.'];
    const ABA_ALCAS = 'Alças';
    const ABA_CONECTORES = 'Perf., compressão, rabichos e multiplex';

    const GRADES = {
        conexoes: { titulo: 'Conexões', sub: 'Informe as quantidades. O programa multiplica e gera os ativos na tabela Outros.', secoes: [
            { nome: 'Cunha', rotulo: 'Cabos', cols: ['Mono ×1', 'Tri ×3', 'GLV ×1'], nota: 'GLV gera o estribo com o grampo de linha viva no primeiro cabo da linha.', linhas: [
                cunha('CAA4', 'CAA4'), cunha('CAA4', 'CAA2'), cunha('CAA2', 'CAA2'), cunha('CAA1/0', 'CAA2'), cunha('CAA1/0', 'CAA1/0'), cunha('CAA4/0', 'CAA4'), cunha('CAA4/0', 'CAA2'),
                cunha('CAA4/0', 'CAA1/0'), cunha('CAA4/0', 'CAA4/0'), cunha('CAA336', 'CAA4'), cunha('CAA336', 'CAA2'), cunha('CAA336', 'CAA1/0'), cunha('CAA336', 'CAA4/0'), cunha('CAA336', 'CAA336'),
                cunha('CAA2', 'P50'), cunha('P50', 'P50'), cunha('P50', 'CAA2'), cunha('P120', 'P50'), cunha('P120', 'CAA2'), cunha('P120', 'P120'), cunha('P185', 'P50'), cunha('P185', 'CAA2'),
                cunha('P185', 'P120'), cunha('P185', 'P185'), ['Aterramento temporário 50', 'TEMP50', ['TEMP50', 'TEMP50', '']], ['Aterramento temporário 120', 'TEMP120', ['TEMP120', 'TEMP120', '']]] },
            { nome: 'Cunha cobre', rotulo: 'Cabos (mm²)', cols: ['Mono ×1', 'Tri ×3'], linhas: ['25-35_16-25', '35-50_16-25', '50-120_16-50', '50_35', '70-95_16-25', '70-120_25-50', '70-120_35-70',
                '95-120_50-70', '95-120_70-95', '120_95', '120_120', '150_25', '150_35', '150_50', '150_70', '150_95', '150_120', '150_150', '185_25', '185_35', '185_50', '185_70', '185_95', '185_120',
                '185_150', '185_185'].map(cunhaCobre) },
            { nome: 'Alça para cabo nu', aba: ABA_ALCAS, rotulo: 'Cabo (CAA, CA ou CAL)', cols: QTD, linhas: [um('4 AWG', 'ALCA(CAA4)'), um('2 AWG', 'ALCA(CAA2)'), um('1/0', 'ALCA(CAA10)'), um('2/0', 'ALCA(CAA20)'),
                um('4/0', 'ALCA(CAA40)'), um('336,4', 'ALCA(CAA336)')] },
            { nome: 'Alça para multiplex', aba: ABA_ALCAS, alta: true, rotulo: 'Cabo', cols: QTD, linhas: [um('10', 'ALCA(M3X10)'), um('16', 'ALCA(M3X16)'), um('25', 'ALCA(M3X25)'), um('35', 'ALCA(M3X35)'),
                um('70 e 120', 'ALCA(M3X70)'), um('16 NI', 'ALCA(M3X16NI)'), um('25 NI', 'ALCA(M3X25NI)'), um('35 NI', 'ALCA(M3X35NI)'), um('70 e 120 NI', 'ALCA(M3X70NI)')] },
            { nome: 'Laço de roldana', aba: ABA_ALCAS, rotulo: 'Cabo CA', cols: QTD, linhas: [um('4 AWG', 'LACO(CA4,ROLDANA)'), um('2 AWG', 'LACO(CA2,ROLDANA)'), um('1/0', 'LACO(CA10,ROLDANA)')] },
            { nome: 'Laço', aba: ABA_ALCAS, rotulo: 'Cabo', cols: ['Topo', 'Duplo'], linhas: ['CAA4', 'CAA2', 'CAA1/0', 'CAA4/0', 'CAA336', 'CAL2', 'CAL1/0', 'CAL4/0', 'CAL336'].map(laco) },
            { nome: 'Alça para cobre', aba: ABA_ALCAS, rotulo: 'Cabo (mm²)', cols: QTD, linhas: [um('25', 'ALCA(CU4)'), um('35', 'ALCA(CU2)'), um('50', 'ALCA(CU10)'), um('70', 'ALCA(CU70)'), um('95', 'ALCA(CU95)'),
                um('120', 'ALCA(CU40)'), um('150', 'ALCA(CU150)'), um('185', 'ALCA(CU185)')] },
            { nome: 'Grampo de ancoragem e cordoalha', aba: ABA_ALCAS, rotulo: 'Cabo', cols: QTD, linhas: [um('Protegido 50', 'ALCA(P50)'), um('Protegido 120', 'ALCA(P120)'), um('Protegido 185', 'ALCA(P185)'),
                um('Cordoalha 9,5 mm', 'ALCA(CAZ9.5)'), um('Cabo de aço 3x2,25', 'ALCA(CAZ3X225)')] },
            { nome: 'Estrangulamento', rotulo: 'Terminal', cols: QTD, linhas: [um('35 mm² – 2 AWG', 'TERM(CAA2)'), um('70 mm² – 1/0', 'TERM(CAA10)'), um('120 mm² – 4/0 CA', 'TERM(P120)'),
                um('4/0 CAA', 'TERM(CAA40)'), um('185 mm² – 336,4', 'TERM(CAA336)'), um('Suporte de trafo', 'SUPTRAFO')] },
            { nome: 'Elo', rotulo: 'Elo fusível', cols: ['Instalar', 'Retirar'], nota: 'O trafo não gera o elo: informe aqui o do trafo (0,5H a 12K) e o de partida (8K a 40K e lâmina).', linhas: [
                instRet('0,5H', 'EF05H'), instRet('1H', 'EF1H'), instRet('2H', 'EF2H'), instRet('3H', 'EF3H'), instRet('5H', 'EF5H'), instRet('6K', 'EF6K'), instRet('10K', 'EF10K'), instRet('12K', 'EF12K'),
                instRet('8K partida', 'EF8K'), instRet('15K partida', 'EF15K'), instRet('25K partida', 'EF25K'), instRet('30K partida', 'EF30K'), instRet('40K partida', 'EF40K'), instRet('Lâmina', 'CL')] },
            { nome: 'Para-raios', rotulo: 'Para-raio', cols: ['Instalar', 'Retirar', 'Reinstalar'], nota: 'Reinstalar lança a retirada e a instalação.', linhas: [
                ['Média tensão 15 kV', 'PR15 · RPR', ['PR15', '-PR15', 'RPR+-RPR']], ['Baixa tensão 220 V', 'PR220 · RPR220', ['PR220', '-PR220', 'RPR220+-RPR220']],
                ['Baixa tensão 220 V em transição', 'PR220T', ['PR220T', '', '']]] },
            { nome: 'Perfuração e compressão', aba: ABA_CONECTORES, alta: true, rotulo: 'Conector', cols: ['Mono ×2', 'Tri ×3', 'Rabicho ×1'], linhas: [
                deriv('CONP_P0', 'P0 · 10-35 / 1,5'), deriv('CONP_P1', 'P1 · 35-95 / 1,5-6'), deriv('CONP_P2', 'P2 · 16-120 / 4-35'), deriv('CONP_P4', 'P4 · 35-120 / 10-35'), deriv('CONP_P5', 'P5 · 35-120 / 35-120'),
                deriv('CONH_H7', 'H7 · 120-240 / 16-70'), deriv('CONH_H1', 'H1 · 16-35 / 16-35'), deriv('CONH_H2', 'H2 · 25-70 / 16-35'), deriv('CONH_H3', 'H3 · 50-70 / 50-70'), deriv('CONH_H4', 'H4 · 95-120 / 50-70'),
                deriv('CONH_H5', 'H5 · 95-120 / 95-120'), soUm('CONH_H1', 'H1 aterramento'), soUm('CONH_H1', 'H1 neutro'), soUm('CONH_H3', 'H3 cordoalha'), soUm('CONH_H2', 'H2 aterramento da cordoalha')] },
            { nome: 'Rabichos', aba: ABA_CONECTORES, rotulo: 'Rabicho', cols: QTD, linhas: [um('2x35-25', 'RB25'), um('2x35', 'RB'), um('3x35', 'RT'), um('3x70', 'RT70'), um('3x35 NI', 'RTNI')] },
            { nome: 'Conexões multiplex', aba: ABA_CONECTORES, rotulo: 'Conexão', cols: QTD, linhas: [um('2x35-25', 'CONBT(M2X25)'), um('2x35-35', 'CONBT(M2X35)'), um('3x35-35', 'CONBT(M3X35)'),
                um('3x70-35', 'CONBT(M3X70-35)'), um('3x70-70', 'CONBT(M3X70)'), um('3x35-35 NI', 'CONBT(M3X35NI)')] }] },
        apoios: { titulo: 'Apoios', sub: 'Serviços que não saem do desenho nem da estrutura e precisam ser pedidos por fora.', secoes: [
            { nome: 'Aterramento', rotulo: 'Aterramento', cols: QTD, linhas: [um('3 hastes', 'TERRA3'), um('1 haste', 'TERRA1')] },
            { nome: 'Cava', rotulo: 'Cava', cols: ['Até 2 m', 'Mais de 2 m'], linhas: [par('Solo normal', 'CAVAN', 'CAVAN2'), par('Mecanizada', 'CAVAM', 'CAVAM2'), par('Rocha, com compressor', 'CAVA', 'CAVA2')] },
            { nome: 'Descida do trafo (m)', rotulo: 'Cabo', cols: QTD, linhas: [um('Protegido 50, lado MT', 'P50'), um('2x35', 'M235'), um('3x70', 'M370'), um('3x120', 'M3120'), um('3x70 NI', 'M370NI'), um('3x120 NI', 'M3120NI')] },
            { nome: 'Cabo para retensionar (m)', rotulo: 'Cabo', cols: QTD, linhas: [um('CA 2', 'CA2'), um('CA 1/0', 'CA10'), um('CAA 2', 'CAA2'), um('CAA 1/0', 'CAA10'), um('CAA 4/0', 'CAA40'), um('CAA 336,4', '[CAA336,4]')] },
            { nome: 'Calçada e base', rotulo: 'Serviço', cols: QTD, linhas: [um('Recuperar calçada comum', 'RECAL'), um('Recuperar calçada especial', 'RECALE'), um('Concretar base', 'BASE'), um('Manilhar', 'MANILHAR')] },
            { nome: 'Poste e trafo', rotulo: 'Serviço', cols: QTD, linhas: [um('Aprumo de poste', 'APRUMO'), um('Aprumo de poste de fibra', 'APRUMOF'), um('Bandolagem de poste (m)', 'BANDOL'),
                um('Bandolagem de trafo mono (m)', 'BTR1'), um('Bandolagem de trafo tri (m)', 'BTR3')] },
            { nome: 'Manobras', rotulo: 'Abertura / fechamento', cols: QTD, linhas: [um('Chave fusível, por fase', 'ACFU'), um('Chave faca, por fase', 'ACFA'), um('Trafo monofásico', 'ATR1'), um('Trafo bifásico', 'ATR2'),
                um('Trafo trifásico', 'ATR3')] },
            { nome: 'Poda', rotulo: 'Poda', cols: ['Isolada', 'Agrupada'], linhas: [par('Urbana P', 'PODAUP', 'PODAUPA'), par('Urbana M', 'PODAUM', 'PODAUMA'), par('Urbana G', 'PODAUG', 'PODAUGA'),
                par('Rural P', 'PODARP', 'PODARPA'), par('Rural M', 'PODARM', 'PODARMA'), par('Rural G', 'PODARG', 'PODARGA')] },
            { nome: 'Fly', rotulo: 'Fly', cols: QTD, linhas: [um('MT ou BT nua', 'FLY'), um('MT protegida', 'FLYP'), um('BT aberta', 'FLYA'), um('Refazer', 'RFLY'), um('Refazer protegido', 'RFLYP'), um('Refazer BT aberta', 'RFLYA')] },
            { nome: 'Faixa', rotulo: 'Faixa', cols: ['Leve', 'Pesada'], linhas: [par('Abrir, manual', 'AFL', 'AFP'), par('Abrir, mecanizada', 'AFML', 'AFMP'), par('Limpar, manual', 'LFL', 'LFP'), par('Limpar, mecanizada', 'LFML', 'LFMP')] }] },
        'linha-viva': { titulo: 'Linha viva', sub: 'Só o que precisa ser pedido por fora. Poste, estrutura, cabo, chave e retensionamento já trocam para LV sozinhos.', secoes: [
            { nome: 'Cobertura e jumper', rotulo: 'Serviço', cols: QTD, linhas: [lv('Cobertura protetora, por fase', 68049), lv('Jumper, por fase', 62086), lv('Abrir jumper rede nua, por fase', 62098),
                lv('Fechar jumper rede nua, por fase', 62109), lv('Abrir jumper compacta, por fase', 62096), lv('Fechar jumper compacta, por fase', 62105)] },
            { nome: 'Bypass e gerador', rotulo: 'Serviço', cols: QTD, linhas: [lv('Conectar bypass', 62154), lv('Desconectar bypass', 62155), lv('Chave bypass manual, por fase', 64047), lv('Conectar big jumper', 60008),
                lv('Desconectar big jumper', 60025), lv('Conexão/desconexão gerador MT', 68014)] },
            { nome: 'Emendas e amarração', rotulo: 'Serviço', cols: QTD, linhas: [lv('Emenda automática rede nua', 62076), lv('Emenda compressão rede nua', 62100), lv('Emenda compressão protegida', 62101),
                lv('Amarração no isolador', 64085), lv('Espaçador horizontal', 62171)] },
            { nome: 'Estai e estrutura', rotulo: 'Serviço', cols: QTD, linhas: [lv('Estai cruzeta a cruzeta', 62284), lv('Estai cruzeta a poste', 62296), lv('Estai poste a poste', 62310), lv('Manutenção de estai', 62027),
                lv('Nivelamento de cruzeta', 64241), lv('Suporte tipo L / T', 64101)] },
            { nome: 'Equipamentos', rotulo: 'Serviço', cols: QTD, linhas: [lv('Regulagem de chave fusível/faca', 64044), lv('Lubrificação de chave', 62063), lv('Célula capacitiva', 62029), lv('Banco de capacitor', 66006),
                lv('Sinalizador de falta', 60600)] },
            { nome: 'Outros serviços', rotulo: 'Serviço', cols: QTD, linhas: [lv('Verificar sequência de fases', 62210), lv('Conjunto de elevação/suspensão', 60310)] }] }
    };

    const abaDe = s => s.aba || s.nome;
    /** Abas do modal, na ordem; Apoios e Linha viva mostram todas as seções juntas (sem abas). */
    const abasDe = id => (id === 'conexoes' ? [...new Set(GRADES[id].secoes.map(abaDe))] : []);
    const nomeBase = ativo => String(ativo).replace(/\(.*$/, '');
    /** "RPR+-RPR" → [{ativo, op, vezes}]. */
    const geraDe = txt => (txt ? txt.split('+').map(p => { const [a, v] = p.replace(/^-/, '').split('*'); return { ativo: a, op: p[0] === '-' ? 'R' : 'I', vezes: Number(v) || 1 }; }) : []);
    const numero = v => { const n = Number(String(v == null ? '' : v).replace(',', '.')); return isFinite(n) && n > 0 ? n : 0; };
    const arred = n => Math.round(n * 100) / 100;

    /** Quantidades digitadas ({"Seção/linha/coluna": valor}) → [{operacao, ativo, qtd}], somando o mesmo ativo; com `aba`, só o que foi digitado nela. */
    function somarGrade(id, valores, aba) {
        const saida = [];
        GRADES[id].secoes.filter(s => !aba || abaDe(s) === aba).forEach(s => s.linhas.forEach((l, i) => l[2].forEach((g, j) => {
            const n = numero((valores || {})[`${s.nome}/${i}/${j}`]);
            if (!n) return;
            geraDe(g).forEach(x => {
                const ja = saida.find(k => k.operacao === x.op && k.ativo === x.ativo);
                if (ja) ja.qtd = arred(ja.qtd + n * x.vezes); else saida.push({ operacao: x.op, ativo: x.ativo, qtd: arred(n * x.vezes) });
            });
        })));
        return saida;
    }

    /* ───────────── ramais (aba RAMAIS) ───────────── */
    const REDES = [['M35', 'Multiplex 35'], ['CA4', 'Nu 4'], ['CA10', 'Nu 1/0'], ['35NI', 'Multiplex 35 NI']];
    const TIPOS = [['MONO,AC', 'Mono concêntrico (M AC)'], ['MONO,AM', 'Mono multiplex (M AM)'], ['MONO,AA', 'Mono aberto (M AA)'], ['MONO,AS', 'Mono subterrâneo (M SA)'], ['TRI,AM', 'Tri multiplex (T AM)'],
        ['TRI,AA', 'Tri aberto (T AA)'], ['TRI,AS', 'Tri subterrâneo (T SA)']];
    const SERVICOS = [['', 'Não gera'], ['TROCAR', 'Trocar'], ['REINST', 'Reinstalar'], ['IP', 'IP na rede'], ['RECAL', 'Calçada'], ['BASE', 'Concretar base']];
    const RE_RAMAL = /RS\s*([MT])\s*(AC|AM|AA|SA|AS)/g;

    /** Lê a anotação do desenho: "TROCAR 3 RS M AC CP-REDE [65m]" → {q, s, tipo, m, cp, varios}. `m` = comprimento TOTAL da linha, entre colchetes, como na planilha. */
    function lerRamal(texto) {
        const u = String(texto == null ? '' : texto).toUpperCase(), achados = [...u.matchAll(RE_RAMAL)], r = achados[0];
        const c = /\[\s*([0-9]+(?:[.,][0-9]+)?)\s*M/.exec(u), cp = /CP[\s-]?REDE/.test(u);
        if (r) {
            const n = /([0-9]+)\s*X?\s*RS/.exec(u);
            return { q: n ? Number(n[1]) : 1, s: /TROCAR/.test(u) ? 'TROCAR' : /REINST/.test(u) ? 'REINST' : '', tipo: (r[1] === 'M' ? 'MONO,' : 'TRI,') + (r[2] === 'SA' ? 'AS' : r[2]), m: c ? c[1].replace(',', '.') : '', cp, varios: achados.length > 1 };
        }
        const s = /(^|[^A-Z0-9])IP([^A-Z0-9]|$)/.test(u) ? 'IP' : /CAL[CÇ]ADA/.test(u) ? 'RECAL' : /CONC.*BASE/.test(u) ? 'BASE' : '';
        const x = /([0-9]+)\s*X|X\s*([0-9]+)/.exec(u.replace(/\[.*?\]/g, ''));
        return { q: s && x ? Number(x[1] || x[2]) : 1, s, tipo: 'MONO,AC', m: '', cp: false, varios: false };
    }

    /** O que vale numa linha da tabela: o que o texto diz, trocado pelo que a pessoa ajustou à mão (`_aj`). `corrosao` = a área de corrosão da obra. */
    function ramalEfetivo(linha, corrosao) {
        const t = linha._textoEditado != null ? linha._textoEditado : (linha._textoOriginal || linha.texto || '');
        return Object.assign({ texto: t, rede: 'M35', ni: !!corrosao }, lerRamal(t), linha._aj || {});
    }

    /** Linhas efetivas → {I: {ativo: qtd}, R: {ativo: qtd}, avisos}. Sem comprimento, 20 m instalando e 15 m retirando por ramal. */
    function calcularRamais(linhas) {
        const I = {}, R = {}, avisos = [];
        const mais = (d, k, n) => { if (n > 0) d[k] = arred((d[k] || 0) + n); };
        let total = 0, mono = 0;
        (linhas || []).forEach(x => {
            const q = numero(x.q), nome = x.texto || 'linha digitada';
            if (!x.s || !q) return;
            if (x.varios) avisos.push(`${nome}: tem mais de um ramal na linha, só o primeiro entra`);
            if (x.s === 'RECAL' || x.s === 'BASE') { mais(I, x.s, q); return; }
            if (x.s === 'IP') { if (x.rede === 'CA10') avisos.push(`${nome}: IP na rede nua 1/0 não existe na base, não entra`); else mais(I, `IPRI(${x.rede})`, q); return; }
            const [fase, tipo] = String(x.tipo).split(','), tri = fase === 'TRI', troca = x.s === 'TROCAR';
            if ((troca && tipo === 'AS') || (!troca && (tipo === 'AA' || (tipo === 'AM' && x.rede === '35NI')))) { avisos.push(`${nome}: esta combinação de ramal não existe na base, não entra`); return; }
            if (x.cp) mais(I, 'CPREDE', q);
            const m = numero(x.m), inst = m || (troca ? q * 20 : 0), ret = m || (troca ? q * 15 : 0), mdo = tipo === 'AA' ? 'AM' : tipo;
            mais(I, `RAMAL(${[x.s, fase, tipo, x.rede, x.ni ? 'S' : 'N'].join(',')})`, q);
            if (troca) {
                mais(I, tipo === 'AC' ? 'MAC' : x.ni ? (tri ? 'M316NI' : 'MAC') : tri ? 'TAM' : 'MAM', inst);
                if (tipo === 'AA') mais(R, 'MAA', q * (tri ? 2 : 1)); else mais(R, tipo === 'AC' ? 'MAC' : tri ? 'TAM' : 'MAM', ret);
            }
            mais(I, mdo, inst);
            if (tipo !== 'AA') mais(R, mdo, ret);
            total += q; if (!tri) mono += q;
        });
        mais(I, 'FITA_RAMAL', total);
        mais(I, 'ABRAC_FASE', mono);
        return { I, R, avisos };
    }

    /** Texto colado (uma coluna, ou TIPO/TEXTO/PÁGINA do Excel) → textos das linhas. */
    function textosColados(texto) {
        return String(texto || '').split(/\r?\n/).map(l => { const c = l.split('\t'); return (c.length >= 2 && /^(RAMAIS|IP|APOIO)$/i.test(c[0].trim()) ? c[1] : c[0]).trim(); }).filter(Boolean);
    }

    /* ───────────── ligação nova ───────────── */
    const CABOS_LIGACAO = [['', 'Pela carga', 'TRI'], ['MAC', 'Concêntrico 10', 'MONO'], ['MAM', 'Multiplex 1x10', 'MONO'], ['M3X10', 'Multiplex 3x10', 'TRI'], ['M3X16', 'Multiplex 3x16', 'TRI'], ['M3X25', 'Multiplex 3x25', 'TRI'],
        ['M3X35', 'Multiplex 3x35', 'TRI'], ['M3X70', 'Multiplex 3x70', 'TRI'], ['M3X120', 'Multiplex 3x120', 'TRI']];
    const FAIXAS_KVA = [[24, 'M3X10'], [30, 'M3X16'], [42.39, 'M3X25'], [60.54, 'M3X35'], [75, 'M3X70'], [Infinity, 'M3X120']];
    /* Nome do cabo da ligação na base; o que não está aqui tem o mesmo nome. */
    const CABO_DA_LIGACAO = { M3X10: 'TAM', M3X16: '[M3x1x16+16]', M3X16NI: 'M316NI', M3X25: '[M3x1x25+25]', M3X25NI: '[M3x1x25+25NI]', M3X35: '[M3x1x35+35]', M3X35NI: '[M3x1x35+35NI]', M3X70: 'M370', M3X70NI: 'M370NI',
        M3X120: 'M3120', M3X120NI: 'M3120NI' };
    /** Bitola da trifásica pela carga, como a planilha; em área de corrosão o cabo é isolado (3x10 vira 3x16 NI) e a monofásica é concêntrica. */
    function caboLigacao(l) {
        if (l.f === 'MONO') return l.ni ? 'MAC' : l.cabo || 'MAC';
        const c = l.cabo || FAIXAS_KVA.find(([ate]) => numero(l.kva) <= ate)[1];
        return l.ni ? (c === 'M3X10' ? 'M3X16NI' : c + 'NI') : c;
    }
    /** TASK-349: o custo sai no padrão da planilha: ligação + metros de cabo + metros de mão de obra do ramal ("1-MLIG 25-MAC 25-AC", "1-TLIG 20-TAM 20-AM"). */
    function itensLigacao(l) {
        const q = numero(l.q), m = arred(q * numero(l.m)), c = caboLigacao(l), tri = l.f !== 'MONO';
        const lig = tri ? (c === 'M3X10' ? 'TLIG' : `TLIG(${c})`) : c === 'MAC' ? 'MLIG' : `MLIG(${c})`;
        return [[lig, q], [CABO_DA_LIGACAO[c] || c, m], [/^M3X120/.test(c) ? 'AM2' : c === 'MAC' ? 'AC' : 'AM', m]].filter(x => x[1] > 0).map(([ativo, qtd]) => ({ ativo, qtd }));
    }
    const textoLigacao = l => itensLigacao(l).map(x => `${x.qtd}-${x.ativo}`).join(' ');
    function calcularLigacoes(lista) {
        const I = {}, avisos = [];
        (lista || []).forEach(l => {
            if (numero(l.q) && !numero(l.m)) avisos.push('Ligação sem metros: entra sem o cabo e sem a mão de obra do ramal');
            itensLigacao(l).forEach(x => { if (numero(l.q)) I[x.ativo] = arred((I[x.ativo] || 0) + x.qtd); });
        });
        return { I, R: {}, avisos: [...new Set(avisos)] };
    }

    /** {I, R} → itens para a tabela Outros (primeiro o que instala, depois o que retira). */
    const itensDe = r => [...Object.keys(r.I).map(a => ({ operacao: 'I', ativo: a, qtd: r.I[a] })), ...Object.keys(r.R).map(a => ({ operacao: 'R', ativo: a, qtd: r.R[a] }))];

    /** Itens → no máximo duas linhas da tabela Outros, uma I e uma R, com os ativos separados por espaço: "6-CONC(CAA4,CAA2) 1-CONE(CAA4)". */
    const linhasDe = itens => ['I', 'R'].map(op => ({ operacao: op, ativo: itens.filter(x => x.operacao === op).map(x => `${x.qtd}-${x.ativo}`).join(' ') })).filter(l => l.ativo);
    /** O que uma grade lança: um grupo por aba preenchida (ou um só, no modal sem abas), cada um com a sua origem. */
    function gruposDaGrade(id, valores) {
        const titulo = GRADES[id].titulo.toUpperCase(), abas = abasDe(id);
        return (abas.length ? abas : ['']).map(a => ({ origem: a ? `${titulo}: ${a.toUpperCase()}` : titulo, itens: somarGrade(id, valores, a) })).filter(g => g.itens.length);
    }

    /** Estes modais são só dos projetos daqui (TASK-348), e a base precisa ter os ativos de peça. Nos outros projetos, mesmo com uma base parecida, o Resumo continua com os modais de antes.
     *  MESMA lista em services/autonomo/ramais.py (`_PROJETOS`). */
    const PROJETOS = ['PARAIBANOVO'];
    const projetoUsa = nome => PROJETOS.includes(String(nome == null ? '' : nome).trim().toUpperCase());
    const MARCAS = ['CONC', 'CONP_P4', 'RAMAL'];
    const existe = (nome, ctx) => { const n = nomeBase(nome).toUpperCase().replace(/^\[|\]$/g, ''); return !!ctx && ((ctx.nomes && ctx.nomes.has(n)) || !!(ctx.apelidos && ctx.apelidos[n])); };
    const disponivel = (ctx, projeto) => projetoUsa(projeto) && MARCAS.every(m => existe(m, ctx));

    const api = { GRADES, abaDe, abasDe, geraDe, nomeBase, somarGrade, REDES, TIPOS, SERVICOS, CABOS_LIGACAO, lerRamal, ramalEfetivo, calcularRamais, textosColados, caboLigacao, itensLigacao, textoLigacao, calcularLigacoes, itensDe, linhasDe, gruposDaGrade, existe, PROJETOS, projetoUsa, disponivel, numero };
    if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.ModaisObraDados = api;
})(typeof window !== 'undefined' ? window : globalThis);
