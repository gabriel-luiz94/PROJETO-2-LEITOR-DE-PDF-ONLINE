/*
 * resumo_rede.js (TASK-192) — as 4 contagens do «Resumo da rede» (postes, rede de média, rede de baixa e equipamentos instalando), sem DOM.
 * Estava dentro de resumo.js com regras que só serviam à Paraíba; aqui valem para os dois estados, testado em Node (tests/test_resumo_rede_192.py):
 *   · instalando = operação `I` OU `*I` (linha viva também instala); R, *R, M, *M e vazia não contam;
 *   · poste = nome que começa por DT/RC/CV/FV (Paraíba) OU que a CONVENÇÃO DE POSTES do projeto reconhece, com ou sem parâmetros:
 *     em Pernambuco a base cadastra o poste com o nome compacto (`12600D=12600D(fases=TRI), DT12/600`), então o item chega como `12600D`;
 *   · equipamento = TR…, CFU…, CFA…;  média/baixa: cabo com tensão (kV) no rótulo = média (o neutro não entra), sem tensão = baixa; no formato clássico CAA/CAL/P = média, M2X/M3X = baixa.
 */
(function (raiz) {
    'use strict';

    const instalando = op => { const o = String(op == null ? '' : op).trim().toUpperCase(); return o === 'I' || o === '*I'; };
    const semParametros = a => String(a == null ? '' : a).replace(/\(.*$/, '').trim();
    const RE_POSTE_FIXO = /^(DT|RC|CV|FV)/i, RE_EQUIPAMENTO = /^(TR|CFU|CFA)/i;

    /** O item (já com o nome oficial da base) é poste: pela lista fixa da Paraíba ou pela convenção de postes do projeto (`d.convencaoPostes`; sem ela, a de Pernambuco). */
    function ehPoste(ativo, d) {
        const nome = semParametros(ativo);
        if (!nome) return false;
        if (RE_POSTE_FIXO.test(nome)) return true;
        return !!(d.AnotacaoOutros && d.AnotacaoOutros.ehPoste && d.AnotacaoOutros.ehPoste(nome, d.convencaoPostes));
    }

    /**
     * Percorre as linhas de Cabos aceitas por `aceita(operacao)` e chama `cb({ row, codigo, comprimento, fases, neutro, media })` para cada condutor
     * reconhecido (mesma regra do Resumo da rede — TASK-083/116/118). `fases` é null quando o formato não diz (clássico CAA/M2X).
     */
    function percorrerCabos(d, aceita, cb) {
        const linhasCabos = d.cabos || [];
        linhasCabos.forEach((row, idx) => {
            if (!row || row.congelada || !aceita(row.operacao)) return;
            // TASK-116/118: cabo reconhecido, mas sem comprimento na própria linha → vale o comprimento da linha de baixo: só o número ("45 m")
            // ou outro cabo com comprimento ("CAZ9,5 abc 50 m"). A linha de baixo continua sendo contada por si mesma.
            const abaixo = () => {
                const p = linhasCabos[idx + 1];
                if (!p || p.congelada) return null;
                const solto = d.AnotacaoCabos.comprimentoSozinho(p.ativo);
                if (solto !== null) return solto;
                const info = d.extrairPrefixoEComprimento(p.ativo);
                return info ? info.comprimento : null;
            };
            if (d.AnotacaoCabos.ehNotacao(row.ativo)) {                                           // TASK-083: com tensão = média; sem = baixa
                const nr = d.AnotacaoCabos.interpretar(row.ativo);
                nr.itens.forEach(it => {
                    const comp = it.comprimento !== null ? it.comprimento : abaixo();
                    if (comp === null) return;
                    cb({ row, codigo: String(it.ativo).toUpperCase(), comprimento: comp, fases: it.fases || 1, neutro: !!it.neutro, media: nr.tensao !== null });
                });
                return;
            }
            let info = d.extrairPrefixoEComprimento(row.ativo);
            if (!info) {
                const pref = d.extrairPrefixoSemComprimento(row.ativo);
                const comp = pref ? abaixo() : null;
                if (comp === null) return;
                info = { prefixo: pref, comprimento: comp };
            }
            const media = /^(CAA|CAL|P)/i.test(info.prefixo);
            if (media || /^(M2X|M3X)/i.test(info.prefixo))
                cb({ row, codigo: String(info.prefixo).toUpperCase(), comprimento: info.comprimento, fases: null, neutro: false, media });
        });
    }

    /* ── TASK-337: Resumo detalhado — instalando / removendo / mantendo, com e sem linha viva ── */
    const GRUPOS = [['instalando', 'I'], ['removendo', 'R'], ['mantendo', 'M']];
    /** 'I', '*I', 'R'… → { grupo: 'instalando'|'removendo'|'mantendo', lv: bool } ou null (F, vazia e outras não entram). */
    function classificarOperacao(op) {
        const o = String(op == null ? '' : op).trim().toUpperCase();
        const lv = o.startsWith('*'), base = lv ? o.slice(1) : o;
        const g = GRUPOS.find(([, letra]) => letra === base);
        return g ? { grupo: g[0], lv } : null;
    }
    const chaveColuna = c => c.grupo + (c.lv ? '_lv' : '');
    const COLUNAS = GRUPOS.flatMap(([g]) => [g, g + '_lv']);

    /**
     * Mesmos dados de `calcular`; devolve, para cada seção (postes, redeMedia, redeBaixa, equipamentos), as linhas por item
     * ({ item, valores: { instalando, instalando_lv, removendo, removendo_lv, mantendo, mantendo_lv }, condutor: {…} só nos cabos })
     * e os totais por coluna. Cabos: `valores` = metros de vão (o neutro não entra na média, como no resumo), `condutor` = metros × fases.
     */
    function detalhar(d) {
        const secoes = { postes: new Map(), redeMedia: new Map(), redeBaixa: new Map(), equipamentos: new Map() };
        const zera = () => Object.fromEntries(COLUNAS.map(c => [c, 0]));
        const somar = (secao, item, col, v, condutor) => {
            const m = secoes[secao];
            if (!m.has(item)) m.set(item, { item, valores: zera(), condutor: secao.startsWith('rede') ? zera() : undefined, semFases: false });
            const l = m.get(item);
            l.valores[col] += v;
            if (l.condutor) { if (condutor === null) l.semFases = true; else l.condutor[col] += condutor; }
        };

        (d.outros || []).forEach(row => {
            if (!row || row.congelada) return;
            const c = classificarOperacao(row.operacao);
            if (!c) return;
            const col = chaveColuna(c);
            d.AnotacaoOutros.interpretarLinha(row.ativo, 'I', d.extrairPares, d.ctxOutros).itens.forEach(({ ativo, qtd }) => {
                const nome = semParametros(ativo).toUpperCase();
                if (ehPoste(ativo, d)) {                                                        // mesmo poste com nome DT/RC ou compacto vira uma linha só (12600D)
                    const AO = d.AnotacaoOutros, compacto = AO.posteParaCompacto ? AO.posteParaCompacto(nome, d.convencaoPostes) : null;
                    somar('postes', String(compacto || nome).toUpperCase(), col, qtd);
                }
                else if (RE_EQUIPAMENTO.test(nome)) somar('equipamentos', nome, col, qtd);
            });
        });

        percorrerCabos(d, op => !!classificarOperacao(op), m => {
            const col = chaveColuna(classificarOperacao(m.row.operacao));
            if (m.media) { if (!m.neutro) somar('redeMedia', m.codigo, col, m.comprimento, m.fases === null ? null : m.comprimento * m.fases); }
            else somar('redeBaixa', m.codigo, col, m.comprimento, m.fases === null ? null : m.comprimento * m.fases);
        });

        const r = { colunas: COLUNAS.slice() };
        Object.keys(secoes).forEach(k => {
            const linhas = Array.from(secoes[k].values()).sort((a, b) => a.item.localeCompare(b.item, 'pt-BR', { numeric: true }));
            const total = zera();
            linhas.forEach(l => COLUNAS.forEach(c => { total[c] += l.valores[c]; }));
            r[k] = { linhas, total };
        });
        return r;
    }

    /**
     * d = { cabos, outros (linhas da tela), ctxOutros, convencaoPostes, AnotacaoOutros, AnotacaoCabos, extrairPares, extrairPrefixoEComprimento, extrairPrefixoSemComprimento }.
     * Devolve { postes, redeMedia, redeBaixa, equipamentos }.
     */
    function calcular(d) {
        const resumo = { postes: 0, redeMedia: 0, redeBaixa: 0, equipamentos: 0 };

        (d.outros || []).forEach(row => {
            if (!row || row.congelada || !instalando(row.operacao)) return;
            d.AnotacaoOutros.interpretarLinha(row.ativo, 'I', d.extrairPares, d.ctxOutros).itens.forEach(({ ativo, qtd }) => {
                if (ehPoste(ativo, d)) resumo.postes += qtd;
                else if (RE_EQUIPAMENTO.test(semParametros(ativo))) resumo.equipamentos += qtd;
            });
        });

        percorrerCabos(d, op => instalando(op), (m) => {
            if (m.media) { if (!m.neutro) resumo.redeMedia += m.comprimento; }          // TASK-116: o neutro não entra na Média
            else resumo.redeBaixa += m.comprimento;
        });

        return resumo;
    }

    const api = { calcular, detalhar, classificarOperacao, ehPoste, instalando, semParametros };
    if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.ResumoRede = api;
})(typeof window !== 'undefined' ? window : globalThis);
