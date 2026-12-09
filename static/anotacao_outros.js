/*
 * anotacao_outros.js (TASK-081) — notação compacta na tabela Outros: "11600D, 2 N3, T3" (itens separados por ", ").
 * MESMA lógica de services/anotacao_outros.py (paridade testada em tests/test_anotacao_outros.py). Sem DOM. Depende de AtivoParametros.
 * O usuário vê o que digitou; a tradução para o formato antigo é implícita (interpretarLinha). O "classico" é o leitor do formato
 * ANTIGO de cada chamador: recebe o texto e devolve [{ativo, qtd}].
 */
(function (raiz) {
    'use strict';
    const AP = (typeof module !== 'undefined' && module.exports) ? require('./ativo_parametros.js') : raiz.AtivoParametros;
    const CP = (typeof module !== 'undefined' && module.exports) ? require('./convencao_postes.js') : raiz.ConvencaoPostes;          // TASK-174
    const RE_QTD = /^\*?\d+(?:[.,]\d+)?$/;
    const RE_QTD_ANTIGA = /^\*?\d+(?:[.,]\d+)?[-xX][A-Za-z(].*$/;
    const RE_QTD_CLASSICA = /^[*-]?\d+(?:[.,]\d+)?[Xx-].+$/;          // token do formato antigo (qtd-ativo): decide entre o formato antigo e o compacto numa linha sem vírgula+espaço
    const txt = t => String(t == null ? '' : t);

    // TASK-174: o que é poste vem da convenção de postes do projeto (`ctx.convencao_postes`; sem ela, a de Pernambuco) — a lógica mora em convencao_postes.js.
    /** Nome de poste → notação compacta, ou null (DT11/600 → 11600D; o próprio compacto quando se resolve). Mesma lógica de services/anotacao_outros.py. */
    function compactoDoPoste(nome, conv) { return CP.compactoDoPoste(nome, conv); }
    function ehPoste(nome, conv) { return CP.ehPoste(nome, conv); }
    function posteParaCompacto(nome, conv) { return CP.compactoDoPoste(nome, conv); }
    function compactoParaPoste(token, postes, conv) { return CP.compactoParaPoste(token, postes, conv); }

    /** Vírgulas fora de parênteses: [[posição, 'separador'|'decimal'|'invalida']]. */
    function virgulas(texto) {
        const saida = []; let prof = 0, colchete = false;
        for (let i = 0; i < texto.length; i++) {
            const ch = texto[i];
            if (colchete) { colchete = ch !== ']'; continue; }
            if (ch === '[') colchete = true;
            else if (ch === '(') prof++;
            else if (ch === ')' && prof > 0) prof--;
            else if (ch === ',' && prof === 0) {
                const prox = i + 1 < texto.length ? texto[i + 1] : '', ant = i > 0 ? texto[i - 1] : '';
                if (prox === '' || /\s/.test(prox)) saida.push([i, 'separador']);
                else if (/\d/.test(ant) && /\d/.test(prox)) saida.push([i, 'decimal']);
                else saida.push([i, 'invalida']);
            }
        }
        return saida;
    }

    function ehCompacta(texto) { return virgulas(txt(texto)).some(v => v[1] === 'separador'); }

    // TASK-300: o Leitor anota a cerca com os fios no fim do nome ("ATR-CERCA-PL-5FF" = 5 fios farpados, "...-4FL" = 4 lisos, "...-5F").
    const RE_FIOS = /^(.+?)-(\d+)F?([FL])$/;
    function fiosNoNome(base, ctx) {
        const m = RE_FIOS.exec(base);
        if (!m) return null;
        ctx = ctx || {};
        const pre = m[1], apelidos = ctx.apelidos || {};
        const oficial = ctx.nomes && ctx.nomes.has(pre) ? pre : (Object.prototype.hasOwnProperty.call(apelidos, pre) ? apelidos[pre] : null);
        const sig = oficial && (ctx.assinaturas || {})[oficial];
        if (!oficial || !sig || !(sig.nomes || []).includes('DESCR')) return null;
        return [oficial, `${parseInt(m[2], 10)}${m[3]}`];
    }
    function comDescr(oficial, descr, params) {
        if (!params) return `${oficial}(DESCR=${descr})`;
        const dentro = params.startsWith('(') && params.endsWith(')') ? params.slice(1, -1) : params;
        if (dentro.split(',').some(x => x.trim().toUpperCase().startsWith('DESCR='))) return oficial + params;
        return `${oficial}(DESCR=${descr}` + (dentro.trim() ? `,${dentro})` : ')');
    }

    function resolverNome(nome, ctx) {
        nome = txt(nome).trim().toUpperCase();
        if (AP.literalDe(nome) !== null) return [nome, null];                  // TASK-108: [nome literal] — sem apelido nem notação compacta; vale como está
        const i = nome.indexOf('('), base = i !== -1 ? nome.slice(0, i) : nome, params = i !== -1 ? nome.slice(i) : '';
        ctx = ctx || {};
        if (ctx.nomes && ctx.nomes.has(base)) return [base + params, null];
        if (ctx.apelidos && Object.prototype.hasOwnProperty.call(ctx.apelidos, base)) return [ctx.apelidos[base] + params, null];
        const f = fiosNoNome(base, ctx);
        if (f) return [comDescr(f[0], f[1], params), null];
        const c = compactoParaPoste(base, ctx.postes, ctx.convencao_postes);
        if (c !== null) return c.erro ? [base + params, c.erro] : [c.ativo + params, null];
        return [base + params, null];
    }

    function qtdDe(t) {
        t = t.trim();
        const neg = t.startsWith('*'), v = parseFloat((neg ? t.slice(1) : t).replace(',', '.'));
        return neg ? -v : v;
    }

    /** Acrescenta NOME=valor ao pedido quando a assinatura tem o parâmetro e o pedido não o informou (N1 ou N1(A)). */
    function comParam(ativo, nome, valor, assinaturas, k) {
        k = k || 0;       // TASK-096: a repetição do parâmetro (0 = o 1º `cabo`, 1 = o 2º `cabo`…)
        const i = ativo.indexOf('('), base = i !== -1 ? ativo.slice(0, i) : ativo, sig = assinaturas[base], alvo = k ? `${nome}#${k + 1}` : nome;
        if (!sig || !sig.nomes.includes(alvo)) return ativo;
        if (i === -1) return `${ativo}(${nome}=${valor})`;
        if (!ativo.endsWith(')')) return ativo;
        const itens = ativo.slice(i + 1, -1).split(',').map(x => x.trim()).filter(x => x);
        if (itens.filter(x => x.toUpperCase().startsWith(nome + '=')).length > k) return ativo;
        if (!itens.some(x => x.includes('=')) && itens.length > sig.nomes.filter(n => !n.startsWith('OBRA.')).indexOf(alvo)) return ativo;          // TASK-165: OBRA.* não entra na posição
        return `${ativo.slice(0, -1)},${nome}=${valor})`;
    }

    function resolveParaPoste(token, ctx) {
        const [nome, erro] = resolverNome(token, ctx);
        return erro === null && ehPoste(nome, ctx && ctx.convencao_postes) && !/^\*?\d+(?:[.,]\d+)?[-xX]/.test(token);
    }

    // TASK-288: no formato antigo o "-" separa quantidade de ativo ("2-N3"). Um nome/apelido CONHECIDO com hífen ("1-ATR-CERCA-TR(8F)", "2-CE-4_SHU")
    // é trocado pelo nome oficial antes da separação (com "-" no oficial, vira [nome literal]). Nome desconhecido fica como está.
    const RE_QTD_NOME_HIFEN = /(^|\s)([*-]?\d+(?:[.,]\d+)?[-xX])([A-Za-z0-9_./]+(?:-[A-Za-z0-9_./]+)+)/g;
    function protegerHifens(t, ctx) {
        const nomes = ctx && ctx.nomes, apelidos = (ctx && ctx.apelidos) || {};
        if (!nomes && !Object.keys(apelidos).length) return t;
        return t.replace(RE_QTD_NOME_HIFEN, (m0, ini, qtd, nome) => {
            const base = nome.toUpperCase();
            const oficial = nomes && nomes.has(base) ? base : (Object.prototype.hasOwnProperty.call(apelidos, base) ? apelidos[base] : null);
            if (!oficial) {
                const f = fiosNoNome(base, ctx);                              // TASK-300: "1-ATR-CERCA-PL-5FF"
                return f && !f[0].includes('-') ? ini + qtd + comDescr(f[0], f[1]) : m0;
            }
            return ini + qtd + (oficial.includes('-') ? `[${oficial}]` : oficial);
        });
    }

    function interpretarLinha(texto, operacao, classico, ctx) {
        const t = txt(texto).trim(), op = txt(operacao).trim().toUpperCase();
        const r = { formato: 'antigo', itens: [], erros: [] };
        if (!t) return r;
        const vs = virgulas(t);
        if (vs.some(v => v[1] === 'invalida')) {
            r.erros.push({ cod: 'VIRGULA', msg: `vírgula sem espaço em '${t}': use vírgula + espaço para separar itens (decimal só entre dígitos, ex.: 0,5)` });
            r.formato = vs.some(v => v[1] === 'separador') ? 'compacto' : 'antigo';
            return r;
        }
        let brutos = [];
        if (!vs.length && AP.dividirTokens(t).length === 1 && resolveParaPoste(t, ctx)) {
            // TASK-082: poste sozinho na linha ("11300D", como o Leitor de Pernambuco entrega) = 1 poste, sem quantidade
            r.formato = 'compacto';
            brutos = [{ ativo: t, qtd: 1 }];
        } else if (vs.some(v => v[1] === 'separador') || !AP.dividirTokens(t).some(p => RE_QTD_CLASSICA.test(p))) {
            // o ÚNICO delimitador é ", " (vírgula + espaço): um ativo com espaço no nome ("CE3 PR") é UM item. Linha sem vírgula e sem nenhum "qtd-ativo" também é compacta (um item só).
            r.formato = 'compacto';
            const partes = []; let ini = 0;
            for (const [c, tipo] of vs) if (tipo === 'separador') { partes.push(t.slice(ini, c)); ini = c + 1; }
            partes.push(t.slice(ini));
            for (const parte of partes) {
                const palavras = AP.dividirTokens(parte.trim());
                if (!palavras.length) { r.erros.push({ cod: 'FORMATO', msg: `item vazio em '${t}'` }); continue; }
                let qtd, nome;
                if (palavras.length >= 2 && RE_QTD.test(palavras[0])) { qtd = qtdDe(palavras[0]); nome = palavras.slice(1).join(' '); }      // "2 CE3 PR" = quantidade 2 de "CE3 PR"
                else { qtd = 1; nome = palavras.join(' '); }                                                                                   // "CE3 PR" = 1 de "CE3 PR"
                if (RE_QTD_ANTIGA.test(nome)) { r.erros.push({ cod: 'MISTURA', msg: `'${nome}' usa a quantidade do formato antigo (qtd-ativo) numa linha em vírgulas; use 'quantidade ativo'` }); continue; }
                brutos.push({ ativo: nome, qtd });
            }
        } else {
            brutos = classico(protegerHifens(t, ctx)).map(i => ({ ativo: i.ativo, qtd: i.qtd }));
        }
        if (r.erros.length) return r;
        let itens = [];
        for (const b of brutos) {
            const [nome, erro] = resolverNome(b.ativo, ctx);
            if (erro) r.erros.push({ cod: 'FORMATO', msg: erro });
            itens.push({ ativo: nome, qtd: b.qtd, operacao: op });
        }
        if (r.erros.length) return r;
        const assinaturas = (ctx && ctx.assinaturas) || {};
        const parametrosLinha = (ctx && ctx.parametros_linha) || {}, parametrosEstrutura = (ctx && ctx.parametros_estrutura) || {};      // TASK-096: por estrutura da linha (N1 e N4 não se misturam)
        let posteAtual = (ctx && ctx.poste_do_ponto) || null;                          // TASK-235: o poste de outra linha do mesmo ponto (inclusive fictícia, F); o da própria linha manda
        const convPostes = ctx && ctx.convencao_postes;
        for (const it of itens) {
            if (ehPoste(it.ativo, convPostes)) posteAtual = posteParaCompacto(it.ativo, convPostes);
            else {
                const parametrosDoItem = parametrosEstrutura[AP.nomeBase(it.ativo)] || parametrosLinha;
                Object.keys(parametrosDoItem).forEach(nome => { [].concat(parametrosDoItem[nome]).forEach((v, k) => { it.ativo = comParam(it.ativo, nome, v, assinaturas, k); }); });   // TASK-084; TASK-096: lista = um valor por repetição do parâmetro
                if (posteAtual) it.ativo = comParam(it.ativo, 'POSTE', posteAtual, assinaturas);
            }
        }
        if (op === 'M' || op === '*M') {
            itens = itens.filter(i => !ehPoste(AP.nomeBase(i.ativo), convPostes)).map(i => Object.assign({}, i, { operacao: op === 'M' ? 'I' : '*I' }));
        }
        r.itens = itens;
        return r;
    }

    const fmt = q => Number.isInteger(q) ? String(q) : String(q);

    function textoEquivalente(texto, classico, ctx) {
        const r = interpretarLinha(texto, '', classico, ctx);
        if (r.erros.length || !r.itens.length) return txt(texto);
        return r.itens.map(i => `${fmt(i.qtd)}-${i.ativo.replace(/[(].*$/, '')}`).join(' ');
    }

    function contextoDaBase(linhas, projeto, convencaoPostes) {
        const p = txt(projeto).trim().toUpperCase(), nomes = new Set(), postes = new Set();
        for (const l of linhas || []) {
            const lp = txt(l.projeto).trim().toUpperCase();
            if (lp && p && !lp.split('/').map(x => x.trim()).includes(p)) continue;
            const cel = txt(l.ativo).trim();
            if (!cel) continue;
            const a = AP.analisarCelulaBase(cel);
            if (a.erro || !a.base) continue;
            nomes.add(a.base);
            if (ehPoste(a.base, convencaoPostes)) postes.add(a.base);
        }
        return { apelidos: AP.apelidosDoProjeto(linhas, projeto), nomes, postes, assinaturas: AP.assinaturasDoProjeto(linhas, projeto), convencao_postes: convencaoPostes };
    }

    /** TASK-094: nomes de TODOS os itens que não são poste, na ordem da linha (`9400D, N1, N4` → N1, N4). */
    // TASK-244: «2 FLABIT» são DUAS estruturas no vínculo. As cópias (2ª, 3ª…) vão no FIM da lista, depois de todas as da linha,
    // para não mudar a posição (e os vínculos) das que já existiam. Só quantidade inteira ≥ 2; no máximo MAX_UNIDADES por linha.
    const MAX_UNIDADES = 20;
    function codigosEstruturas(texto, classico, ctx) {
        const itens = interpretarLinha(texto, '', classico, ctx).itens.filter(i => !ehPoste(AP.nomeBase(i.ativo), ctx && ctx.convencao_postes));
        const nomes = itens.map(i => AP.nomeBase(i.ativo));
        itens.forEach(i => {
            const q = Number(i.qtd);
            if (Number.isInteger(q) && q > 1) for (let k = 1; k < q && nomes.length < MAX_UNIDADES; k++) nomes.push(AP.nomeBase(i.ativo));
        });
        return nomes;
    }

    function codigoEstrutura(texto, classico, ctx) {
        const r = interpretarLinha(texto, '', classico, ctx);
        for (const i of r.itens) if (!ehPoste(AP.nomeBase(i.ativo), ctx && ctx.convencao_postes)) return AP.nomeBase(i.ativo);
        return '';
    }

    const api = { ehPoste, posteParaCompacto, compactoParaPoste, ehCompacta, interpretarLinha, textoEquivalente, contextoDaBase, codigoEstrutura, codigosEstruturas, protegerHifens };
    if (typeof module !== 'undefined' && module.exports) module.exports = api;
    else raiz.AnotacaoOutros = api;
})(typeof window !== 'undefined' ? window : globalThis);
