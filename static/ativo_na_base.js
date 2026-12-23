/*
 * ativo_na_base.js — "o ativo existe na base?" na tela (Cabos e Outros). Sem DOM.
 * Mesma cascata do cálculo para o NOME do ativo (services/validacao_planilhas.nomes_conhecidos): ATIVO (e apelidos) → COMPONENTE → CÓDIGO, só linhas que valem no projeto
 * e na origem (CABOS/OUTROS). Os parâmetros não entram (isso é o C1-PARAM). Quem usa: a cor vermelha do interruptor "Colorir ativos por parâmetros" no Resumo.
 * O que a tela confere é o texto digitado; as regras de conversão da Totalizadora podem trocar um ativo — o Validar (C1-BASE) confere depois da conversão.
 */
(function (raiz) {
    'use strict';
    const AP = (typeof module !== 'undefined' && module.exports) ? require('./ativo_parametros.js') : raiz.AtivoParametros;
    const up = t => String(t == null ? '' : t).trim().toUpperCase();

    function valeNoProjeto(row, projeto) {
        const p = up(row && row.projeto);
        return !p || !projeto || p.split('/').map(up).includes(projeto);
    }

    /** Set (MAIÚSCULAS) dos nomes que o cálculo resolve na base para o projeto e a origem. */
    function nomesDaBase(base, projeto, origem) {
        const proj = up(projeto), org = up(origem), nomes = new Set();
        (base || []).forEach(r => {
            if (!r || !valeNoProjeto(r, proj)) return;
            const ro = up(r.origem);
            if (ro && ro !== org) return;
            const cel = String(r.ativo || '').trim();
            if (cel) {
                const a = AP.analisarCelulaBase(cel);
                if (!a.erro && a.base) { nomes.add(up(a.base)); (a.apelidos || []).forEach(x => nomes.add(up(x))); } else nomes.add(up(cel.split('#')[0]));
            }
            const comp = up(r.componente); if (comp) nomes.add(comp);
            const cod = up(r.codigo); if (cod) nomes.add(cod);
        });
        return nomes;
    }

    /** Dos `ativos` pedidos (texto, com ou sem parâmetros), os que NÃO existem em `nomes`. */
    // TASK-247: nome com vírgula cadastrado como literal ([CAZ7,94]) e pedido sem colchetes (CAZ7,94): vale o nome inteiro, não só até a vírgula
    function foraDaBase(nomes, ativos) {
        return (ativos || []).filter(a => {
            const n = up(AP.nomeBase(a));
            if (n === '' || nomes.has(n)) return false;
            const t = String(a == null ? '' : a).trim(), i = t.indexOf('(');
            return !nomes.has(up(AP.semColchetes(i >= 0 ? t.slice(0, i) : t)));
        });
    }

    /** TASK-335: nomes (MAIÚSCULAS; ativos e apelidos) que a base CADASTRA para o projeto/origem, e se cada um tem alguma linha de INSTALAÇÃO
     *  (fator I ≠ 0, fórmula I ou chamada composta «:=»). Map nome → true/false. Linha com ATIVO em branco herda o ativo de cima e os itens do ativo
     *  também valem pelo COMPONENTE (como o cálculo no servidor): declaração com fatores zerados + itens abaixo NÃO é «sem instalação». */
    function instalacaoPorNome(base, projeto, origem) {
        const proj = up(projeto), org = up(origem), porBase = new Map(), apel = new Map(), compDe = new Map(), compTemI = new Map();
        let celAtual = '';                                           // a base guarda o ATIVO só na 1ª linha: linha com ATIVO em branco herda o ativo de cima (como publicar_ativo/rascunho_ativo)
        (base || []).forEach(r => {
            if (!r) return;
            const propria = String(r.ativo || '').trim();
            if (propria) celAtual = propria;
            if (!valeNoProjeto(r, proj)) return;
            const ro = up(r.origem);
            if (ro && ro !== org) return;
            const cel = propria || celAtual;
            if (!cel) return;
            const a = AP.analisarCelulaBase(cel);
            const comp = up(r.componente);
            const temI = (!a.erro && a.tipo === 'composto') || cel.indexOf(':=') >= 0 || (Number(r.fator_i) || 0) !== 0 || String(r.formula_i || '').trim() !== '';
            if (comp && temI) compTemI.set(comp, true);              // o cálculo acha os itens pelo COMPONENTE, qualquer que seja o ATIVO escrito na linha
            if (a.erro || !a.base) return;
            const nome = up(a.base);
            (a.apelidos || []).forEach(x => apel.set(up(x), nome));
            if (comp && !compDe.has(nome)) compDe.set(nome, comp);
            porBase.set(nome, (porBase.get(nome) || false) || temI);
        });
        compDe.forEach((comp, nome) => { if (!porBase.get(nome) && compTemI.get(comp)) porBase.set(nome, true); });
        apel.forEach((b, x) => { if (!porBase.has(x) && porBase.has(b)) porBase.set(x, porBase.get(b)); });
        return porBase;
    }

    /** TASK-335: dos `ativos` pedidos (cadastrados na base), os que NÃO geram nada em instalação. Nome que o mapa não conhece fica de fora
     *  (quem decide «não existe na base» é foraDaBase). */
    function semInstalacao(mapa, ativos) {
        return (ativos || []).filter(a => {
            const n = up(AP.nomeBase(a));
            return n !== '' && mapa.has(n) && mapa.get(n) === false;
        });
    }

    const api = { nomesDaBase, foraDaBase, valeNoProjeto, instalacaoPorNome, semInstalacao };
    if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.AtivoNaBase = api;
})(typeof window !== 'undefined' ? window : globalThis);
