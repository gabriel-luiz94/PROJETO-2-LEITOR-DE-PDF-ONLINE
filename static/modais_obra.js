/*
 * modais_obra.js (TASK-346) — tela dos modais Conexões, Ramais, Apoios e Linha viva (o conteúdo e as contas estão em modais_obra_dados.js).
 * Só vale no projeto cuja base tem os ativos de peça (ModaisObraDados.disponivel); nos outros, `abrir` devolve false e o Resumo usa os modais de antes.
 * O Resumo entrega o acesso às tabelas em `iniciar(host)`.
 */
(function (raiz) {
    'use strict';
    const doc = raiz.document, D = raiz.ModaisObraDados, P = raiz.ModaisObraPre;
    if (!doc || !D) return;
    let host = null, tela = null, atual = '', aba = {}, refazResumo = () => {};
    const estado = { grade: {}, pre: {}, ligacoes: [], corrosao: false };          // pre = {modal: {chave: {v, de, completo}}}: o que o Preencher pela obra colocou
    let avisosPre = {}, modoPre = {};

    const CSS = `
    .mo-caixa{background:#161b22;border:1px solid #30363d;border-radius:8px;color:#e6edf3;color-scheme:dark;width:min(960px,96vw);max-height:94vh;box-sizing:border-box;padding:18px 22px;display:flex;flex-direction:column;gap:12px;font-size:.87rem;box-shadow:0 10px 30px rgba(0,0,0,.5)}
    .mo-caixa.larga{width:min(1320px,97vw)}
    .mo-topo{display:flex;justify-content:space-between;gap:16px;align-items:flex-start}
    .mo-topo h3{margin:0;font-size:1.1rem}
    .mo-caixa p{margin:4px 0 0;color:#9ba6b2;font-size:.8rem;line-height:1.45}
    .mo-x{background:none;border:0;color:#9ba6b2;font-size:1.25rem;line-height:1;width:30px;height:30px;cursor:pointer;border-radius:5px}
    .mo-x:hover{color:#e6edf3;background:rgba(255,255,255,.07)}
    .mo-abas{display:flex;flex-wrap:wrap;gap:2px;border-bottom:1px solid #30363d}
    .mo-abas button{background:none;border:0;border-bottom:2px solid transparent;color:#9ba6b2;padding:8px 9px;font:inherit;font-size:.8rem;cursor:pointer}
    .mo-abas button[aria-selected=true]{color:#e6edf3;border-bottom-color:#d97706}
    .mo-corpo{flex:1 1 auto;min-height:120px;overflow:auto}
    .mo-grade{display:grid;gap:18px 28px;align-items:start}
    .mo-grade.duas{grid-template-columns:repeat(2,minmax(0,1fr))}
    .mo-grade.conectores{grid-template-columns:minmax(0,1.35fr) minmax(0,1fr)}
    .mo-alta{grid-row:span 2}
    .mo-caixa h4{margin:0 0 4px;font-size:.82rem;color:#79b8ff}
    .mo-caixa table{width:100%;border-collapse:collapse}
    .mo-caixa th,.mo-caixa td{padding:4px 7px;border-bottom:1px solid #21262d;text-align:left;font-weight:400}
    .mo-caixa td{white-space:normal}.mo-caixa .mo-at{white-space:nowrap}
    .mo-caixa thead th{position:sticky;top:0;background:#161b22;z-index:1;color:#9ba6b2;font-size:.75rem;font-weight:600;white-space:nowrap}
    .mo-caixa .mo-c{text-align:center;width:78px}
    .mo-at{font-family:'JetBrains Mono',monospace;font-size:.75rem;color:#8b98a5;margin-left:9px}
    .mo-falta .mo-at{color:#e3b341}
    .mo-caixa input[type=text],.mo-caixa select,.mo-caixa textarea{background:#0d1117;border:1px solid #3d444d;border-radius:5px;color:#e6edf3;height:28px;box-sizing:border-box;padding:0 6px;font:inherit;font-size:.8rem}
    .mo-caixa input[type=text]:focus,.mo-caixa select:focus,.mo-caixa textarea:focus{outline:none;border-color:#58a6ff}
    .mo-caixa input.mo-n{width:58px;text-align:center;font-family:'JetBrains Mono',monospace}
    .mo-caixa input.mo-n.cheio{background:#1c2a3d;border-color:#58a6ff}
    .mo-caixa input.mo-n.pre{background:#2d2612;border-color:#e3b341}
    .mo-de{color:#e3b341;font-size:.75rem;margin-left:9px;overflow-wrap:anywhere}
    .mo-pre{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:center;background:#0d1117;border:1px solid #30363d;border-radius:6px;padding:9px 12px;font-size:.78rem;color:#9ba6b2;line-height:1.45;flex:none}
    .mo-pre button{border:1px solid #e3b341;color:#e3b341;background:none;border-radius:6px;padding:7px 13px;font:inherit;font-weight:600;cursor:pointer;white-space:nowrap}
    .mo-de.ok{color:#56d364}
    .mo-pre b{color:#e6edf3;font-size:.82rem}
    .mo-pre button:hover{background:rgba(227,179,65,.12)}
    .mo-pre button.on{background:#e3b341;color:#161b22}
    .mo-pre button:disabled{opacity:.45;cursor:default}
    .mo-pre label{color:#e6edf3;cursor:pointer}
    .mo-lv{flex-basis:100%;display:flex;flex-wrap:wrap;gap:6px 20px;max-height:110px;overflow:auto;font-family:'JetBrains Mono',monospace}
    .mo-pre span{flex:1;min-width:280px}
    .mo-pre .mo-aviso{flex-basis:100%;max-height:72px;overflow:auto}
    .mo-caixa input.mo-n:disabled{opacity:.35}
    .mo-caixa input.mo-texto{width:100%;min-width:230px;font-family:'JetBrains Mono',monospace;background:transparent;border-color:transparent}
    .mo-caixa input.mo-texto:hover{border-color:#3d444d}
    .mo-caixa input[type=checkbox],.mo-caixa input[type=radio]{width:16px;height:16px;accent-color:#d97706;vertical-align:middle}
    .mo-caixa textarea{width:100%;height:96px;padding:8px;resize:vertical;font-family:'JetBrains Mono',monospace}
    .mo-tag{border:1px solid;border-radius:4px;padding:2px 7px;font-size:.7rem;font-weight:600;white-space:nowrap}
    .mo-linha{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:center}
    .mo-colar{border:1px solid #58a6ff;border-radius:6px;background:#0d1117;padding:12px;display:flex;flex-direction:column;gap:8px}
    .mo-colar[hidden]{display:none}
    .mo-saida{background:#0d1117;border:1px solid #30363d;border-radius:6px;padding:10px 12px;display:grid;grid-template-columns:96px minmax(0,1fr);gap:7px 12px;max-height:128px;overflow:auto;flex:none}
    .mo-saida>b{font-size:.75rem;padding-top:4px}
    .mo-chips{display:flex;flex-wrap:wrap;gap:5px;font-family:'JetBrains Mono',monospace;font-size:.76rem;min-height:24px;align-items:center;color:#9ba6b2}
    .mo-chips span{background:#161b22;border:1px solid #30363d;border-radius:5px;padding:3px 7px;color:#e6edf3}
    .mo-chips span.falta{border-color:#e3b341;color:#e3b341}
    .mo-aviso{grid-column:1/-1;color:#e3b341;font-size:.78rem;line-height:1.45}
    .mo-pe{display:flex;justify-content:flex-end;gap:10px;flex:none}
    .mo-pe button,.mo-linha button,.mo-colar button{padding:7px 14px;font-size:.82rem}
    .mo-pe .btn-primary:disabled{opacity:.45;cursor:default;transform:none}
    @media (max-width:760px){.mo-grade.duas,.mo-grade.conectores{grid-template-columns:minmax(0,1fr)}.mo-alta{grid-row:auto}}`;

    function el(tag, props, filhos) {
        const e = doc.createElement(tag);
        Object.entries(props || {}).forEach(([k, v]) => {
            if (v === undefined || v === null || v === false) return;
            if (k === 'text') e.textContent = v;
            else if (k === 'class') e.className = v;
            else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
            else if (k === 'value' || k === 'checked' || k === 'disabled' || k === 'hidden') e[k] = v;
            else e.setAttribute(k, v);
        });
        [].concat(filhos || []).forEach(f => { if (f !== null && f !== undefined) e.append(f); });
        return e;
    }
    const opcoes = lista => lista.map(([v, n]) => el('option', { value: v, text: n }));
    const contexto = () => { try { return host ? host.contexto() : null; } catch (e) { return null; } };
    const ativo = () => D.disponivel(contexto(), host && host.projeto ? host.projeto() : '');
    const ramais = () => (host ? host.ramais() : []);

    /* ───────────── moldura ───────────── */
    function moldura() {
        if (tela) return;
        doc.head.append(el('style', { text: CSS }));
        tela = el('div', { id: 'modal-obra', class: 'modal-overlay hidden' });
        tela.addEventListener('keydown', e => { if (e.key === 'Escape') { e.stopPropagation(); fechar(); } });
        doc.body.append(tela);
    }
    function fechar() { if (tela) tela.classList.add('hidden'); if (host) host.aoMudar(); }

    /** O quadro "o que vai para Outros": devolve {no, mostrar(itens, avisos)}. */
    function quadroSaida() {
        const i = el('div', { class: 'mo-chips' }), r = el('div', { class: 'mo-chips' }), av = el('div', { class: 'mo-aviso', role: 'status' });
        const no = el('div', { class: 'mo-saida' }, [el('b', { text: 'INSTALANDO', style: 'color:#56d364' }), i, el('b', { text: 'REMOVENDO', style: 'color:#ff7b72' }), r, av]);
        return { no, mostrar(itens, avisos) {
            const ctx = contexto(), faltam = new Set();
            [[i, 'I'], [r, 'R']].forEach(([caixa, op]) => {
                const l = itens.filter(x => x.operacao === op).map(x => { const tem = D.existe(x.ativo, ctx); if (!tem) faltam.add(D.nomeBase(x.ativo)); return el('span', { class: tem ? '' : 'falta', text: `${x.qtd}-${x.ativo}` }); });
                caixa.replaceChildren(...(l.length ? l : ['Nada']));
            });
            const t = (avisos || []).concat(faltam.size ? ['Não existe na base deste projeto: ' + [...faltam].join(', ')] : []);
            av.textContent = t.join('. ') + (t.length ? '.' : ''); av.hidden = !t.length;
        } };
    }

    function abas(lista, escolhida, aoEscolher) {
        return el('div', { class: 'mo-abas', role: 'tablist' }, lista.map(n => el('button', { type: 'button', role: 'tab', 'aria-selected': String(n === escolhida), text: n, onclick: () => aoEscolher(n) })));
    }
    function topo(titulo, sub) {
        return el('div', { class: 'mo-topo' }, [el('div', {}, [el('h3', { id: 'mo-titulo', text: titulo }), el('p', { text: sub })]), el('button', { type: 'button', class: 'mo-x', 'aria-label': 'Fechar', text: '×', onclick: fechar })]);
    }
    function montar(larga, filhos) {
        tela.replaceChildren(el('div', { class: 'mo-caixa' + (larga ? ' larga' : ''), role: 'dialog', 'aria-modal': 'true', 'aria-labelledby': 'mo-titulo' }, filhos));
    }

    /* ───────────── Preencher pela obra (TASK-348/349: Conexões e Apoios) ───────────── */
    const PREENCHE = { conexoes: o => P.preencher(o), apoios: o => P.preencherApoios(Object.assign({ corrosao: estado.corrosao }, o)) };
    const focar = s => { const x = tela.querySelector(s) || tela.querySelector('.mo-x'); if (x) x.focus(); };      // o redesenho tira o foco, e sem foco o Esc não fecha
    const temPre = id => !!(P && host && host.obra && PREENCHE[id]);
    /** `modo` = 'falta' (desconta o que Demais Ativos já tem) ou 'tudo'. Mexe só em campo vazio ou preenchido por ele mesmo; o que a pessoa digitou fica como está. */
    function preencherPelaObra(id, modo) {
        const valores = estado.grade[id] = estado.grade[id] || {}, r = PREENCHE[id](host.obra()), antes = estado.pre[id] || {}, agora = {}, usa = modo === 'tudo' ? r.valores : r.falta;
        let n = 0, mantidos = 0;
        Object.keys(antes).forEach(k => { if (valores[k] === antes[k].v) delete valores[k]; });
        Object.keys(r.de).forEach(k => {
            const v = usa[k] || '', pede = r.valores[k];
            if (valores[k]) { mantidos++; return; }
            const x = agora[k] = { v, de: r.de[k] + (r.tem[k] && pede ? ` · pede ${pede.replace('.', ',')}, já tem ${String(r.tem[k]).replace('.', ',')}` : ''), completo: !v && !r.falta[k] };
            if (v) { valores[k] = x.v = v.replace('.', ','); n++; }
        });
        estado.pre[id] = agora; modoPre[id] = modo;
        avisosPre[id] = (mantidos ? [`${mantidos} campo(s) digitados por você foram mantidos`] : []).concat(r.avisos);
        host.avisar(n ? `${n} campo(s) preenchidos pela obra. Confira antes de adicionar.` : Object.keys(r.de).length ? 'Nada falta: a obra já tem tudo o que ela pede aqui.' : 'A obra não tem nada para preencher aqui.');
        desenharGrade(id); focar('.mo-pre button.on');
    }
    function faixaPre(id) {
        const botao = (modo, texto) => el('button', { type: 'button', class: modoPre[id] === modo ? 'on' : '', 'aria-pressed': String(modoPre[id] === modo), text: texto, onclick: () => preencherPelaObra(id, modo) });
        const corrosao = id !== 'apoios' ? null : el('label', {}, [el('input', { type: 'checkbox', checked: estado.corrosao, onchange: e => { estado.corrosao = e.target.checked; if (modoPre[id]) preencherPelaObra(id, modoPre[id]); } }), ' Área de corrosão (cabo NI na descida do trafo)']);
        return el('div', { class: 'mo-pre' }, [el('b', { text: 'Preencher pela obra:' }), botao('falta', 'Só o que falta'), botao('tudo', 'Tudo'),
            el('span', { text: '“Só o que falta” desconta o que já está em Demais Ativos: do desenho, digitado ou lançado por um modal. Em amarelo, o que veio da obra; em verde, o que já está completo; em azul, o que você digitou.' }), corrosao,
            avisosPre[id] && avisosPre[id].length ? el('div', { class: 'mo-aviso', role: 'status', text: avisosPre[id].join('. ') + '.' }) : null]);
    }

    /* ───────────── marcar linhas da obra como linha viva (TASK-349) ───────────── */
    function faixaLV() {
        const linhas = host.linhasParaLV(), marcadas = new Set();
        const bt = el('button', { type: 'button', text: 'Marcar como linha viva', disabled: true, onclick: () => { host.marcarLV([...marcadas]); desenharGrade('linha-viva'); focar('.mo-x'); } });
        return el('section', { class: 'mo-pre', 'aria-label': 'Marcar linhas da obra como linha viva' }, [el('b', { text: 'Linhas da obra em linha viva' }),
            el('span', { text: linhas.length ? 'Marque as que serão feitas em linha viva. A operação troca para *I, *R ou *M.' : 'Nenhuma linha com estrutura, chave ou trafo fora de linha viva.' }), linhas.length ? bt : null,
            linhas.length ? el('div', { class: 'mo-lv' }, linhas.map(l => el('label', {}, [el('input', { type: 'checkbox', onchange: e => { if (e.target.checked) marcadas.add(l.i); else marcadas.delete(l.i); bt.disabled = !marcadas.size; } }), ` ${l.op} · ${l.ativo}`]))) : null]);
    }

    /* ───────────── grades: Conexões, Apoios, Linha viva ───────────── */
    function esvaziar(id) { estado.grade[id] = {}; delete estado.pre[id]; delete avisosPre[id]; delete modoPre[id]; }
    function desenharGrade(id) {
        const g = D.GRADES[id], ctx = contexto(), valores = estado.grade[id] = estado.grade[id] || {}, lista = D.abasDe(id);
        if (lista.length && !lista.includes(aba[id])) aba[id] = lista[0];
        const secoes = lista.length ? g.secoes.filter(s => D.abaDe(s) === aba[id]) : g.secoes, saida = quadroSaida();
        const add = el('button', { type: 'button', class: 'btn-primary', text: 'Adicionar à tabela Outros', onclick: () => {
            const grupos = D.gruposDaGrade(id, valores);
            if (!grupos.length) return;
            host.adicionar(grupos);
            esvaziar(id);
            fechar();
        } });
        refazResumo = () => { const itens = D.somarGrade(id, valores); saida.mostrar(itens); add.disabled = !itens.length; };
        const tabela = s => {
            const pre = estado.pre[id] || {}, daObra = k => !!pre[k] && (valores[k] || '') === pre[k].v;
            const corpo = s.linhas.map((l, i) => {
                const falta = l[2].some(t => D.geraDe(t).some(x => !D.existe(x.ativo, ctx)));
                const de = el('span', { class: 'mo-de' }), origem = () => { const ks = l[2].map((g, j) => `${s.nome}/${i}/${j}`).filter(daObra); de.textContent = ks.map(k => pre[k].de).join(' · '); de.classList.toggle('ok', ks.length > 0 && ks.every(k => pre[k].completo)); };
                origem();
                return el('tr', { class: falta ? 'mo-falta' : '' }, [
                    el('td', {}, [l[0], el('span', { class: 'mo-at', text: l[1] + (falta ? ' · não existe na base' : '') }), de]),
                    ...s.cols.map((c, j) => {
                        const gera = l[2][j], chave = `${s.nome}/${i}/${j}`;
                        if (!gera) return el('td', { class: 'mo-c' });
                        const semBase = D.geraDe(gera).some(x => !D.existe(x.ativo, ctx));
                        const inp = el('input', { type: 'text', inputmode: 'decimal', class: 'mo-n' + (valores[chave] ? (daObra(chave) ? ' pre' : ' cheio') : ''), value: valores[chave] || '', disabled: semBase, 'aria-label': `${l[0]}, ${c}`, 'data-chave': chave, autocomplete: 'off' });
                        inp.addEventListener('input', () => {
                            const v = inp.value.replace(/[^\d.,]/g, '');
                            if (v !== inp.value) inp.value = v;
                            if (v) valores[chave] = v; else delete valores[chave];
                            inp.classList.toggle('pre', !!v && daObra(chave)); inp.classList.toggle('cheio', !!v && !daObra(chave)); origem();
                            refazResumo();
                        });
                        return el('td', { class: 'mo-c' }, inp);
                    })]);
            });
            return el('section', { class: s.alta ? 'mo-alta' : '', 'aria-label': s.nome }, [
                secoes.length > 1 ? el('h4', { text: s.nome }) : null, s.nota ? el('p', { text: s.nota, style: 'margin:0 0 6px' }) : null,
                el('table', {}, [el('thead', {}, el('tr', {}, [el('th', { scope: 'col', text: s.rotulo }), ...s.cols.map(c => el('th', { scope: 'col', class: 'mo-c', text: c }))])), el('tbody', {}, corpo)])]);
        };
        const corpo = el('div', { class: 'mo-corpo' }, el('div', { class: 'mo-grade' + (secoes.length < 2 ? '' : lista.length ? ' conectores' : ' duas') }, secoes.map(tabela)));
        corpo.addEventListener('keydown', e => {                              // Enter e ↑↓ andam pelos campos da mesma coluna
            if (!['Enter', 'ArrowDown', 'ArrowUp'].includes(e.key) || !e.target.classList.contains('mo-n')) return;
            e.preventDefault();
            const td = e.target.parentElement, col = [...td.parentElement.children].indexOf(td);
            let tr = td.parentElement;
            do tr = e.key === 'ArrowUp' ? tr.previousElementSibling : tr.nextElementSibling; while (tr && !(tr.children[col] && tr.children[col].querySelector('input:not(:disabled)')));
            if (tr) { const n = tr.children[col].querySelector('input'); n.focus(); n.select(); }
        });
        montar(false, [topo(g.titulo, g.sub), lista.length ? abas(lista, aba[id], n => { aba[id] = n; desenharGrade(id); tela.querySelector('[aria-selected=true]').focus(); }) : null, temPre(id) ? faixaPre(id) : null, id === 'linha-viva' && host.linhasParaLV ? faixaLV() : null, corpo, saida.no,
            el('div', { class: 'mo-pe' }, [el('button', { type: 'button', class: 'btn-secondary', text: 'Limpar', onclick: () => { esvaziar(id); desenharGrade(id); } }),
                el('button', { type: 'button', class: 'btn-secondary', text: 'Cancelar', onclick: fechar }), add])]);
        refazResumo();
    }

    /* ───────────── Ramais e Ligação ───────────── */
    const COR = { IP: '#e3b341', RECAL: '#56d364', BASE: '#56d364' };
    const novaLinhaRamal = t => ({ entidade: 'RAMAIS', texto: t, _textoOriginal: '', _textoEditado: t, _raw: null, pagina: '-' });

    function linhaRamal(r, remover) {
        const ajuste = (k, v) => { r._aj = Object.assign({}, r._aj, { [k]: v }); tr._sinc(); refazResumo(); };
        const texto = el('input', { type: 'text', class: 'mo-texto', 'aria-label': 'Texto do ramal', autocomplete: 'off', spellcheck: 'false' });
        texto.addEventListener('input', () => {                              // texto novo: quantidade, serviço, tipo, comprimento e CP-REDE voltam a sair dele; rede e corrosão ajustadas ficam
            r._textoEditado = texto.value;
            const { rede, ni } = r._aj || {}; r._aj = {};
            if (rede !== undefined) r._aj.rede = rede;
            if (ni !== undefined) r._aj.ni = ni;
            tr._sinc(); refazResumo();
        });
        const num = (k, rot) => { const i = el('input', { type: 'text', inputmode: 'decimal', class: 'mo-n', 'aria-label': rot, autocomplete: 'off' }); i.addEventListener('input', () => ajuste(k, i.value.replace(/[^\d.,]/g, '').replace(',', '.'))); return i; };
        const sel = (k, lista, rot) => { const s = el('select', { 'aria-label': rot }, opcoes(lista)); s.addEventListener('change', () => ajuste(k, s.value)); return s; };
        const chk = (k, rot) => { const c = el('input', { type: 'checkbox', 'aria-label': rot }); c.addEventListener('change', () => ajuste(k, c.checked)); return c; };
        const c = { q: num('q', 'Quantidade'), s: sel('s', D.SERVICOS, 'Serviço'), tipo: sel('tipo', D.TIPOS, 'Ramal'), rede: sel('rede', D.REDES, 'Cabo da rede'), m: num('m', 'Comprimento total em metros'), ni: chk('ni', 'Corrosão'), cp: chk('cp', 'CP-REDE') };
        const tag = el('span', { class: 'mo-tag' }), pag = r._raw && r._raw.pagina != null ? r._raw.pagina : (r.pagina != null ? r.pagina : '-');
        const td = n => el('td', {}, n);
        const tr = el('tr', {}, [td(tag), td(texto), td(c.q), td(c.s), td(c.tipo), td(c.rede), td(c.m), td(c.ni), td(c.cp), td(String(pag)),
            td(el('button', { type: 'button', class: 'mo-x', 'aria-label': 'Remover linha', text: '×', onclick: remover }))]);
        tr._sinc = () => {
            const x = D.ramalEfetivo(r, estado.corrosao), ramal = x.s === 'TROCAR' || x.s === 'REINST', foco = doc.activeElement;
            const por = (e, v) => { if (e !== foco && e.value !== String(v)) e.value = v; };
            por(texto, x.texto); por(c.q, x.q); por(c.s, x.s); por(c.tipo, x.tipo); por(c.rede, x.rede); por(c.m, x.m);
            c.m.placeholder = x.s === 'TROCAR' ? '20/15' : '';
            c.ni.checked = !!x.ni; c.cp.checked = !!x.cp;
            c.tipo.hidden = c.m.hidden = c.ni.hidden = c.cp.hidden = !ramal; c.rede.hidden = !ramal && x.s !== 'IP';
            tag.textContent = x.s === 'IP' ? 'IP' : x.s === 'RECAL' || x.s === 'BASE' ? 'APOIO' : (r.entidade || 'RAMAIS');
            tag.style.color = tag.style.borderColor = COR[x.s] || (x.s ? '#79b8ff' : '#8b98a5');
        };
        tr._sinc();
        return tr;
    }

    function linhaLigacao(l, remover) {
        const muda = (k, v) => { l[k] = v; if (k === 'f') { l.cabo = v === 'TRI' ? '' : 'MAC'; l.m = v === 'TRI' ? '20' : '25'; cabos(); } sinc(); refazResumo(); };
        const num = (k, rot) => { const i = el('input', { type: 'text', inputmode: 'decimal', class: 'mo-n', 'aria-label': rot, value: l[k], autocomplete: 'off' }); i.addEventListener('input', () => muda(k, i.value)); return i; };
        const f = el('select', { 'aria-label': 'Ligação', onchange: () => muda('f', f.value) }, opcoes([['MONO', 'Monofásica'], ['TRI', 'Trifásica']]));
        const cabo = el('select', { 'aria-label': 'Cabo', onchange: () => muda('cabo', cabo.value) }), cabos = () => cabo.replaceChildren(...opcoes(D.CABOS_LIGACAO.filter(x => x[2] === l.f)));
        const kva = num('kva', 'Carga em kVA'), m = num('m', 'Metros por ligação'), ni = el('input', { type: 'checkbox', 'aria-label': 'Corrosão', checked: !!l.ni, onchange: () => muda('ni', ni.checked) }), at = el('span', { class: 'mo-at', style: 'margin:0' });
        const sinc = () => { f.value = l.f; cabo.value = l.cabo; kva.hidden = l.f !== 'TRI'; if (m !== doc.activeElement) m.value = l.m; at.textContent = D.textoLigacao(l); };
        cabos(); sinc();
        const td = n => el('td', {}, n);
        return el('tr', {}, [td(num('q', 'Quantidade')), td(f), td(kva), td(cabo), td(m), td(ni), td(at), td(el('button', { type: 'button', class: 'mo-x', 'aria-label': 'Remover linha', text: '×', onclick: remover }))]);
    }

    function desenharRamais() {
        const lista = ['Ramais', 'Ligação'], qual = aba.ramais = lista.includes(aba.ramais) ? aba.ramais : 'Ramais', eR = qual === 'Ramais', saida = quadroSaida();
        const calcular = () => (eR ? D.calcularRamais(ramais().map(r => D.ramalEfetivo(r, estado.corrosao))) : D.calcularLigacoes(estado.ligacoes));
        const tbody = el('tbody'), origem = eR ? 'RAMAIS (GERADO)' : 'LIGAÇÃO (GERADO)';
        const add = el('button', { type: 'button', class: 'btn-primary', text: 'Adicionar à tabela Outros', onclick: () => {
            const itens = D.itensDe(calcular());
            if (!itens.length) return;
            const ja = host.gerados(origem);
            if (ja && !raiz.confirm(`A tabela Outros já tem ${ja} linha(s) geradas por esta aba. Substituir pelas de agora?`)) return;
            host.adicionar([{ origem, itens }], true);
            fechar();
        } });
        refazResumo = () => { const r = calcular(); saida.mostrar(D.itensDe(r), r.avisos); add.disabled = !D.itensDe(r).length; if (host) host.aoMudar(); };
        const cheia = () => {
            const dados = eR ? ramais() : estado.ligacoes;
            tbody.replaceChildren(...dados.map(x => (eR ? linhaRamal : linhaLigacao)(x, () => { const i = dados.indexOf(x); if (i >= 0) dados.splice(i, 1); cheia(); })));
            if (!dados.length) tbody.append(el('tr', {}, el('td', { colspan: '11', style: 'text-align:center;color:#9ba6b2;padding:20px', text: eR ? 'Nenhum ramal. Use Colar, Ctrl+V ou + Linha.' : 'Nenhuma ligação. Use + Linha.' })));
            refazResumo();
        };
        const incluir = texto => {
            const novas = D.textosColados(texto);
            novas.forEach(t => ramais().push(novaLinhaRamal(t)));
            cheia();
            if (novas.length) host.avisar(`${novas.length} linha(s) incluídas.`);
            return novas.length;
        };
        const maisLinha = el('button', { type: 'button', class: 'btn-secondary', text: '+ Linha', onclick: () => {
            if (eR) ramais().push(novaLinhaRamal('')); else estado.ligacoes.push({ q: '1', f: 'MONO', kva: '', cabo: 'MAC', m: '25', ni: estado.corrosao });
            cheia();
            const c = tbody.lastElementChild.querySelector('input'); if (c) c.focus();
        } });
        const caixa = el('textarea', { 'aria-label': 'Lista de ramais, um por linha', placeholder: 'TROCAR 2 RS M AC [45m]' });
        const painel = el('div', { class: 'mo-colar', hidden: true }, [el('span', { text: 'Cole a lista de ramais, um por linha' }), caixa, el('div', { class: 'mo-pe' }, [
            el('button', { type: 'button', class: 'btn-secondary', text: 'Fechar', onclick: () => { painel.hidden = true; caixa.value = ''; } }),
            el('button', { type: 'button', class: 'btn-secondary', text: 'Incluir linhas', onclick: () => { if (incluir(caixa.value)) { painel.hidden = true; caixa.value = ''; } } })])]);
        const copiar = el('button', { type: 'button', class: 'btn-secondary', text: 'Copiar tabela', onclick: () => {
            const t = ramais().map(r => D.ramalEfetivo(r).texto.trim()).filter(Boolean).join('\n');
            if (!t) return;
            raiz.navigator.clipboard.writeText(t).then(() => { copiar.textContent = 'Copiado'; setTimeout(() => { copiar.textContent = 'Copiar tabela'; }, 1800); }).catch(() => host.avisar('Não foi possível copiar.'));
        } });
        const colar = el('button', { type: 'button', class: 'btn-secondary', text: 'Colar', onclick: () => {
            painel.hidden = false; caixa.focus();
            try { raiz.navigator.clipboard.readText().then(t => { if (t.trim() && !caixa.value) caixa.value = t; }).catch(() => { /* sem permissão: a pessoa cola na caixa */ }); } catch (e) { /* idem */ }
        } });
        const marca = v => { estado.corrosao = v; if (eR) ramais().forEach(r => { if (r._aj) delete r._aj.ni; }); else estado.ligacoes.forEach(l => { l.ni = v; }); cheia(); };
        const radio = (v, n) => el('label', {}, [el('input', { type: 'radio', name: 'mo-corrosao', checked: estado.corrosao === v, onchange: () => marca(v) }), ' ' + n]);
        const cols = eR ? ['Tipo', 'Texto', 'Qtd.', 'Serviço', 'Ramal', 'Cabo da rede', 'Comp. (m)', 'Corrosão', 'CP-REDE', 'Pág.', ''] : ['Qtd.', 'Ligação', 'Carga kVA', 'Cabo', 'Metros', 'Corrosão', 'O que lança', ''];
        const corpo = el('div', { class: 'mo-corpo' }, el('table', {}, [el('thead', {}, el('tr', {}, cols.map(t => el('th', { scope: 'col', text: t })))), tbody]));
        const caixaToda = [topo('Ramais', eR ? 'Linhas do leitor de desenho. O texto é editável, e dá para colar uma lista (botão Colar ou Ctrl+V). O comprimento é o total da linha e vem do texto, como [65m]; sem ele, valem 20 m instalando e 15 m retirando por ramal.'
            : 'Ligações novas. Na trifásica, a carga escolhe a bitola do cabo; se preferir, escolha o cabo direto. Lança a ligação, os metros de cabo e os metros de mão de obra do ramal.'), abas(lista, qual, n => { aba.ramais = n; desenharRamais(); tela.querySelector('[aria-selected=true]').focus(); }),
            el('div', { class: 'mo-linha' }, [el('b', { text: 'Área de corrosão:' }), radio(true, 'Sim'), radio(false, 'Não'), el('span', { style: 'color:#9ba6b2', text: 'Vale para todas as linhas; dá para mudar só uma na coluna Corrosão.' })]),
            el('div', { class: 'mo-linha' }, eR ? [copiar, colar, maisLinha] : [maisLinha]), eR ? painel : null, corpo, saida.no,
            el('div', { class: 'mo-pe' }, [el('button', { type: 'button', class: 'btn-secondary', text: 'Cancelar', onclick: fechar }), add])];
        montar(true, caixaToda);
        if (eR) tela.firstElementChild.addEventListener('paste', e => {        // várias linhas coladas fora da caixa do Colar viram linhas da tabela
            if (e.target === caixa) return;
            const t = e.clipboardData ? e.clipboardData.getData('text') : '';
            if (D.textosColados(t).length < 2) return;
            e.preventDefault(); incluir(t);
        });
        cheia();
    }

    /* ───────────── entrada ───────────── */
    /** Abre o modal; false = este projeto não usa estes modais. */
    function abrir(id) {
        if (!host || !ativo()) return false;
        moldura(); atual = id;
        if (id === 'ramais') desenharRamais(); else desenharGrade(id);
        tela.classList.remove('hidden');
        const f = tela.querySelector('.mo-corpo input:not(:disabled), .mo-x'); if (f) f.focus();
        return true;
    }
    /** Os botões Apoios e Linha viva só aparecem no projeto que tem estes ativos. */
    function atualizar() { const on = ativo(); ['btn-apoios', 'btn-linha-viva'].forEach(i => { const b = doc.getElementById(i); if (b) b.hidden = !on; }); }

    const copia = x => JSON.parse(JSON.stringify(x));
    raiz.ModaisObra = {
        iniciar(h) { host = h; atualizar(); raiz.addEventListener('storage', e => { if (e.key === 'projeto_selecionado') atualizar(); }); raiz.addEventListener('focus', atualizar); }, abrir, atualizar, fechar,
        /** TASK-349: antes de montar o orçamento, avisa se as alças e os rabichos do retensionamento ainda não foram lançados. true = pode montar. */
        conferirRetensionamento() {
            if (!temPre('conexoes') || !ativo()) return true;
            const n = PREENCHE.conexoes(host.obra()).faltaRetens;
            if (!n || raiz.confirm(`Faltam ${n} alça(s) ou rabicho(s) do retensionamento em Demais Ativos.\n\nOK = montar o orçamento mesmo assim\nCancelar = abrir o modal Conexões para preencher`)) return true;
            abrir('conexoes'); return false;
        },
        estado: () => copia(estado),
        preenchidos: () => Object.values(estado.grade).reduce((s, g) => s + Object.keys(g).length, 0) + estado.ligacoes.length,
        restaurar(e) { const v = copia(e || {}); estado.grade = v.grade || {}; estado.pre = v.pre && !Object.values(v.pre).some(x => x && typeof x.v === 'string') ? v.pre : {}; avisosPre = {}; modoPre = {}; estado.ligacoes = v.ligacoes || []; estado.corrosao = !!v.corrosao; if (tela && !tela.classList.contains('hidden') && atual) abrir(atual); }
    };
})(typeof window !== 'undefined' ? window : globalThis);
