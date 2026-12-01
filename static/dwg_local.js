/*
 * dwg_local.js (TASK-258) — converte DWG em DXF NO NAVEGADOR (LibreDWG/WebAssembly num Web Worker): sem internet, sem chave, o desenho não sai do computador.
 * O DXF gerado segue pelo caminho de sempre (/upload como .dxf). Se o conversor local não puder rodar (navegador sem Worker/WebAssembly, motor que não
 * carrega), `converter` lança um erro com `indisponivel = true` e quem chama usa a reserva (CloudConvert). Erro de leitura do DWG em si NÃO é "indisponível".
 */
(function (raiz) {
    'use strict';
    const TEMPO_MAXIMO_MS = 180000;

    const ehDwg = nome => /\.dwg$/i.test(String(nome || ''));

    /** O navegador sabe rodar o conversor local? */
    function suportado() {
        return typeof raiz.Worker === 'function' && typeof raiz.WebAssembly === 'object' && typeof raiz.DecompressionStream === 'function';
    }

    /** Versão do DWG pelo cabeçalho («AC1032» = 2018); null se não for DWG. */
    function versaoDoCabecalho(bytes) {
        const b = bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes;
        let t = '';
        for (let i = 0; i < 6 && i < b.length; i++) t += String.fromCharCode(b[i]);
        return /^AC10\d\d$/.test(t) ? t : null;
    }

    /**
     * Mesmo cuidado do CADSuite: o texto do DXF convertido precisa decodificar SEM perda. DWG 2007+ (AC1021+) sai em UTF-8; os anteriores, na página de código
     * declarada em $DWGCODEPAGE (ANSI_1252, ANSI_1251, ANSI_932…). Decodificação estrita: byte inválido = erro (em vez de letras trocadas em silêncio, «Instalação» → «InstalaÃ§Ã£o»).
     * Devolve { versao, legacy, codepage } ou lança Error com `acentuacao = true`.
     */
    function conferirTexto(bytes) {
        const b = bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes;
        const inicio = new TextDecoder('windows-1252').decode(b.subarray(0, 65536));
        const versao = Number((inicio.match(/\$ACADVER\s+1\s+AC(\d+)/) || [])[1]);
        const erro = msg => { const e = new Error(msg); e.acentuacao = true; return e; };
        if (!Number.isInteger(versao)) throw erro('O DXF convertido não informa a versão do desenho.');
        try {
            if (versao >= 1021) { new TextDecoder('utf-8', { fatal: true }).decode(b); return { versao, legacy: false, codepage: 'UTF-8' }; }
            const decl = ((inicio.match(/\$DWGCODEPAGE\s+3\s+([^\r\n]+)/) || [])[1] || '').trim().toUpperCase();
            const sistemas = { ANSI_932: 'shift_jis', ANSI_936: 'gbk', ANSI_949: 'euc-kr', ANSI_950: 'big5', ANSI_874: 'windows-874' };
            const familia = (decl.match(/^ANSI_(125[0-8])$/) || [])[1];
            new TextDecoder(familia ? 'windows-' + familia : (sistemas[decl] || 'utf-8'), { fatal: true }).decode(b);
            return { versao, legacy: true, codepage: decl || 'UTF-8' };
        } catch (e) {
            if (e.acentuacao) throw e;
            throw erro('Os acentos do desenho não puderam ser decodificados com segurança (página de código do DXF convertido).');
        }
    }

    /** O que o arquivo realmente é, pelos primeiros bytes: dwg | dxf | zip | pdf | html | vazio | desconhecido (+ `versao` do DWG e `amostra` legível). */
    function identificar(bytes) {
        const b = bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes;
        if (!b || !b.length) return { tipo: 'vazio', amostra: '' };
        let t = '';
        for (let i = 0; i < 24 && i < b.length; i++) t += b[i] >= 32 && b[i] < 127 ? String.fromCharCode(b[i]) : '·';
        const versao = versaoDoCabecalho(b);
        if (versao) return { tipo: 'dwg', versao, amostra: t };
        if (/^PK/.test(t)) return { tipo: 'zip', amostra: t };
        if (/^%PDF/.test(t)) return { tipo: 'pdf', amostra: t };
        if (/^\s*<(!doctype|html)/i.test(t)) return { tipo: 'html', amostra: t };
        const inicio = new TextDecoder('latin1').decode(b.subarray(0, 256)).replace(/\r/g, '');
        if (/^\s*0\nSECTION\n/.test(inicio) || /^\s*999\n/.test(inicio)) return { tipo: 'dxf', amostra: t };
        return { tipo: 'desconhecido', amostra: t };
    }
    const MOTIVO = { zip: 'parece um arquivo compactado (.zip): extraia o DWG antes', pdf: 'é um PDF com a extensão .dwg', html: 'é uma página da web (o download falhou?)', vazio: 'está vazio', desconhecido: 'não é um DWG reconhecido (pode estar corrompido ou ser de outro programa)' };

    function falha(msg, indisponivel) { const e = new Error(msg); if (indisponivel) e.indisponivel = true; return e; }

    /**
     * @param arquivo File (.dwg)
     * @param opcoes { sinal?: AbortSignal, aoIniciar?: () => void }
     * @returns Promise<File> o DXF (nome do DWG com .dxf)
     */
    async function converter(arquivo, opcoes) {
        const op = opcoes || {};
        if (!suportado()) throw falha('Este navegador não oferece o conversor DWG local.', true);
        const bytes = await arquivo.arrayBuffer();
        const id = identificar(bytes);
        if (id.tipo === 'dxf') {                                               // «.dwg» que na verdade é DXF (texto): não há o que converter
            return new File([bytes], String(arquivo.name).replace(/\.dwg$/i, '') + '.dxf', { type: 'application/dxf' });
        }
        if (id.tipo !== 'dwg') {
            throw falha('O arquivo não tem um cabeçalho DWG válido: ' + (MOTIVO[id.tipo] || MOTIVO.desconhecido) + ' (' + bytes.byteLength + ' bytes' + (id.amostra ? '; começa com «' + id.amostra + '»' : '') + ').', false);
        }
        if (op.aoIniciar) op.aoIniciar();
        const dxf = await new Promise((resolve, reject) => {
            let worker;
            const fim = (fn, v) => { clearTimeout(tempo); if (op.sinal) op.sinal.removeEventListener('abort', cancelar); try { worker && worker.terminate(); } catch (e) { /* já encerrado */ } fn(v); };
            const cancelar = () => fim(reject, falha('Conversão cancelada.', false));
            const tempo = setTimeout(() => fim(reject, falha('A conversão do DWG excedeu o tempo (' + TEMPO_MAXIMO_MS / 1000 + ' s).', false)), TEMPO_MAXIMO_MS);
            try { worker = new raiz.Worker('/static/dwg_worker.js'); } catch (e) { fim(reject, falha('Não foi possível iniciar o conversor DWG local.', true)); return; }
            if (op.sinal) { if (op.sinal.aborted) { cancelar(); return; } op.sinal.addEventListener('abort', cancelar, { once: true }); }
            worker.onmessage = ({ data }) => {
                if (data.inicioFalhou) fim(reject, falha('O conversor DWG local não iniciou: ' + data.erro, true));
                else if (data.erro) fim(reject, falha(data.erro, false));
                else fim(resolve, data.dxf);
            };
            worker.onerror = e => { if (e && e.preventDefault) e.preventDefault(); fim(reject, falha('O conversor DWG local falhou ao carregar.', true)); };
            worker.postMessage({ dwg: bytes }, [bytes]);
        });
        conferirTexto(dxf);                                                    // acentuação trocada em silêncio estragaria o leitor: erro (cai na reserva)
        return new File([dxf], String(arquivo.name).replace(/\.dwg$/i, '') + '.dxf', { type: 'application/dxf' });
    }

    /**
     * Para quem vai enviar o arquivo ao /upload: DWG → tenta o DXF local; qualquer outro arquivo passa direto.
     * Devolve { arquivo, convertido, erroLocal }. Se o conversor local falhar, `arquivo` continua sendo o DWG (o servidor tenta a reserva, CloudConvert)
     * e `erroLocal` guarda o motivo para a mensagem final.
     */
    async function preparar(arquivo, informar) {
        if (!ehDwg(arquivo && arquivo.name)) return { arquivo, convertido: false, erroLocal: null };
        try {
            const dxf = await converter(arquivo, { aoIniciar: () => { if (informar) informar('Convertendo o DWG neste computador…'); } });
            return { arquivo: dxf, convertido: true, erroLocal: null };
        } catch (e) { return { arquivo, convertido: false, erroLocal: (e && e.message) || String(e) }; }
    }
    /** Junta o motivo da falha local ao erro do servidor (a reserva): o usuário vê as duas causas. */
    function explicar(erroLocal, erroServidor) {
        return erroLocal ? 'O conversor DWG local falhou (' + erroLocal + ') e a reserva também: ' + erroServidor : erroServidor;
    }

    const api = { converter, suportado, ehDwg, versaoDoCabecalho, conferirTexto, identificar, preparar, explicar };
    if (typeof module !== 'undefined' && module.exports) module.exports = api;
    raiz.DwgLocal = api;
})(typeof window !== 'undefined' ? window : globalThis);
