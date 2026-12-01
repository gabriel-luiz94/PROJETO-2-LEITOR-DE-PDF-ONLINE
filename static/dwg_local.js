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
        if (!versaoDoCabecalho(bytes)) throw falha('O arquivo não tem um cabeçalho DWG válido.', false);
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

    const api = { converter, suportado, ehDwg, versaoDoCabecalho, preparar, explicar };
    if (typeof module !== 'undefined' && module.exports) module.exports = api;
    raiz.DwgLocal = api;
})(typeof window !== 'undefined' ? window : globalThis);
