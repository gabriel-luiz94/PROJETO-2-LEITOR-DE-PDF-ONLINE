/*
 * dwg_worker.js (TASK-258) — Web Worker: converte DWG em DXF com GNU LibreDWG (WebAssembly), sem internet e sem chave.
 * Mensagem de entrada: { dwg: ArrayBuffer }. Saída: { dxf: Uint8Array } | { erro } | { inicioFalhou, erro } (o motor não carregou: o chamador usa a reserva).
 * O motor (static/vendor/libredwg/, GPL-3.0-or-later) é carregado só quando se converte um DWG.
 */
/* global createModule */
importScripts('/static/vendor/libredwg/libredwg-web.js');

let motor = null;
async function carregarMotor() {
    if (motor) return motor;
    const resp = await fetch('/static/vendor/libredwg/libredwg-web.wasm.gz');
    if (!resp.ok) throw new Error('Não consegui baixar o conversor DWG (HTTP ' + resp.status + ').');
    const bruto = await new Response(resp.body.pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
    motor = await createModule({ wasmBinary: bruto, locateFile: nome => nome, print() {}, printErr() {} });
    return motor;
}

self.onmessage = async ({ data: { dwg } }) => {
    let conversor;
    try { conversor = await carregarMotor(); }
    catch (e) { self.postMessage({ inicioFalhou: true, erro: (e && e.message) || String(e) }); return; }
    try {
        conversor.FS.writeFile('/entrada.dwg', new Uint8Array(dwg), { canOwn: true });
        const codigo = conversor.dwg_write_dxf('/entrada.dwg', '/saida.dxf');
        if (codigo !== 0) throw new Error('O conversor não conseguiu ler este DWG (código ' + codigo + ').');
        const dxf = conversor.FS.readFile('/saida.dxf');
        if (!dxf.length) throw new Error('O conversor não gerou um DXF.');
        try { conversor.FS.unlink('/entrada.dwg'); conversor.FS.unlink('/saida.dxf'); } catch (e) { /* limpeza: sem efeito no resultado */ }
        self.postMessage({ dxf }, [dxf.buffer]);
    } catch (e) { self.postMessage({ erro: (e && e.message) || String(e) }); }
};
