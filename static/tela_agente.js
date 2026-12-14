/**
 * static/tela_agente.js (TASK-324) — liga a obra aberta no Resumo ao agente (Claude pelo «Conectar IA»).
 * Só no OrçaCore instalado: a cada 2 s publica as linhas de Cabos e Demais Ativos (se mudaram) e aplica as alterações que o agente fez
 * na obra `tela` (um passo de Ctrl+Z). Não grava a obra: só o «Salvar» grava, como sempre. Qualquer falha aqui é silenciosa.
 */
(function () {
    'use strict';
    if (window.top !== window || new URLSearchParams(location.search).has('janela_transferida')) return;
    const INTERVALO = 1000, REENVIO = 15000;
    let assinatura = '', ultimoEnvio = 0, ocupado = false;

    async function req(url, opcoes) {
        const r = await fetch(url, Object.assign({ credentials: 'same-origin', headers: { 'Content-Type': 'application/json' } }, opcoes || {}));
        if (!r.ok) throw new Error('HTTP ' + r.status);
        return r.json();
    }
    function host() { return window.VinculacaoHost && typeof window.VinculacaoHost.instantaneo === 'function' ? window.VinculacaoHost : null; }
    function contexto() {
        const p = window.GridRProjeto || {};
        let nome = '', sap = {};
        try { nome = (p.nome && p.nome()) || ''; } catch (e) { /* sem projeto aberto */ }
        try { sap = (p.sap && p.sap()) || {}; } catch (e) { /* idem */ }
        return { projeto: localStorage.getItem('projeto_selecionado_codigo') || '', nome, sap };
    }
    function aviso(texto) {
        if (typeof window.showToast === 'function') { try { window.showToast(texto, 'success'); return; } catch (e) { /* segue */ } }
        const d = document.createElement('div');
        d.textContent = texto;
        d.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:99999;background:#1f6f43;color:#fff;padding:10px 14px;border-radius:8px;font:13px sans-serif;box-shadow:0 2px 8px rgba(0,0,0,.3)';
        document.body.appendChild(d);
        setTimeout(() => d.remove(), 4000);
    }
    async function publicar(forcar) {
        const h = host();
        if (!h) return;
        const dados = h.instantaneo(), ctx = contexto();
        const sig = JSON.stringify([ctx, dados]);
        if (!forcar && sig === assinatura && Date.now() - ultimoEnvio < REENVIO) return;
        await req('/api/tela/obra', { method: 'POST', body: JSON.stringify(Object.assign(ctx, { dados })) });
        assinatura = sig; ultimoEnvio = Date.now();
    }
    async function ciclo() {
        if (ocupado || document.hidden && Date.now() - ultimoEnvio < REENVIO) return;
        ocupado = true;
        try {
            const r = await req('/api/tela/pendente');
            const p = r && r.pendente;
            if (p && host()) {
                let ok = false, mudou = false;
                try { mudou = host().aplicarInstantaneo(p.dados); ok = true; } catch (e) { console.error('Agente: falha ao aplicar a alteração.', e); }
                await req('/api/tela/pendente/' + encodeURIComponent(p.id) + '/aplicado', { method: 'POST', body: JSON.stringify({ ok }) });
                if (mudou) aviso('Alteração do agente aplicada na obra (Ctrl+Z desfaz).');
                await publicar(true);
            } else {
                await publicar(false);
            }
        } catch (e) { /* servidor fora ou sem login: tenta de novo no próximo ciclo */ }
        finally { ocupado = false; }
    }
    async function iniciar() {
        try {
            const r = await req('/api/tela/ativo');
            if (!r || !r.sincronizar) return;
        } catch (e) { return; }
        ciclo();
        setInterval(ciclo, INTERVALO);
    }
    if (document.readyState === 'complete') iniciar(); else window.addEventListener('load', iniciar);
})();
