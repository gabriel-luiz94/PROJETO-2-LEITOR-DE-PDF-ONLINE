/**
 * conectar_ia.js — TASK-317: botão «Conectar IA» na tela inicial.
 * Liga o servidor MCP do OrçaCore + o caminho até a internet e mostra a URL para colar no conector do claude.ai.
 * TASK-328: três modos à escolha (Cloudflare, ngrok, ponte pelo OrçaCore online), proxy e «ligar ao abrir».
 */
(function () {
    const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    let timer = null;
    let ultimo = '';

    function modal() {
        let m = document.getElementById('modal-conectar-ia');
        if (m) return m;
        m = document.createElement('div');
        m.id = 'modal-conectar-ia';
        m.className = 'modal-overlay';
        m.style.cssText = 'display:none; position:fixed; inset:0; background:rgba(0,0,0,0.6); z-index:1000; align-items:center; justify-content:center;';
        m.innerHTML = `
          <div style="background:#161b22; border:1px solid #30363d; border-radius:10px; width:min(720px,94vw); max-height:88vh; overflow:auto; padding:20px; color:#e6edf3;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
              <h3 style="margin:0;">Conectar IA</h3>
              <button class="btn-secondary" style="padding:6px 14px; font-size:0.85rem;" id="conectar-ia-fechar">Fechar</button>
            </div>
            <div id="conectar-ia-corpo" style="font-size:0.9rem; color:#c9d1d9;">Carregando…</div>
          </div>`;
        const fechar = () => { m.style.display = 'none'; if (timer) { clearInterval(timer); timer = null; } };
        m.addEventListener('click', e => { if (e.target === m) fechar(); });
        m.querySelector('#conectar-ia-fechar').onclick = fechar;
        document.body.appendChild(m);
        return m;
    }

    async function api(caminho, corpo) {
        const r = await fetch('/api/conectar-ia' + caminho, corpo === undefined ? {} : {
            method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(corpo) });
        const j = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(j.detail || ('erro ' + r.status));
        return j;
    }

    function linhaCopiar(rotulo, valor, destaque) {
        return `<div style="margin:8px 0;"><div style="font-size:0.8rem; color:#8b949e;">${esc(rotulo)}</div>
          <div style="display:flex; gap:6px; align-items:center;">
            <code style="flex:1; background:#0d1117; padding:6px 8px; border-radius:4px; font-size:0.8rem; overflow-x:auto; white-space:nowrap; ${destaque ? 'border:1px solid #3fb950;' : ''}">${esc(valor)}</code>
            <button class="btn-secondary" style="padding:4px 10px; font-size:0.78rem;" data-copiar="${esc(valor)}">Copiar</button>
          </div></div>`;
    }

    function desenhar(d) {
        ultimo = JSON.stringify(d);
        const corpo = document.getElementById('conectar-ia-corpo');
        if (!d.disponivel) { corpo.innerHTML = `<p>${esc(d.motivo || 'Indisponível.')}</p>`; return; }
        const projeto = d.projeto || localStorage.getItem('projeto_selecionado_codigo') || '';
        const cor = { ligado: '#3fb950', ligando: '#d29922', erro: '#f85149' }[d.estado] || '#8b949e';
        const nome = { ligado: 'Conectado', ligando: 'Ligando…', erro: 'Erro', desligado: 'Desligado' }[d.estado] || d.estado;
        let h = `<p style="margin-top:0;">Deixa o Claude (claude.ai na web, no celular ou no app) usar este OrçaCore: listar e abrir obras, validar, calcular,
                 comparar com a ICP e, com a escrita ligada, alterar linhas. Funciona enquanto este programa estiver aberto.</p>
                 <div style="display:flex; gap:10px; align-items:center; margin:10px 0;"><b>Situação:</b>
                 <span style="color:${cor}; font-weight:bold;">${esc(nome)}</span>
                 ${d.email ? `<span style="color:#8b949e; font-size:0.82rem;">como ${esc(d.email)}${d.projeto ? ' · projeto ' + esc(d.projeto) : ''}</span>` : ''}</div>`;
        if (d.mensagem) h += `<div style="font-size:0.85rem; color:${d.estado === 'erro' ? '#f85149' : '#8b949e'}; margin-bottom:8px;">${esc(d.mensagem)}</div>`;
        const c = d.config || {};
        const modo = c.modo || 'cloudflare';
        const inp = (id, val, ph, larg) => `<input id="${id}" value="${esc(val || '')}" placeholder="${esc(ph || '')}" style="width:${larg || '100%'}; padding:4px; background:#0d1117; color:#e6edf3; border:1px solid #30363d; border-radius:4px;">`;
        if (d.estado === 'desligado' || d.estado === 'erro') {
            h += `<div style="margin:10px 0;"><b>Como conectar</b>
                    <label style="display:block; margin:4px 0;"><input type="radio" name="conectar-ia-modo" value="cloudflare" ${modo === 'cloudflare' ? 'checked' : ''}>
                      <b>Cloudflare (teste)</b> — grátis, sem cadastro. O endereço <b>muda</b> cada vez que liga. Em rede com proxy da empresa costuma não funcionar.</label>
                    <label style="display:block; margin:4px 0;"><input type="radio" name="conectar-ia-modo" value="ngrok" ${modo === 'ngrok' ? 'checked' : ''}>
                      <b>ngrok</b> — endereço <b>fixo</b> e grátis (conta no ngrok). Sai pelo proxy da empresa.</label>
                    <label style="display:block; margin:4px 0;"><input type="radio" name="conectar-ia-modo" value="ponte" ${modo === 'ponte' ? 'checked' : ''}>
                      <b>Ponte pelo OrçaCore online</b> — endereço <b>fixo</b>, sem outra conta. Funciona atrás de qualquer proxy; a 1ª chamada pode demorar enquanto o online acorda.</label>
                  </div>
                  <div id="conectar-ia-op-ngrok" style="display:${modo === 'ngrok' ? 'block' : 'none'}; margin:6px 0 6px 20px;">
                    <div style="font-size:0.8rem; color:#8b949e;">1. Crie uma conta grátis no ngrok (uma vez). 2. Copie o <b>Authtoken</b> e cole abaixo. Pronto: o OrçaCore
                      ${d.ngrok ? 'usa o ngrok deste computador' : 'baixa o ngrok sozinho na primeira vez'} e usa o <b>domínio fixo da sua conta</b>.</div>
                    <div style="margin:6px 0;"><a href="https://dashboard.ngrok.com/signup" target="_blank" rel="noopener" class="btn-secondary" style="padding:4px 10px; font-size:0.78rem; text-decoration:none;">Criar conta</a>
                      <a href="https://dashboard.ngrok.com/get-started/your-authtoken" target="_blank" rel="noopener" class="btn-secondary" style="padding:4px 10px; font-size:0.78rem; text-decoration:none;">Abrir o painel do ngrok (Authtoken)</a></div>
                    <label style="display:block; margin:4px 0;">Authtoken ${inp('conectar-ia-ngrok-token', c.ngrok_token, 'cole o authtoken')}</label>
                    <label style="display:block; margin:4px 0;">Domínio <span style="color:#8b949e;">(opcional — em branco usa o da sua conta)</span> ${inp('conectar-ia-ngrok-dominio', c.ngrok_dominio, 'automático')}</label>
                  </div>
                  <div id="conectar-ia-op-ponte" style="display:${modo === 'ponte' ? 'block' : 'none'}; margin:6px 0 6px 20px;">
                    <label style="display:block; margin:4px 0;">Endereço do OrçaCore online ${inp('conectar-ia-ponte-url', c.ponte_url, 'https://… (o mesmo que você abre no navegador)')}</label>
                  </div>
                  <label style="display:block; margin:6px 0;">Proxy (opcional; em branco = o do sistema) ${inp('conectar-ia-proxy', c.proxy, 'http://proxy.empresa:8080')}</label>
                  <div style="display:flex; gap:12px; flex-wrap:wrap; align-items:center; margin:10px 0;">
                    <label>Projeto padrão ${inp('conectar-ia-projeto', projeto, '', '80px')}</label>
                    <label><input type="checkbox" id="conectar-ia-escrita" ${c.escrita === false ? '' : 'checked'}> Permitir que a IA altere obras</label>
                    <label><input type="checkbox" id="conectar-ia-nova"> Gerar chave nova</label>
                    <label><input type="checkbox" id="conectar-ia-auto" ${c.ligar_ao_abrir ? 'checked' : ''}> Ligar ao abrir o OrçaCore</label>
                  </div>
                  <button class="btn-primary" id="conectar-ia-ligar" style="padding:6px 16px;">Ligar</button>
                  ${d.cloudflared ? '' : '<div style="font-size:0.78rem; color:#8b949e; margin-top:6px;">No modo Cloudflare, na primeira vez o OrçaCore baixa o cloudflared (programa oficial da Cloudflare, ~50 MB).</div>'}`;
        } else {
            if (d.url_conector) h += linhaCopiar('URL para o conector do claude.ai', d.url_conector, true);
            h += `<button class="btn-secondary btn-danger" id="conectar-ia-desligar" style="padding:6px 16px; margin-top:6px;">Desligar</button>`;
        }
        const aviso = { cloudflare: 'Modo Cloudflare: o endereço muda cada vez que você liga. Quando mudar, troque a URL no conector.',
                        ngrok: 'Modo ngrok: o endereço é fixo. Configure o conector uma vez só.',
                        ponte: 'Modo ponte: o endereço é fixo. Configure o conector uma vez só.' }[d.modo || modo];
        h += `<p style="margin-bottom:4px; margin-top:14px;"><b>No claude.ai:</b></p>
              <ol style="margin-top:0; padding-left:20px; line-height:1.6;">
                <li>Abra <b>Customize → Connectors → Add custom connector</b>.</li>
                <li>Dê um nome (ex.: OrçaCore), cole a URL acima e deixe <b>sem login</b>. Salve.</li>
                <li>Numa conversa, ligue o conector e peça, por exemplo: "liste minhas obras do ${esc(projeto || '081')}".</li>
              </ol>
              <p style="font-size:0.8rem; color:#d29922;">Quem tiver esta URL usa o OrçaCore como você. Não compartilhe. Se vazar, desligue e ligue com "Gerar chave nova".</p>
              <p style="font-size:0.8rem; color:#8b949e;">${esc(aviso)}</p>`;
        corpo.innerHTML = h;
        corpo.querySelectorAll('input[name="conectar-ia-modo"]').forEach(r => r.onchange = () => {
            const v = corpo.querySelector('input[name="conectar-ia-modo"]:checked').value;
            document.getElementById('conectar-ia-op-ngrok').style.display = v === 'ngrok' ? 'block' : 'none';
            document.getElementById('conectar-ia-op-ponte').style.display = v === 'ponte' ? 'block' : 'none';
        });
        corpo.querySelectorAll('[data-copiar]').forEach(b => b.onclick = () => {
            navigator.clipboard && navigator.clipboard.writeText(b.dataset.copiar); b.textContent = 'Copiado';
        });
        const bl = document.getElementById('conectar-ia-ligar');
        if (bl) bl.onclick = async () => {
            bl.disabled = true; bl.textContent = 'Ligando… (pode levar até 1 minuto)';
            try {
                desenhar(await api('/ligar', {
                    projeto: document.getElementById('conectar-ia-projeto').value.trim(),
                    escrita: document.getElementById('conectar-ia-escrita').checked,
                    nova_chave: document.getElementById('conectar-ia-nova').checked,
                    modo: (corpo.querySelector('input[name="conectar-ia-modo"]:checked') || {}).value || 'cloudflare',
                    proxy: document.getElementById('conectar-ia-proxy').value.trim(),
                    ngrok_token: document.getElementById('conectar-ia-ngrok-token').value.trim(),
                    ngrok_dominio: document.getElementById('conectar-ia-ngrok-dominio').value.trim(),
                    ponte_url: document.getElementById('conectar-ia-ponte-url').value.trim(),
                    ligar_ao_abrir: document.getElementById('conectar-ia-auto').checked }));
            } catch (e) { alert('Não foi possível ligar: ' + e.message); bl.disabled = false; bl.textContent = 'Ligar'; }
        };
        const bd = document.getElementById('conectar-ia-desligar');
        if (bd) bd.onclick = async () => { bd.disabled = true; try { desenhar(await api('/desligar', {})); } catch (e) { alert(e.message); } };
    }

    async function carregar() {
        try { desenhar(await api('')); }
        catch (e) { document.getElementById('conectar-ia-corpo').textContent = 'Não foi possível consultar: ' + e.message; }
    }

    window.abrirModalConectarIA = function () {
        const m = modal();
        m.style.display = 'flex';
        carregar();
        if (timer) clearInterval(timer);
        timer = setInterval(async () => {                           // acompanha «ligando» e queda do túnel sem atrapalhar quem está digitando
            if (m.style.display === 'none') return;
            const a = document.activeElement;
            if (a && m.contains(a) && (a.tagName === 'INPUT')) return;
            if (document.getElementById('conectar-ia-ligar')) return;     // formulário aberto: não redesenha por cima do que a pessoa está escolhendo
            try { const d = await api(''); if (JSON.stringify(d) !== ultimo) desenhar(d); } catch (e) { /* ignora */ }
        }, 4000);
    };
})();
