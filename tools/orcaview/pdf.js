/* OrçaView · melhorias da leitura de PDF (TASK-260).
 * Redefine, depois do CADSuite, duas funções que montam as entidades da página:
 *  - textosPdf48: altura = altura de maiúscula do glifo (≈72 % do corpo) e fator de largura (grupo 41)
 *    calculado pela largura real do texto no PDF; assim o texto não transborda nem se sobrepõe.
 *  - modeloPdf48: áreas preenchidas do PDF viram HATCH sólido (antes ficavam só o contorno).
 *  - importarTodasPdf260: «Abrir todas as folhas lado a lado» (TASK-274) — cada folha entra deslocada em X pela largura das anteriores.
 * Não toca em nada fora da importação de PDF. Se algo falhar, o comportamento original continua. */
(function () {
  'use strict';
  if (typeof textosPdf48 !== 'function' || typeof modeloPdf48 !== 'function') return;
  var textosOriginal = textosPdf48, modeloOriginal = modeloPdf48;
  /* TASK-274 — todas as folhas do PDF numa só vista, lado a lado (mesma escala; a folha n começa depois das anteriores + um vão).
   * Chamada pelo diálogo «Abrir PDF» (marcador «Abrir todas as folhas lado a lado»). */
  window.importarTodasPdf260 = async function (pdf, motor, arquivo, f, info, d, cancelado, definirRender) {
    var N = pdf.numPages, LIMITE = 60, VAO = 72;                              // 72 pt (1 pol.) de vão: o mesmo do leitor de PDF do OrçaCore (FOLGA_PAGINAS_PT)
    if (N > LIMITE) throw new Error('o PDF tem ' + N + ' folhas; o limite lado a lado é ' + LIMITE + '.');
    var dx = 0, vetores = [], textos = [], folhas = [], imagem = false, truncado = false;
    for (var n = 1; n <= N; n++) {
      info.textContent = 'Importando a folha ' + n + ' de ' + N + '…';
      var pag = await pdf.getPage(n), vp = pag.getViewport({ scale: 1 });
      var lidos = await Promise.all([pag.getOperatorList({ annotationMode: motor.AnnotationMode.DISABLE }), pag.getTextContent()]);
      if (cancelado()) return;
      var vet = traçosPdf48(lidos[0], motor.OPS, vp), tx = textosPdf48(lidos[1], vet.sequencias, vp), deslocamento = dx;
      vet.vetores.forEach(function (v) { vetores.push(Object.assign({}, v, { pontos: v.pontos.map(function (q) { return [q[0] + deslocamento, q[1]]; }) })); });
      tx.forEach(function (t) { textos.push(Object.assign({}, t, { pos: [t.pos[0] + deslocamento, t.pos[1]] })); });
      imagem = imagem || vet.imagem; truncado = truncado || vet.truncado;
      folhas.push({ pag: pag, vp: vp, dx: dx });
      dx += vp.width + VAO;
    }
    var largura = dx - VAO, altura = Math.max.apply(null, folhas.map(function (x) { return x.vp.height; }));
    var fundo = null;
    if (f.imagem.checked || imagem || truncado || (!textos.length && !vetores.length)) {
      var escala = Math.min(2, 4096 / largura, 2200 / altura);
      var tela = document.createElement('canvas');
      tela.width = Math.ceil(largura * escala); tela.height = Math.ceil(altura * escala);
      var c2 = tela.getContext('2d');
      c2.fillStyle = '#ffffff'; c2.fillRect(0, 0, tela.width, tela.height);
      for (var k = 0; k < folhas.length; k++) {
        info.textContent = 'Desenhando o fundo da folha ' + (k + 1) + ' de ' + N + '…';
        var fo = folhas[k], raster = fo.pag.getViewport({ scale: escala }), parte = document.createElement('canvas');
        parte.width = Math.ceil(raster.width); parte.height = Math.ceil(raster.height);
        var r = fo.pag.render({ canvas: parte, viewport: raster, annotationMode: motor.AnnotationMode.DISABLE, background: '#ffffff' });
        definirRender(r); await r.promise; definirRender(null);
        if (cancelado()) return;
        c2.drawImage(parte, fo.dx * escala, (altura - fo.vp.height) * escala);
      }
      fundo = { largura: largura, altura: altura, png: tela.toDataURL('image/png'), pagina: 1, nome: arquivo.name };
    }
    if (cancelado()) return;
    var j = parseDxf27($('pdfModelo48').textContent);
    window.__folhasMulti260 = folhas.map(function (x) { return { x0: x.dx, w: x.vp.width, h: x.vp.height }; });
    var registros = modeloPdf48(textos, vetores, modelOwner27(j));
    window.__folhasMulti260 = null;
    j.sections.find(function (s) { return s.name === 'ENTITIES'; }).records = registros;
    if (fundo) j.referenciaPdf = fundo;
    window.__pdfOrigem260 = { arquivo: arquivo, pagina: 0 };                          // o PDF original (para exportar com notas — TASK-276); pagina 0 = todas as folhas
    loadProject27(j, arquivo.name.replace(/\.pdf$/i, '') + '-todas.json');
    msg('PDF · ' + N + ' folhas lado a lado · ' + textos.length + ' texto(s) e ' + (registros.length - textos.length) + ' traçado(s).' + (textos.length ? '' : ' Nenhuma folha forneceu texto selecionável. Imagens não passam por OCR.') +
      (fundo ? ' Fundo visual incluído.' : '') + (truncado ? ' Limite de vetores alcançado em alguma folha. O fundo preserva a referência.' : ''));
    d.close();
  };

  var FONTE = 'Arial, sans-serif', CAP_ARIAL = 0.716, LIMITE_HATCH = 6000;

  function larguraNatural(texto, altura) {
    // Mesma regra de localText29: corpo = 100·h/cap·0,95, medido em Arial.
    var c = ctx;
    c.save();
    c.font = '100px ' + FONTE;
    var cap = c.measureText('H').actualBoundingBoxAscent || 72;
    var corpo = 100 * altura / cap * 0.95;
    c.font = corpo + 'px ' + FONTE;
    var w = c.measureText(texto).width;
    c.restore();
    return w;
  }

  // O CADSuite só procurava a cor nas 12 sequências seguintes; PDFs que desenham um glifo por vez
  // (fonte CID) perdiam a cor de quase todo texto. Aqui as sequências viram um fluxo contínuo de letras
  // (cada uma com a sua cor) e cada texto é procurado a partir da posição anterior.
  function fluxoDeCores(sequencias) {
    var texto = '', cores = [];
    sequencias.forEach(function (q) {
      for (var k = 0; k < q.texto.length; k++) { texto += q.texto[k]; cores.push(q.cor); }
    });
    return { texto: texto, cores: cores, p: 0 };
  }
  function posDoTexto(chave, fluxo) {
    if (!chave) return -1;
    var i = fluxo.texto.indexOf(chave, fluxo.p);
    if (i < 0) i = fluxo.texto.indexOf(chave);
    if (i < 0) return -1;
    fluxo.p = i + chave.length;
    return i;
  }
  // Um item do pdf.js pode juntar trechos de cores diferentes («(P2)» verde + «DT10/150 1-SI1» vermelho): divide nas mudanças de cor.
  function trechosPorCor(texto, cores, ini) {
    var runs = [], cur, buf = '', k = 0, primeiro = true;
    Array.from(texto).forEach(function (ch) {
      if (/\s/.test(ch)) { buf += ch; return; }
      var c = cores[ini + k++];
      if (!primeiro && c !== cur && buf.trim()) { runs.push({ s: buf, c: cur }); buf = ''; }
      cur = c; primeiro = false; buf += ch;
    });
    if (buf.trim()) runs.push({ s: buf, c: cur });
    return runs;
  }

  // O fundo do OrçaView é escuro: cores escuras do PDF (verde/azul/vinho) somem. Mantém o matiz e eleva o brilho.
  function clarear(cor) {
    if (!cor) return cor;
    var r = (cor >> 16) & 255, g = (cor >> 8) & 255, b = cor & 255;
    var lum = 0.299 * r + 0.587 * g + 0.114 * b;
    if (lum >= 110) return cor;
    var m = Math.max(r, g, b), f = Math.min(150 / Math.max(lum, 1), 255 / m);   // 1º aumenta o brilho mantendo a cor (verde escuro → verde)
    if (f > 1) { r = Math.round(r * f); g = Math.round(g * f); b = Math.round(b * f); lum = 0.299 * r + 0.587 * g + 0.114 * b; }
    if (lum < 95) {                                                              // azul puro não ganha brilho só multiplicando: mistura um pouco de branco
      var t = Math.min(0.6, (95 - lum) / 95 * 0.6);
      var mix = function (v) { return Math.round(v + (255 - v) * t); };
      r = mix(r); g = mix(g); b = mix(b);
    }
    return (r << 16) | (g << 8) | b;
  }

  textosPdf48 = function (conteudo, sequencias, vp) {
    var base = textosOriginal(conteudo, sequencias, vp);
    // textosOriginal descarta itens vazios/inválidos; refaz o mesmo filtro para casar largura com cada saída.
    var itens = [];
    for (var k = 0; k < conteudo.items.length; k++) {
      var i = conteudo.items[k];
      if (typeof i.str !== 'string' || !i.str.trim()) continue;
      var mat = compose(vp.transform, i.transform), altura = Math.hypot(mat[2], mat[3]);
      if (!altura || !mat.every(Number.isFinite)) continue;
      itens.push({ i: i, altura: altura, chave: i.str.trim().normalize('NFKC').replace(/\s/g, '') });
    }
    if (itens.length !== base.length) return base; // não arrisca desalinhar
    window.__vpPdf260 = { w: vp.width, h: vp.height };                                       // tamanho da folha, para o DXF «Ler com o OrçaCore» (TASK-277)
    var escala = vp.scale || 1, fluxo = fluxoDeCores(sequencias), saida = [];
    for (var n = 0; n < base.length; n++) {
      var t = base[n], it = itens[n];
      var ini = posDoTexto(it.chave, fluxo);
      var h = it.altura * CAP_ARIAL;
      t.altura = h;
      var alvo = (it.i.width || 0) * escala;
      var natural = larguraNatural(t.texto, h);
      if (alvo > 0 && natural > 0) t.largura = Math.min(3, Math.max(0.25, alvo / natural));
      var runs = ini >= 0 ? trechosPorCor(t.texto, fluxo.cores, ini) : [];
      if (runs.length > 1 && alvo > 0 && natural > 0) {
        var ang = t.angulo * Math.PI / 180, prefixo = '';
        runs.forEach(function (r) {
          var dx = alvo * larguraNatural(prefixo, h) / natural;
          saida.push({ texto: r.s.replace(/\s+$/, ''), pos: [t.pos[0] + dx * Math.cos(ang), t.pos[1] + dx * Math.sin(ang)], altura: h, angulo: t.angulo,
            cor: r.c === null ? 0 : r.c, largura: t.largura });
          prefixo += r.s;
        });
        continue;
      }
      var cor = ini >= 0 ? fluxo.cores[ini] : undefined;
      if (cor !== undefined) t.cor = cor === null ? 0 : cor;                              // cor ORIGINAL do PDF (o leitor usa); clarear() é só da tela
      saida.push(t);
    }
    return saida;
  };


  modeloPdf48 = function (conteudo, vetores, owner) {
    var fundos = [], contornos = [];
    for (var k = 0; k < vetores.length; k++) (vetores[k].fundo ? fundos : contornos).push(vetores[k]);
    var entidades = modeloOriginal(conteudo, contornos, owner);
    var vpf = window.__vpPdf260;
    window.__folhasPdfPendente = window.__folhasMulti260 || (vpf ? [{ x0: 0, w: vpf.w, h: vpf.h }] : null);
    // Ajuste dos textos (largura) – as entidades TEXT são as últimas, na mesma ordem de «conteudo».
    var textos = entidades.filter(function (e) { return e.type === 'TEXT'; });
    conteudo.forEach(function (t, n) {
      var e = textos[n];
      if (e && !e.tags.some(function (z) { return z[0] === 420; }) && !t.cor) {            // texto preto: cor explícita (senão vira «cor padrão» e o leitor lê branco)
        var k = e.tags.findIndex(function (z) { return z[0] === 100 && z[1] === 'AcDbText'; });
        if (k >= 0) e.tags.splice(k, 0, [420, '0']);
      }
      if (!e || !t.largura || Math.abs(t.largura - 1) < 0.03) return;
      var j = e.tags.findIndex(function (z) { return z[0] === 50; });
      if (j >= 0) e.tags.splice(j + 1, 0, [41, String(+t.largura.toFixed(4))]);
    });
    var proximo = 0x80000, hatches = [];
    fundos.slice(0, LIMITE_HATCH).forEach(function (v) {
      var p = v.pontos.filter(function (q, i, a) { return i === 0 || dist26(q, a[i - 1]) > 1e-6; });
      if (p.length < 3 || v.cor === 0xffffff) return;
      var tags = [[0, 'HATCH'], [5, (proximo++).toString(16).toUpperCase()], [330, owner], [100, 'AcDbEntity'], [8, 'PDF_GEOMETRIA'], [62, 7]];
      if (v.cor && v.cor !== 0xffffff) tags.push([420, String(v.cor)]);
      tags.push([100, 'AcDbHatch'], [10, '0'], [20, '0'], [30, '0'], [210, '0'], [220, '0'], [230, '1'],
        [2, 'SOLID'], [70, '1'], [71, '0'], [91, '1'], [92, '3'], [72, '0'], [73, '1'], [93, String(p.length)]);
      p.forEach(function (q) { tags.push([10, String(q[0])], [20, String(q[1])]); });
      tags.push([97, '0'], [75, '1'], [76, '1'], [47, '1'], [98, '0']);
      hatches.push({ type: 'HATCH', tags: tags });
    });
    // Preenchimentos primeiro (ficam atrás dos traços e textos).
    return hatches.concat(entidades);
  };

  // Tela: as cores dos textos do PDF ficam ORIGINAIS no desenho (o leitor usa); aqui só se clareia o que sumiria no fundo escuro (preto vira branco).
  if (typeof build === 'function' && typeof val === 'function') {
    var buildAntesPdf = build;
    build = function () {
      buildAntesPdf();
      if (typeof paths === 'undefined') return;
      for (var i = 0; i < paths.length; i++) {
        var a = paths[i];
        if (a.text === null || typeof a.col !== 'string' || a.col.charAt(0) !== '#' || a.col.length !== 7) continue;
        var layer = ''; try { layer = String(val(a.r, 8) || ''); } catch (e) { continue; }
        if (layer !== 'PDF_TEXTOS') continue;
        var n = parseInt(a.col.slice(1), 16);
        a.col = n === 0 ? '#ffffff' : ('#' + ('000000' + clarear(n).toString(16)).slice(-6));
      }
    };
  }
  // A tabela de folhas (tamanho em pontos) acompanha o projeto: vai no JSON e dá a unidade/escala ao «Ler com o OrçaCore» (TASK-277).
  if (typeof loadProject27 === 'function') {
    var carregarAntesPdf = loadProject27;
    loadProject27 = function (j, n) {
      var pendente = window.__folhasPdfPendente, origem = window.__pdfOrigem260;
      window.__folhasPdfPendente = null;
      if (pendente && j && j.format === 'cad-dxf-tags-v1') {
        j.folhasPdf = pendente.map(function (f, i) { return Object.assign({ pagina: origem && origem.pagina ? origem.pagina : i + 1 }, f); });   // folha i+1 do PDF (ou a página escolhida)
      } else window.__pdfOrigem260 = null;                                              // outro arquivo: já não há PDF original aberto
      return carregarAntesPdf.apply(this, arguments);
    };
  }
})();
