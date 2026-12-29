/*
 * Guarial — geração do PDF no navegador (jsPDF), com a mesma página do .docx:
 * A4, margens de 1" (topo/base) e 1,18" (laterais), texto justificado, 12 pt antes e depois de cada parágrafo,
 * título (1º parágrafo) em negrito e número da página no rodapé à direita, em cinza.
 *
 * As fontes da Microsoft não podem ser embutidas; no PDF elas são trocadas por fontes livres:
 *   - de MESMA MÉTRICA (as linhas quebram igual ao Word): Arial → Liberation Sans, Times New Roman → Liberation Serif,
 *     Courier New → Liberation Mono, Calibri → Carlito, Cambria → Caladea, Georgia → Gelasio;
 *   - PARECIDAS (podem quebrar diferente): Verdana → DejaVu Sans, Tahoma → DejaVu Sans Condensed,
 *     Segoe UI → Open Sans, Garamond → EB Garamond.
 * Os arquivos ficam em assets/fontes/ (só caracteres latinos) e só são baixados quando o documento usa a fonte.
 * Como foram recortadas, as fontes receberam nomes próprios ("Guarial Sans", "Guarial Serif"…), como pede a licença OFL;
 * créditos e licenças originais em assets/fontes/LICENCAS.txt.
 *
 * Uso: await GuarialPdf.gerar({ paragrafos, fonteDoc, tamanhoDoc, titulo, log }) → Blob (application/pdf)
 */
(function () {
  'use strict';

  const PAGINA = {
    largura: 595.28, altura: 841.89,      // A4 em pontos
    margemVertical: 72,                   // 1440 twips
    margemLateral: 84.95,                 // 1699 twips
    espacoAntes: 12, espacoDepois: 12,    // 240 twips — entre dois parágrafos vale o MAIOR dos dois (como no Word)
    rodapeDistancia: 36,                  // 0,5" da borda inferior (padrão do Word)
    rodapeTamanho: 10, rodapeCor: 150,
  };

  // Altura de linha "simples" do Word (fator × tamanho) e ascendente, das fontes ORIGINAIS da Microsoft.
  // Para as de mesma métrica, os valores batem com as fontes livres; para as parecidas, valem os do Word.
  const METRICAS = {
    arial:    { livre: 'Liberation Sans', pdf: 'GuarialSans',       linha: 1.1499, asc: 0.9053, mesmaMetrica: true },
    times:    { livre: 'Liberation Serif', pdf: 'GuarialSerif',      linha: 1.1499, asc: 0.8911, mesmaMetrica: true },
    courier:  { livre: 'Liberation Mono', pdf: 'GuarialMono',       linha: 1.1328, asc: 0.8325, mesmaMetrica: true },
    calibri:  { livre: 'Carlito', pdf: 'GuarialSansC',               linha: 1.2207, asc: 0.9521, mesmaMetrica: true },
    cambria:  { livre: 'Caladea', pdf: 'GuarialSerifC',               linha: 1.1720, asc: 0.9500, mesmaMetrica: true },
    georgia:  { livre: 'Gelasio', pdf: 'GuarialSerifG',               linha: 1.1362, asc: 0.9170, mesmaMetrica: true },
    verdana:  { livre: 'DejaVu Sans', pdf: 'GuarialSansW',           linha: 1.2153, asc: 1.0054, mesmaMetrica: false },
    tahoma:   { livre: 'DejaVu Sans Condensed', pdf: 'GuarialSansN', linha: 1.2075, asc: 1.0005, mesmaMetrica: false },
    segoe:    { livre: 'Open Sans', pdf: 'GuarialHumanist',             linha: 1.3301, asc: 1.0791, mesmaMetrica: false },
    garamond: { livre: 'EB Garamond', pdf: 'GuarialGaralde',           linha: 1.1260, asc: 0.8770, mesmaMetrica: false },
  };

  // Fonte de reserva para símbolos que a fonte do texto não tem (✔, setas, frações…). O que nem ela tem (emojis) sai do PDF.
  const RESERVA = 'verdana';
  // Encolhimento máximo dos espaços numa linha justificada ("smart justify" do Word 2013+). Valor medido no LibreOffice,
  // que imita o Word ao abrir .docx: os espaços podem ficar com até ~75% da largura normal.
  const ENCOLHE_ESPACO = 0.75;
  // Depois de um hífen entre letras/números a linha pode quebrar ("sexta-" / "feira"), como no Word
  const RE_QUEBRA_NO_HIFEN = /(?<=[\p{L}\p{N}]-)(?=[\p{L}\p{N}])/u;
  const SUFIXO_ESTILO = { normal: '', negrito: '-Bold', italico: '-Italic', negritoitalico: '-BoldItalic' };
  const RE_INVISIVEIS = /[\u00AD\u200B-\u200F\u2028\u2029\u202A-\u202E\u2060-\u206F\uFEFF]/g;

  const base = (() => {
    const s = document.currentScript && document.currentScript.src;
    return s ? s.replace(/[^/]*$/, '') : 'assets/';
  })();

  let promessaJsPdf = null;
  function carregarJsPdf(log) {
    if (window.jspdf) return Promise.resolve(window.jspdf);
    if (!promessaJsPdf) {
      promessaJsPdf = new Promise((resolve, reject) => {
        const t0 = performance.now();
        const s = document.createElement('script');
        s.src = base + 'vendor/jspdf.umd.min.js';
        s.onload = () => {
          if (!window.jspdf) { promessaJsPdf = null; reject(new Error('jsPDF carregou, mas não se registrou.')); return; }
          log.debug(`jsPDF carregado em ${Math.round(performance.now() - t0)} ms`);
          resolve(window.jspdf);
        };
        s.onerror = () => { promessaJsPdf = null; reject(new Error('Não foi possível carregar o jsPDF (assets/vendor/jspdf.umd.min.js).')); };
        document.head.appendChild(s);
      });
    }
    return promessaJsPdf;
  }

  // Cache das fontes já baixadas (base64), para os próximos PDFs saírem na hora
  const cacheFontes = new Map();
  async function baixarFonte(arquivo, log) {
    if (cacheFontes.has(arquivo)) return cacheFontes.get(arquivo);
    const p = (async () => {
      const t0 = performance.now();
      const resp = await fetch(base + 'fontes/' + arquivo, { cache: 'force-cache' });
      if (!resp.ok) throw new Error(`Fonte ${arquivo} indisponível (HTTP ${resp.status}).`);
      const bytes = new Uint8Array(await resp.arrayBuffer());
      let bin = '';
      for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
      log.debug(`Fonte ${arquivo} baixada: ${(bytes.length / 1024).toFixed(1)} KB em ${Math.round(performance.now() - t0)} ms`);
      return btoa(bin);
    })();
    cacheFontes.set(arquivo, p);
    p.catch(() => cacheFontes.delete(arquivo));
    return p;
  }

  function nomeEstilo(negrito, italico) {
    return (negrito ? 'negrito' : '') + (italico ? 'italico' : '') || 'normal';
  }

  /** Nome da fonte dentro do PDF (Propriedades → Fontes): "GuarialSans-Bold" etc. (fontes livres recortadas e renomeadas, ver fontes/LICENCAS.txt) */
  function familia(fonte, estilo) { return METRICAS[fonte].pdf + SUFIXO_ESTILO[estilo]; }

  async function gerar({ paragrafos, fonteDoc = 'arial', tamanhoDoc = 16, titulo = '', log }) {
    log = log || { debug() {}, info() {}, warn() {}, error() {} };
    if (!paragrafos || !paragrafos.length) throw new Error('O documento está vazio.');
    const t0 = performance.now();
    const { jsPDF } = await carregarJsPdf(log);

    if (!METRICAS[fonteDoc]) fonteDoc = 'arial';
    // 1) Quais fontes/estilos o documento usa (o rodapé usa a fonte do documento, normal)
    const usados = new Set([`${fonteDoc}|normal`]);
    const paras0 = paragrafos.map((trechos, i) => trechos.map((t) => {
      const r = {
        texto: t.texto.replace(RE_INVISIVEIS, '').replace(/\u202F/g, ' '),
        fonte: METRICAS[t.fonte] ? t.fonte : fonteDoc,
        tamanho: t.tamanho || tamanhoDoc,
        estilo: nomeEstilo(i === 0 || t.negrito, t.italico), // 1º parágrafo = título em negrito (igual ao .docx)
        sublinhado: !!t.sublinhado,
      };
      usados.add(`${r.fonte}|${r.estilo}`);
      return r;
    }).filter((r) => r.texto));

    const doc = new jsPDF({ unit: 'pt', format: 'a4', orientation: 'portrait', compress: true, putOnlyUsedFonts: true });
    const mapas = new Map(); // "fonte|estilo" → mapa de caracteres da fonte (codepoint → glifo)
    async function registrar(chave) {
      if (mapas.has(chave)) return;
      const [fonte, estilo] = chave.split('|');
      const arquivo = `${fonte}-${estilo}.ttf`;
      const b64 = await baixarFonte(arquivo, log);
      if (mapas.has(chave)) return;
      doc.addFileToVFS(arquivo, b64);
      doc.addFont(arquivo, familia(fonte, estilo), 'normal', 'Identity-H');
      doc.setFont(familia(fonte, estilo), 'normal');
      const f = doc.getFont();
      mapas.set(chave, (f.metadata && f.metadata.cmap && f.metadata.cmap.unicode && f.metadata.cmap.unicode.codeMap) || null);
    }
    await Promise.all([...usados].map(registrar));
    const tem = (chave, cp) => { const m = mapas.get(chave); return !m || m[cp] !== undefined; };

    // 2) Caracteres que a fonte não tem: vão para a fonte de reserva; o que nem ela tem sai (e vai para o log)
    const estilosSemGlifo = new Set();
    for (const t of paras0.flat()) for (const c of t.texto) if (!tem(`${t.fonte}|${t.estilo}`, c.codePointAt(0))) estilosSemGlifo.add(t.estilo);
    await Promise.all([...estilosSemGlifo].map((e) => registrar(`${RESERVA}|${e}`)));
    const removidos = new Map(), naReserva = new Map();
    const paras = paras0.map((trechos) => {
      const saida = [];
      for (const t of trechos) {
        const principal = `${t.fonte}|${t.estilo}`, reserva = `${RESERVA}|${t.estilo}`;
        let atual = null;
        for (const c of t.texto) {
          const cp = c.codePointAt(0);
          let fonte = t.fonte;
          if (!tem(principal, cp)) {
            if (mapas.has(reserva) && tem(reserva, cp)) { fonte = RESERVA; naReserva.set(c, (naReserva.get(c) || 0) + 1); }
            else { removidos.set(c, (removidos.get(c) || 0) + 1); continue; }
          }
          if (atual && atual.fonte === fonte) atual.texto += c;
          else { atual = { ...t, fonte, texto: c }; saida.push(atual); }
        }
      }
      return saida;
    });
    if (naReserva.size) log.debug(`Símbolos desenhados com a fonte de reserva (${METRICAS[RESERVA].livre})`, Object.fromEntries([...naReserva].slice(0, 20)));
    if (removidos.size) log.warn('Caracteres sem equivalente nas fontes do PDF foram retirados (ex.: emojis)', Object.fromEntries([...removidos].slice(0, 20)));

    const usouParecida = [...usados].map((c) => c.split('|')[0]).filter((f, i, a) => a.indexOf(f) === i && !METRICAS[f].mesmaMetrica);
    log.debug('Fontes no PDF', {
      fontes: [...mapas.keys()].map((c) => { const [f, e] = c.split('|'); return familia(f, e); }),
      substituicoesAproximadas: usouParecida.map((f) => METRICAS[f].livre),
    });

    const usar = (fonte, estilo, tamanho) => { doc.setFont(familia(fonte, estilo), 'normal'); doc.setFontSize(tamanho); };
    const largura = (texto, fonte, estilo, tamanho) => { usar(fonte, estilo, tamanho); return doc.getTextWidth(texto); };

    // 3) Quebra de linhas: cada parágrafo vira palavras (que podem misturar estilos) separadas por espaços
    const larguraUtil = PAGINA.largura - 2 * PAGINA.margemLateral;

    function palavrasDoParagrafo(trechos) {
      const palavras = [];
      let atual = null;
      for (const t of trechos) {
        for (const pedaco of t.texto.split(/( +)/)) {
          if (!pedaco) continue;
          if (pedaco[0] === ' ') {
            if (atual) { atual.espacoDepois = { largura: largura(' ', t.fonte, t.estilo, t.tamanho), sublinhado: t.sublinhado, trecho: t }; palavras.push(atual); atual = null; }
            continue;
          }
          const silabas = pedaco.split(RE_QUEBRA_NO_HIFEN);
          silabas.forEach((sil, k) => {
            if (!atual) atual = { partes: [], largura: 0, espacoDepois: null };
            const w = largura(sil, t.fonte, t.estilo, t.tamanho);
            atual.partes.push({ texto: sil, w, t });
            atual.largura += w;
            // Ponto de quebra sem espaço: não estica nem encolhe na justificação
            if (k < silabas.length - 1) { atual.espacoDepois = { largura: 0, cola: true, sublinhado: t.sublinhado, trecho: t }; palavras.push(atual); atual = null; }
          });
        }
      }
      if (atual) palavras.push(atual);
      return palavras;
    }

    /** Palavra maior que a linha (URL longa, por exemplo): quebra por caractere. */
    function partirPalavraLonga(p) {
      const saida = [];
      let atual = { partes: [], largura: 0, espacoDepois: null };
      for (const parte of p.partes) {
        for (const c of Array.from(parte.texto)) {
          const w = largura(c, parte.t.fonte, parte.t.estilo, parte.t.tamanho);
          if (atual.largura + w > larguraUtil && atual.partes.length) { saida.push(atual); atual = { partes: [], largura: 0, espacoDepois: null }; }
          const ult = atual.partes[atual.partes.length - 1];
          if (ult && ult.t === parte.t) { ult.texto += c; ult.w += w; } else atual.partes.push({ texto: c, w, t: parte.t });
          atual.largura += w;
        }
      }
      atual.espacoDepois = p.espacoDepois;
      saida.push(atual);
      return saida;
    }

    /**
     * Quebra gulosa, como o Word: a palavra entra na linha se couber com os espaços encolhidos até 80%
     * (texto justificado). Depois, na hora de desenhar, os espaços são esticados ou encolhidos até a margem.
     */
    function quebrarEmLinhas(trechos) {
      const linhas = [];
      let linha = [], texto = 0, espacos = 0;
      for (const p0 of palavrasDoParagrafo(trechos)) {
        for (const p of p0.largura > larguraUtil ? partirPalavraLonga(p0) : [p0]) {
          const espaco = linha.length && linha[linha.length - 1].espacoDepois ? linha[linha.length - 1].espacoDepois.largura : 0;
          if (linha.length && texto + p.largura + (espacos + espaco) * ENCOLHE_ESPACO > larguraUtil + 0.01) {
            linhas.push(linha); linha = [p]; texto = p.largura; espacos = 0;
          } else { linha.push(p); texto += p.largura; espacos += espaco; }
        }
      }
      if (linha.length) linhas.push(linha);
      return linhas.map((palavras, i) => {
        let alt = 0, asc = 0;
        for (const p of palavras) for (const parte of p.partes) {
          const m = METRICAS[parte.t.fonte];
          alt = Math.max(alt, parte.t.tamanho * m.linha);
          asc = Math.max(asc, parte.t.tamanho * m.asc);
        }
        return { palavras, altura: alt, ascendente: asc, ultima: i === linhas.length - 1 };
      });
    }

    // 4) Paginação (com controle de linhas órfãs/viúvas, como o Word faz por padrão)
    const topo = PAGINA.margemVertical;
    const limite = PAGINA.altura - PAGINA.margemVertical;
    let pagina = 1, y = topo, inicioDePagina = true;

    function novaPagina() { doc.addPage('a4', 'portrait'); pagina++; y = topo; inicioDePagina = true; }

    function desenharLinha(l) {
      const naturais = l.palavras.reduce((s, p, i) => s + p.largura + (i < l.palavras.length - 1 && p.espacoDepois ? p.espacoDepois.largura : 0), 0);
      const lacunas = l.palavras.filter((p, i) => i < l.palavras.length - 1 && p.espacoDepois && !p.espacoDepois.cola).length;
      // Esticar só fora da última linha; encolher (quando a linha passou da margem) vale para todas
      const folga = larguraUtil - naturais;
      const sobra = lacunas < 1 ? 0 : folga < 0 ? folga / lacunas : l.ultima ? 0 : folga / lacunas;
      const base = y + l.ascendente;
      let x = PAGINA.margemLateral;
      l.palavras.forEach((p, i) => {
        for (const parte of p.partes) {
          usar(parte.t.fonte, parte.t.estilo, parte.t.tamanho);
          doc.text(parte.texto, x, base, { baseline: 'alphabetic' });
          if (parte.t.sublinhado) sublinhar(x, base, parte.w, parte.t.tamanho);
          x += parte.w;
        }
        if (i < l.palavras.length - 1 && p.espacoDepois) {
          const w = p.espacoDepois.cola ? 0 : p.espacoDepois.largura + sobra;
          const proxima = l.palavras[i + 1].partes[0];
          if (p.espacoDepois.sublinhado && proxima.t.sublinhado) sublinhar(x, base, w, p.espacoDepois.trecho.tamanho);
          x += w;
        }
      });
      y += l.altura;
    }

    function sublinhar(x, base, w, tamanho) {
      doc.setDrawColor(0); doc.setLineWidth(Math.max(0.5, tamanho * 0.05));
      doc.line(x, base + tamanho * 0.11, x + w, base + tamanho * 0.11);
    }

    doc.setTextColor(0, 0, 0);
    let linhasTotal = 0, espacoPendente = null;
    paras.forEach((trechos) => {
      if (!trechos.length) return;
      const linhas = quebrarEmLinhas(trechos);
      linhasTotal += linhas.length;
      // Espaço entre parágrafos = o maior entre o "depois" do anterior e o "antes" deste (o Word não soma os dois).
      // No alto de uma página que começou por quebra automática o Word suprime o espaço (exceto na 1ª página).
      if (!(inicioDePagina && pagina > 1)) y += espacoPendente === null ? PAGINA.espacoAntes : Math.max(espacoPendente, PAGINA.espacoAntes);
      let i = 0;
      while (i < linhas.length) {
        // Quantas linhas cabem a partir daqui?
        let cabem = 0, yy = y;
        while (i + cabem < linhas.length && yy + linhas[i + cabem].altura <= limite + 0.01) { yy += linhas[i + cabem].altura; cabem++; }
        const restantes = linhas.length - i;
        if (cabem >= restantes) { for (; i < linhas.length; i++) desenharLinha(linhas[i]); break; }
        // Não deixa 1 linha sozinha no fim da página (órfã) nem 1 linha sozinha no topo da próxima (viúva)
        let aqui = cabem;
        if (restantes - aqui === 1 && aqui > 1) aqui--;
        if (i === 0 && aqui === 1 && restantes > 1) aqui = 0;
        if (aqui === 0 && inicioDePagina) aqui = Math.max(1, cabem); // linha mais alta que a página: desenha assim mesmo
        for (let k = 0; k < aqui; k++, i++) desenharLinha(linhas[i]);
        novaPagina();
      }
      espacoPendente = PAGINA.espacoDepois;
      inicioDePagina = false;
    });

    // 5) Rodapé: número da página à direita, 10 pt, cinza (igual ao .docx)
    const totalPaginas = doc.getNumberOfPages();
    for (let p = 1; p <= totalPaginas; p++) {
      doc.setPage(p);
      usar(fonteDoc, 'normal', PAGINA.rodapeTamanho);
      doc.setTextColor(PAGINA.rodapeCor, PAGINA.rodapeCor, PAGINA.rodapeCor);
      doc.text(String(p), PAGINA.largura - PAGINA.margemLateral, PAGINA.altura - PAGINA.rodapeDistancia, { align: 'right', baseline: 'bottom' });
    }

    doc.setProperties({ title: (titulo || '').slice(0, 250), creator: 'Guarial', producer: 'Guarial (jsPDF)' });
    try { doc.setLanguage('pt-BR'); } catch (e) { /* versões antigas do jsPDF */ }
    const blob = doc.output('blob');
    log.info('PDF gerado', {
      paginas: totalPaginas, paragrafos: paras.length, linhas: linhasTotal,
      tamanho: blob.size < 1048576 ? `${(blob.size / 1024).toFixed(1)} KB` : `${(blob.size / 1048576).toFixed(2)} MB`,
      ms: Math.round(performance.now() - t0),
    });
    return { blob, paginas: totalPaginas, aproximadas: usouParecida.map((f) => METRICAS[f].livre), removidos: removidos.size, naReserva: naReserva.size };
  }

  /** Adianta o download do jsPDF e da fonte do documento (normal e negrito), sem gerar nada. */
  async function preparar(fonteDoc = 'arial', log) {
    log = log || { debug() {} };
    const f = METRICAS[fonteDoc] ? fonteDoc : 'arial';
    await Promise.all([carregarJsPdf(log), baixarFonte(`${f}-normal.ttf`, log), baixarFonte(`${f}-negrito.ttf`, log)]);
  }

  window.GuarialPdf = { gerar, preparar, METRICAS, PAGINA };
})();
