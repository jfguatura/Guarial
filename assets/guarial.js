/*
 * Guarial — formatação Arial 16 no navegador.
 *
 * Tudo roda aqui, no navegador: edição, extração do artigo (Mozilla Readability) e geração do .docx (docx.js).
 * O backend (Google Apps Script) só é chamado para duas coisas que o navegador não consegue fazer sozinho:
 *   1) buscar o HTML de uma URL de outro site (bloqueio de CORS);
 *   2) enviar o .docx por e-mail.
 *
 * Log: tudo é registrado no console (prefixo [Guarial]) e no painel "Log de depuração" da página.
 */
(function () {
  'use strict';

  const VERSAO = '2.2.0';

  // ================================================================
  // CONFIGURAÇÃO DO DOCUMENTO (mesmos valores do app.py / formatador.py)
  // ================================================================
  const DOC = {
    fonte: 'Arial',
    tamanhoMeiosPontos: 32,          // 16 pt
    tamanhoRodapeMeiosPontos: 20,    // 10 pt
    corRodape: '969696',             // RGB(150, 150, 150)
    espacoAntesDepoisTwips: 240,     // 12 pt
    larguraA4: 11906, alturaA4: 16838,
    margemVertical: 1440,            // 1"
    margemLateral: 1699,             // 1,18"
    limiteNome: 100,
  };
  const MIME_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  const LIMITE_EMAIL_BYTES = 10 * 1024 * 1024;
  const TAGS_DE_TEXTO = ['p', 'h2', 'h3', 'h4', 'li', 'blockquote'];
  const LS = { config: 'guarial.config', rascunho: 'guarial.rascunho', fonte: 'guarial.fonte', logDetalhado: 'guarial.logDetalhado', metadados: 'guarial.metadados' };

  const $ = (id) => document.getElementById(id);

  // ================================================================
  // LOG (console + painel)
  // ================================================================
  const Log = {
    max: 500,
    linhas: [],
    detalhado: true,
    add(nivel, msg, dados) {
      const hora = new Date().toLocaleTimeString('pt-BR', { hour12: false }) + '.' + String(Date.now() % 1000).padStart(3, '0');
      const metodo = console[nivel] ? nivel : 'log';
      if (dados !== undefined) console[metodo](`[Guarial ${hora}] ${msg}`, dados);
      else console[metodo](`[Guarial ${hora}] ${msg}`);

      let extra = '';
      if (dados !== undefined) {
        try { extra = ' ' + (typeof dados === 'string' ? dados : JSON.stringify(dados, null, 0)); } catch (e) { extra = ' [dados não serializáveis]'; }
        if (extra.length > 600) extra = extra.slice(0, 600) + '…';
      }
      this.linhas.push({ nivel, texto: `${hora} ${nivel.toUpperCase().padEnd(5)} ${msg}${extra}` });
      if (this.linhas.length > this.max) this.linhas.shift();
      this.render();
    },
    render() {
      const pre = $('saidaLog');
      if (!pre) return;
      const visiveis = this.linhas.filter((l) => this.detalhado || l.nivel !== 'debug');
      pre.replaceChildren(...visiveis.map((l) => {
        const s = document.createElement('span');
        s.className = 'l-' + l.nivel;
        s.textContent = l.texto + '\n';
        return s;
      }));
      pre.scrollTop = pre.scrollHeight;
      const erros = this.linhas.filter((l) => l.nivel === 'error').length;
      $('contadorLog').textContent = `(${this.linhas.length} linhas${erros ? `, ${erros} erro(s)` : ''})`;
    },
    texto() { return this.linhas.map((l) => l.texto).join('\n'); },
  };
  const log = {
    debug: (m, d) => Log.add('debug', m, d),
    info: (m, d) => Log.add('info', m, d),
    warn: (m, d) => Log.add('warn', m, d),
    error: (m, d) => Log.add('error', m, d),
  };
  window.addEventListener('error', (e) => log.error('Erro não tratado: ' + e.message, { arquivo: e.filename, linha: e.lineno }));
  window.addEventListener('unhandledrejection', (e) => log.error('Promessa rejeitada sem tratamento', String(e.reason && e.reason.message || e.reason)));

  // ================================================================
  // UTILITÁRIOS
  // ================================================================
  function lsGet(chave, padrao) {
    try {
      const v = localStorage.getItem(chave);
      return v == null ? padrao : JSON.parse(v);
    } catch (e) {
      log.warn(`localStorage indisponível ao ler "${chave}"`, e.message);
      return padrao;
    }
  }
  function lsSet(chave, valor) {
    try { localStorage.setItem(chave, JSON.stringify(valor)); return true; } catch (e) {
      log.warn(`localStorage indisponível ao gravar "${chave}"`, e.message);
      return false;
    }
  }
  function lsDel(chave) { try { localStorage.removeItem(chave); } catch (e) { /* ignora */ } }

  function escaparHtml(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }
  function escaparRegex(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  function normalizarEspacos(s) { return s.replace(/[\s\u00a0]+/g, ' ').trim(); }
  function formatarBytes(n) { return n < 1024 * 1024 ? `${(n / 1024).toFixed(1)} KB` : `${(n / 1024 / 1024).toFixed(2)} MB`; }
  function debounce(fn, ms) { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }

  function aviso(msg, tipo = 'info', ms = 4500) {
    const el = document.createElement('div');
    el.className = 'aviso ' + ({ ok: 'ok', erro: 'erro', alerta: 'aviso-alerta' }[tipo] || '');
    el.textContent = msg;
    const pilha = $('avisos');
    pilha.appendChild(el);
    while (pilha.children.length > 3) pilha.firstChild.remove(); // no máximo 3 avisos na tela
    setTimeout(() => el.remove(), ms);
  }

  async function comBotaoOcupado(botao, fn) {
    if (botao.disabled) return;
    botao.disabled = true;
    botao.classList.add('ocupado');
    try { return await fn(); } finally {
      botao.disabled = false;
      botao.classList.remove('ocupado');
    }
  }

  function dataHoje() {
    const d = new Date();
    return String(d.getDate()).padStart(2, '0') + String(d.getMonth() + 1).padStart(2, '0') + d.getFullYear();
  }

  /**
   * Nome de arquivo "limpo": mantém só letras (inclusive acentuadas), números, espaço, hífen e sublinhado.
   * Pontuação como ; , : ! ? ' " ( ) [ ] / \ & # % etc. vira espaço, para não dar problema
   * em Windows, OneDrive, SharePoint, SEI, anexos de e-mail, WhatsApp…
   * Corta em até maxLen caracteres sem partir palavras.
   */
  function sanitizarTitulo(titulo, maxLen = DOC.limiteNome) {
    if (!titulo) return 'Artigo';
    let limpo = String(titulo).normalize('NFC');
    limpo = limpo.replace(/[–—]/g, '-');                    // travessões viram hífen
    limpo = limpo.replace(/[^\p{L}\p{M}\p{N} _-]+/gu, ' ');  // tudo que não é letra/número/espaço/-/_ sai
    limpo = limpo.replace(/\s+/g, ' ');
    limpo = limpo.replace(/\s*-\s*(?:-\s*)+/g, ' - ');        // hífens repetidos
    limpo = limpo.replace(/(^|\s)-(?=\s|$)/g, '$1-');
    limpo = limpo.replace(/\s+-\s+/g, ' - ').replace(/^[\s\-_]+|[\s\-_]+$/g, '');
    if (!limpo) return 'Artigo';
    if (limpo.length > maxLen) {
      let corte = limpo.slice(0, maxLen);
      if (corte.includes(' ')) corte = corte.slice(0, corte.lastIndexOf(' '));
      limpo = corte.replace(/^[\s\-_]+|[\s\-_]+$/g, '');
    }
    return limpo || 'Artigo';
  }

  // ================================================================
  // CONFIGURAÇÕES (só no localStorage deste navegador)
  // ================================================================
  const Config = {
    ler() { return Object.assign({ url: '', chave: '', emailPadrao: '' }, lsGet(LS.config, {})); },
    salvar(cfg) { lsSet(LS.config, cfg); log.info('Configurações salvas', { url: cfg.url ? cfg.url.slice(0, 60) + '…' : '(vazia)', temChave: !!cfg.chave, emailPadrao: cfg.emailPadrao || '(vazio)' }); },
  };

  // ================================================================
  // EDITOR
  // ================================================================
  const editor = $('editor');
  let fonteAtual = lsGet(LS.fonte, null); // { url, titulo } da última extração

  function editorVazio() {
    return !editor.textContent.trim();
  }

  function atualizarPlaceholder() {
    editor.classList.toggle('vazio', editorVazio());
  }

  /** Garante que o editor só tenha <p> no primeiro nível (o navegador às vezes cria <div>, <br> soltos ou texto solto). */
  function normalizarEditor() {
    const nos = Array.from(editor.childNodes);
    let mudou = 0;
    let pAtual = null;
    for (const no of nos) {
      const ehBloco = no.nodeType === 1 && /^(P|DIV|H[1-6]|BLOCKQUOTE|LI|UL|OL|SECTION|ARTICLE)$/.test(no.nodeName);
      if (no.nodeType === 1 && no.nodeName === 'P') { pAtual = null; continue; }
      if (ehBloco) {
        // Converte o bloco em <p>, preservando a formatação em linha
        const p = document.createElement('p');
        while (no.firstChild) p.appendChild(no.firstChild);
        no.replaceWith(p);
        pAtual = null;
        mudou++;
        continue;
      }
      if (no.nodeType === 3 && !no.textContent.trim()) { no.remove(); continue; }
      // Texto solto ou elemento em linha fora de parágrafo: agrupa num <p>
      if (!pAtual) { pAtual = document.createElement('p'); editor.insertBefore(pAtual, no); }
      pAtual.appendChild(no);
      mudou++;
    }
    // Parágrafo dentro de parágrafo (acontece em colagens): achata
    editor.querySelectorAll('p p, p div').forEach((interno) => {
      const externo = interno.parentElement.closest('p');
      if (!externo) return;
      externo.after(interno.nodeName === 'P' ? interno : Object.assign(document.createElement('p'), { innerHTML: interno.innerHTML }));
      if (interno.nodeName !== 'P') interno.remove();
      mudou++;
    });
    if (!editor.firstChild) editor.innerHTML = '<p><br></p>';
    if (mudou) log.debug(`Editor normalizado (${mudou} ajuste(s))`);
  }

  /**
   * Lê o editor e devolve a lista de parágrafos, cada um como lista de trechos
   * { texto, negrito, italico, sublinhado }. Quebras <br> viram parágrafos novos (como no app original).
   */
  function lerParagrafos() {
    const saida = [];
    for (const bloco of editor.children) {
      let atual = [];
      const partes = [atual];
      (function percorrer(no, fmt) {
        if (no.nodeType === 3) {
          const t = no.textContent.replace(/[\s\u00a0]+/g, ' ');
          if (t) atual.push({ texto: t, ...fmt });
          return;
        }
        if (no.nodeType !== 1) return;
        const nome = no.nodeName;
        if (nome === 'BR') { atual = []; partes.push(atual); return; }
        const f = { ...fmt };
        if (nome === 'B' || nome === 'STRONG') f.negrito = true;
        if (nome === 'I' || nome === 'EM') f.italico = true;
        if (nome === 'U') f.sublinhado = true;
        const st = no.style;
        if (st) {
          if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) f.negrito = true;
          if (st.fontStyle === 'italic') f.italico = true;
          if ((st.textDecorationLine || st.textDecoration || '').includes('underline')) f.sublinhado = true;
        }
        for (const filho of no.childNodes) percorrer(filho, f);
      })(bloco, { negrito: false, italico: false, sublinhado: false });

      for (const trechos of partes) {
        // Junta trechos com a mesma formatação e apara espaços nas pontas do parágrafo
        const junto = [];
        for (const t of trechos) {
          const ult = junto[junto.length - 1];
          if (ult && ult.negrito === t.negrito && ult.italico === t.italico && ult.sublinhado === t.sublinhado) ult.texto += t.texto;
          else junto.push({ ...t });
        }
        if (junto.length) {
          junto[0].texto = junto[0].texto.replace(/^ +/, '');
          junto[junto.length - 1].texto = junto[junto.length - 1].texto.replace(/ +$/, '');
        }
        const limpos = junto.map((t) => ({ ...t, texto: t.texto.replace(/ {2,}/g, ' ') })).filter((t) => t.texto);
        if (limpos.length) saida.push(limpos);
      }
    }
    return saida;
  }

  function textoDoParagrafo(trechos) { return trechos.map((t) => t.texto).join(''); }

  /** Troca todo o conteúdo do editor por HTML novo, de forma que o Ctrl+Z do navegador consiga desfazer. */
  function substituirConteudo(html, motivo) {
    editor.focus();
    const sel = window.getSelection();
    const faixa = document.createRange();
    faixa.selectNodeContents(editor);
    sel.removeAllRanges();
    sel.addRange(faixa);
    let ok = false;
    try { ok = document.execCommand('insertHTML', false, html || '<p><br></p>'); } catch (e) { log.warn('insertHTML falhou', e.message); }
    if (!ok) {
      log.debug('insertHTML indisponível; usando innerHTML (sem desfazer)');
      editor.innerHTML = html || '<p><br></p>';
    }
    normalizarEditor();
    sel.removeAllRanges();
    log.info(`Conteúdo do editor substituído${motivo ? ' — ' + motivo : ''}`);
    aposMudanca();
  }

  function definirParagrafosTexto(textos, motivo) {
    const html = textos.map((t) => `<p>${escaparHtml(t)}</p>`).join('');
    substituirConteudo(html, motivo);
  }

  /** Colagem: sempre como texto puro, uma linha = um parágrafo (igual ao app Streamlit). */
  editor.addEventListener('paste', (e) => {
    const texto = (e.clipboardData || window.clipboardData)?.getData('text/plain');
    if (texto == null) return;
    e.preventDefault();
    const linhas = texto.split(/\r\n|\r|\n|\u2028|\u2029/).map((l) => l.replace(/\u00a0/g, ' ').trim()).filter(Boolean);
    log.info(`Colagem recebida: ${texto.length} caracteres, ${linhas.length} linha(s) com texto`);
    if (!linhas.length) return;
    if (linhas.length === 1) {
      document.execCommand('insertText', false, linhas[0]);
    } else if (editorVazio()) {
      definirParagrafosTexto(linhas, 'colagem em editor vazio');
      return;
    } else {
      document.execCommand('insertHTML', false, linhas.map((l) => `<p>${escaparHtml(l)}</p>`).join(''));
      normalizarEditor();
    }
    aposMudanca();
  });

  editor.addEventListener('drop', (e) => {
    // Arrastar texto de fora: trata como colagem de texto puro
    const texto = e.dataTransfer && e.dataTransfer.getData('text/plain');
    if (!texto) return;
    e.preventDefault();
    log.debug('Texto arrastado para o editor');
    document.execCommand('insertText', false, texto);
  });

  editor.addEventListener('input', () => aposMudanca());
  editor.addEventListener('blur', () => normalizarEditor());

  editor.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'h') { e.preventDefault(); alternarLocalizar(true); }
  });

  // ---------- Barra de ferramentas ----------
  document.querySelectorAll('.btn-ferr[data-cmd]').forEach((btn) => {
    btn.addEventListener('mousedown', (e) => e.preventDefault()); // não tira a seleção do editor
    btn.addEventListener('click', () => {
      const cmd = btn.dataset.cmd;
      editor.focus();
      const ok = document.execCommand(cmd, false, null);
      log.debug(`Comando "${cmd}" ${ok ? 'aplicado' : 'não suportado pelo navegador'}`);
      aposMudanca();
    });
  });

  function atualizarEstadoBotoes() {
    for (const cmd of ['bold', 'italic', 'underline']) {
      const b = document.querySelector(`.btn-ferr[data-cmd="${cmd}"]`);
      try { b.classList.toggle('ativo', editor.contains(window.getSelection().anchorNode) && document.queryCommandState(cmd)); } catch (e) { /* ignora */ }
    }
  }
  document.addEventListener('selectionchange', atualizarEstadoBotoes);

  /** Junta linhas quebradas no meio da frase (texto copiado de PDF). Mantém o título separado. */
  $('btnUnirLinhas').addEventListener('click', () => {
    normalizarEditor();
    const copia = editor.cloneNode(true);
    const ps = Array.from(copia.querySelectorAll(':scope > p'));
    const fimDeFrase = /[.!?:;…"”»)\]]$/;
    let unidos = 0;
    for (let i = 1; i < ps.length - 1; i++) {
      const atual = ps[i];
      if (!atual.parentNode) continue; // já foi unido ao anterior (a cópia não está no documento, então isConnected não serve)
      let prox = atual.nextElementSibling;
      while (prox && !fimDeFrase.test(atual.textContent.trim()) && prox.textContent.trim()) {
        const t = atual.textContent.trim();
        if (/-$/.test(t) && /^\p{Ll}/u.test(prox.textContent.trim())) {
          // Palavra hifenizada na quebra de linha: "admi-" + "nistração"
          removerUltimoHifen(atual);
          atual.append(...prox.childNodes);
        } else {
          atual.append(' ', ...prox.childNodes);
        }
        prox.remove();
        unidos++;
        prox = atual.nextElementSibling;
      }
    }
    log.info(`Unir linhas quebradas: ${unidos} junção(ões)`);
    if (!unidos) { aviso('Nenhuma linha quebrada encontrada.'); return; }
    substituirConteudo(copia.innerHTML, 'unir linhas quebradas');
    aviso(`${unidos} linha(s) unida(s). Ctrl+Z desfaz.`, 'ok');
  });

  function removerUltimoHifen(el) {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let ultimo = null;
    while (walker.nextNode()) if (walker.currentNode.textContent.trim()) ultimo = walker.currentNode;
    if (ultimo) ultimo.textContent = ultimo.textContent.replace(/-\s*$/, '');
  }

  $('btnRemoverVazios').addEventListener('click', () => {
    normalizarEditor();
    const copia = editor.cloneNode(true);
    let removidos = 0;
    copia.querySelectorAll(':scope > p').forEach((p) => { if (!p.textContent.trim()) { p.remove(); removidos++; } });
    log.info(`Remover vazios: ${removidos} parágrafo(s)`);
    if (!removidos) { aviso('Não há parágrafos vazios.'); return; }
    substituirConteudo(copia.innerHTML, 'remover parágrafos vazios');
    aviso(`${removidos} parágrafo(s) vazio(s) removido(s).`, 'ok');
  });

  // ---------- Localizar e substituir ----------
  function alternarLocalizar(abrir) {
    const painel = $('painelLocalizar');
    const mostrar = abrir ?? painel.hidden;
    painel.hidden = !mostrar;
    $('btnLocalizar').setAttribute('aria-expanded', String(mostrar));
    $('btnLocalizar').classList.toggle('ativo', mostrar);
    if (mostrar) {
      const sel = String(window.getSelection() || '').trim();
      if (sel && sel.length < 80) $('campoLocalizar').value = sel;
      $('campoLocalizar').focus();
      contarOcorrencias();
    }
  }
  $('btnLocalizar').addEventListener('click', () => alternarLocalizar());

  function regexLocalizar() {
    const termo = $('campoLocalizar').value;
    if (!termo) return null;
    return new RegExp(escaparRegex(termo), $('chkMaiusculas').checked ? 'g' : 'gi');
  }
  function contarOcorrencias() {
    const re = regexLocalizar();
    if (!re) { $('resultadoLocalizar').textContent = ''; return 0; }
    const n = (editor.textContent.match(re) || []).length;
    $('resultadoLocalizar').textContent = `${n} ocorrência(s)`;
    return n;
  }
  $('campoLocalizar').addEventListener('input', debounce(contarOcorrencias, 150));
  $('chkMaiusculas').addEventListener('change', contarOcorrencias);
  $('campoLocalizar').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); $('btnSubstituirTudo').click(); } if (e.key === 'Escape') alternarLocalizar(false); });
  $('campoSubstituir').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); $('btnSubstituirTudo').click(); } if (e.key === 'Escape') alternarLocalizar(false); });

  $('btnSubstituirTudo').addEventListener('click', () => {
    const re = regexLocalizar();
    if (!re) { aviso('Digite o que localizar.', 'alerta'); return; }
    const novo = $('campoSubstituir').value;
    const copia = editor.cloneNode(true);
    const walker = document.createTreeWalker(copia, NodeFilter.SHOW_TEXT);
    let total = 0;
    const nos = [];
    while (walker.nextNode()) nos.push(walker.currentNode);
    for (const no of nos) {
      const n = (no.textContent.match(re) || []).length;
      if (n) { total += n; no.textContent = no.textContent.replace(re, () => novo); }
    }
    log.info(`Substituir tudo: "${$('campoLocalizar').value}" → "${novo}" (${total} troca(s))`);
    if (!total) { aviso('Nada encontrado (trechos com formatação no meio da palavra não são localizados).', 'alerta', 6000); return; }
    substituirConteudo(copia.innerHTML, 'localizar e substituir');
    contarOcorrencias();
    aviso(`${total} substituição(ões). Ctrl+Z desfaz.`, 'ok');
  });

  // ---------- Depois de qualquer mudança ----------
  const salvarRascunho = debounce(() => {
    const html = editor.innerHTML;
    if (editorVazio()) { lsDel(LS.rascunho); $('estadoRascunho').textContent = ''; return; }
    if (lsSet(LS.rascunho, { html, salvoEm: Date.now() })) {
      $('estadoRascunho').textContent = 'Rascunho salvo neste navegador às ' + new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
      log.debug(`Rascunho salvo (${formatarBytes(html.length)})`);
    }
  }, 800);

  function aposMudanca() {
    atualizarPlaceholder();
    atualizarEstatisticas();
    atualizarNomeAutomatico();
    salvarRascunho();
  }

  function atualizarEstatisticas() {
    const paras = lerParagrafos();
    const texto = paras.map(textoDoParagrafo).join(' ');
    const palavras = texto ? texto.split(/\s+/).filter(Boolean).length : 0;
    $('estatisticas').textContent = `${paras.length} parágrafo(s) · ${palavras.toLocaleString('pt-BR')} palavra(s) · ${texto.length.toLocaleString('pt-BR')} caracteres`;
  }

  // ================================================================
  // NOME DO ARQUIVO
  // ================================================================
  let nomeEditadoManualmente = false;

  function nomeAutomatico() {
    const paras = lerParagrafos();
    const titulo = paras.length ? textoDoParagrafo(paras[0]) : '';
    return `${sanitizarTitulo(titulo)} - ${dataHoje()}.docx`;
  }
  function atualizarNomeAutomatico() {
    if (!nomeEditadoManualmente) $('campoNomeArquivo').value = editorVazio() ? '' : nomeAutomatico();
  }
  function nomeFinal() {
    let nome = $('campoNomeArquivo').value.trim() || nomeAutomatico();
    nome = nome.replace(/\.docx$/i, '');
    nome = sanitizarTitulo(nome, 150);
    return nome + '.docx';
  }
  $('campoNomeArquivo').addEventListener('input', () => {
    nomeEditadoManualmente = !!$('campoNomeArquivo').value.trim();
    log.debug(`Nome do arquivo ${nomeEditadoManualmente ? 'editado manualmente' : 'voltou ao automático'}`);
  });
  $('btnNomeAuto').addEventListener('click', () => {
    nomeEditadoManualmente = false;
    atualizarNomeAutomatico();
    log.debug('Nome do arquivo redefinido para o automático');
  });

  // ================================================================
  // GERAÇÃO DO .DOCX (docx.js) — mesma formatação do python-docx
  // ================================================================
  async function gerarDocx() {
    if (!window.docx) throw new Error('Biblioteca docx.js não carregou (assets/vendor/docx.min.js).');
    normalizarEditor();
    const paras = lerParagrafos();
    if (!paras.length) throw new Error('O documento está vazio.');
    const { Document, Packer, Paragraph, TextRun, AlignmentType, Footer, PageNumber } = window.docx;
    const t0 = performance.now();

    const paragrafos = paras.map((trechos, i) => new Paragraph({
      alignment: AlignmentType.JUSTIFIED,
      spacing: { before: DOC.espacoAntesDepoisTwips, after: DOC.espacoAntesDepoisTwips, line: 240 },
      children: trechos.map((t) => new TextRun({
        text: t.texto,
        font: DOC.fonte,
        size: DOC.tamanhoMeiosPontos,
        bold: i === 0 ? true : t.negrito || undefined,   // primeira linha = título em negrito
        italics: t.italico || undefined,
        underline: t.sublinhado ? {} : undefined,
      })),
    }));

    const doc = new Document({
      creator: 'Guarial',
      title: textoDoParagrafo(paras[0]).slice(0, 250),
      styles: {
        default: {
          document: {
            run: { font: DOC.fonte, size: DOC.tamanhoMeiosPontos }, // estilo Normal em Arial 16: o que for digitado depois no Word sai igual
          },
        },
      },
      sections: [{
        properties: {
          page: {
            size: { width: DOC.larguraA4, height: DOC.alturaA4 },
            margin: { top: DOC.margemVertical, bottom: DOC.margemVertical, left: DOC.margemLateral, right: DOC.margemLateral },
          },
        },
        footers: {
          default: new Footer({
            children: [new Paragraph({
              alignment: AlignmentType.RIGHT,
              spacing: { before: 0, after: 0 },
              children: [new TextRun({ children: [PageNumber.CURRENT], font: DOC.fonte, size: DOC.tamanhoRodapeMeiosPontos, color: DOC.corRodape })],
            })],
          }),
        },
        children: paragrafos,
      }],
    });

    const blob = await Packer.toBlob(doc);
    const nome = nomeFinal();
    log.info(`DOCX gerado: "${nome}"`, { paragrafos: paras.length, tamanho: formatarBytes(blob.size), ms: Math.round(performance.now() - t0) });
    return { blob, nome, titulo: textoDoParagrafo(paras[0]) };
  }

  function baixarBlob(blob, nome) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = nome;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  $('btnBaixar').addEventListener('click', () => comBotaoOcupado($('btnBaixar'), async () => {
    try {
      const { blob, nome } = await gerarDocx();
      baixarBlob(blob, nome);
      aviso(`Arquivo gerado: ${nome}`, 'ok');
    } catch (e) {
      log.error('Falha ao gerar/baixar o .docx', e.message);
      aviso(e.message, 'erro', 7000);
    }
  }));

  // Compartilhar (celular: manda direto para Gmail, WhatsApp, Drive… sem backend)
  (function prepararCompartilhar() {
    try {
      const teste = new File([''], 'teste.docx', { type: MIME_DOCX });
      if (navigator.canShare && navigator.canShare({ files: [teste] })) {
        $('btnCompartilhar').hidden = false;
        log.debug('Compartilhamento de arquivos disponível neste navegador');
      } else {
        log.debug('Compartilhamento de arquivos indisponível neste navegador (normal no computador)');
      }
    } catch (e) { log.debug('Web Share não suportado', e.message); }
  })();

  $('btnCompartilhar').addEventListener('click', () => comBotaoOcupado($('btnCompartilhar'), async () => {
    try {
      const { blob, nome, titulo } = await gerarDocx();
      const arquivo = new File([blob], nome, { type: MIME_DOCX });
      await navigator.share({ files: [arquivo], title: titulo });
      log.info('Arquivo entregue ao menu de compartilhamento do sistema');
    } catch (e) {
      if (e.name === 'AbortError') { log.debug('Compartilhamento cancelado pelo usuário'); return; }
      log.error('Falha ao compartilhar', e.message);
      aviso('Não foi possível compartilhar: ' + e.message, 'erro', 7000);
    }
  }));

  // ================================================================
  // BACKEND (Google Apps Script)
  // ================================================================
  async function chamarBackend(acao, dados = {}, { timeoutMs = 60000, cfg = Config.ler() } = {}) {
    if (!cfg.url) throw new Error('Backend não configurado. Abra ⚙️ Configurações e informe a URL do Apps Script.');
    if (!RE_URL_BACKEND.test(cfg.url)) {
      throw new Error('A URL do backend deve ser a de uma implantação do Apps Script, terminando em /exec.');
    }
    if (!cfg.chave) throw new Error('Informe a chave de acesso em ⚙️ Configurações.');

    const controle = new AbortController();
    const timer = setTimeout(() => controle.abort(), timeoutMs);
    const t0 = performance.now();
    log.info(`→ Backend: ação "${acao}"`, Object.fromEntries(Object.entries(dados).map(([k, v]) => [k, typeof v === 'string' && v.length > 120 ? `[${v.length} caracteres]` : v])));
    let resp;
    try {
      // Corpo em text/plain: requisição "simples", sem preflight de CORS (o Apps Script não responde OPTIONS)
      resp = await fetch(cfg.url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ acao, chave: cfg.chave, ...dados }),
        redirect: 'follow',
        credentials: 'omit',
        signal: controle.signal,
      });
    } catch (e) {
      if (e.name === 'AbortError') throw new Error(`O backend não respondeu em ${timeoutMs / 1000} s.`);
      log.error('Falha de rede ao chamar o backend', e.message);
      throw new Error('Não foi possível falar com o backend. Confira a URL e se a implantação está com acesso para "Qualquer pessoa".');
    } finally { clearTimeout(timer); }

    const texto = await resp.text();
    const ms = Math.round(performance.now() - t0);
    let json;
    try { json = JSON.parse(texto); } catch (e) {
      log.error(`Resposta não-JSON do backend (HTTP ${resp.status}, ${ms} ms)`, texto.slice(0, 300));
      throw new Error('Resposta inesperada do backend. Provável causa: implantação sem acesso para "Qualquer pessoa" ou URL de teste (/dev) em vez de /exec.');
    }
    log.info(`← Backend: "${acao}" ${json.ok ? 'OK' : 'ERRO'} em ${ms} ms`, json.ok ? Object.fromEntries(Object.entries(json).filter(([k]) => k !== 'html')) : json.erro);
    if (!json.ok) throw new Error(json.erro || 'Erro desconhecido no backend.');
    return json;
  }

  // ================================================================
  // EXTRAÇÃO DE ARTIGO
  //
  // 1. Limpa o HTML: tira legendas, mídia, menus e transforma links DENTRO de parágrafos em texto
  //    (a Readability descarta parágrafos com muitos links: no G1 isso fazia sumir até o 1º parágrafo).
  // 2. Mozilla Readability identifica o corpo da matéria.
  // 3. Recuperação: percorre o corpo da matéria no HTML original, NA ORDEM, e traz de volta
  //    parágrafos reais que a Readability deixou de fora.
  // 4. Filtro de "lixo": chamadas ("Agora no g1", "Leia também"…), créditos de foto etc.
  // 5. Metadados: subtítulo, autor, veículo e data (Readability + dados estruturados + meta tags).
  // ================================================================
  const SELETOR_TEXTO = TAGS_DE_TEXTO.join(',');
  const RE_CLASSE_LIXO = /related|recommend|newsletter|share|social|comment|(^|[\s_-])ads?([\s_-]|$)|banner|promo|leia-?tambem|veja-?tambem|saiba-?mais|outbrain|taboola|footer|header|(^|\s)nav|menu|breadcrumb|tags?-?list|byline|author|autor|publication-data|signature|media|caption|legenda|credit|credito/i;
  const RE_TEXTO_LIXO = /^(agora no g1|assista( ao próximo)?|leia (também|mais)|veja (também|mais)|saiba mais|vídeos?( em alta)?:?$|publicidade$|continua (depois|após) (da )?publicidade|siga .{1,40} n[oa]s? |clique aqui|receba as notícias|📲|🔔|📱)/i;
  const RE_CREDITO_FOTO = /—\s*Foto:|(^|\s)(Foto|Imagem|Crédito):\s*[^.]{0,80}$/i;

  function nomesDoSite(doc, url) {
    const nomes = [];
    for (const seletor of ['meta[property="og:site_name"]', 'meta[name="application-name"]']) {
      const c = doc.querySelector(seletor)?.getAttribute('content')?.trim();
      if (c) nomes.push(c);
    }
    try { const host = new URL(url).hostname.replace(/^www\./, ''); if (host) nomes.push(host); } catch (e) { /* ignora */ }
    return nomes;
  }

  function removerNomeDoSite(titulo, nomes) {
    for (const nome of nomes) {
      const novo = titulo.replace(new RegExp(`\\s+[|\\-–—:]\\s+${escaparRegex(nome)}\\s*$`, 'i'), '').trim();
      if (novo && novo !== titulo) return novo;
    }
    return titulo;
  }

  function textoDoElemento(el) {
    const c = el.cloneNode(true);
    c.querySelectorAll('br').forEach((br) => br.replaceWith(' '));
    return normalizarEspacos(c.textContent || '');
  }

  const chaveBloco = (s) => normalizarEspacos(s).slice(0, 60).toLowerCase();
  const folhasDeTexto = (raiz) => [...raiz.querySelectorAll(SELETOR_TEXTO)].filter((t) => !t.querySelector(SELETOR_TEXTO));
  const classeDe = (el) => (typeof el.className === 'string' ? el.className : '');

  /** Cópia do documento sem mídia/menus e com os links de dentro do texto convertidos em texto simples. */
  function prepararDocumento(doc) {
    const c = doc.cloneNode(true);
    let removidos = 0;
    c.querySelectorAll('script,style,noscript,template,figcaption,figure,picture,video,audio,iframe,aside,nav,form,button,svg,dialog').forEach((e) => { e.remove(); removidos++; });
    let links = 0;
    c.querySelectorAll('p a, li a, blockquote a, h2 a, h3 a, h4 a').forEach((a) => { a.replaceWith(c.createTextNode(a.textContent)); links++; });
    log.debug('Documento preparado para a extração', { elementosRemovidos: removidos, linksConvertidosEmTexto: links });
    return c;
  }

  function ancestralComum(els) {
    if (!els.length) return null;
    let anc = els[0];
    while (anc && !els.every((e) => anc.contains(e))) anc = anc.parentElement;
    return anc;
  }

  function dentroDeLixo(el, limite) {
    for (let e = el; e && e !== limite; e = e.parentElement) {
      if (RE_CLASSE_LIXO.test(classeDe(e)) || RE_CLASSE_LIXO.test(e.id || '')) return true;
    }
    return false;
  }

  // ---------- Metadados ----------
  function lerDadosEstruturados(doc) {
    const itens = [];
    for (const s of doc.querySelectorAll('script[type="application/ld+json"]')) {
      try {
        const j = JSON.parse(s.textContent);
        for (const x of [].concat(j)) itens.push(...(x && x['@graph'] ? x['@graph'] : [x]));
      } catch (e) { /* JSON-LD malformado: ignora */ }
    }
    return itens.find((x) => x && /Article|Posting|Report/i.test([].concat(x['@type'] || '').join(','))) || null;
  }

  function nomesDeAutores(valor) {
    return [].concat(valor || []).map((a) => (typeof a === 'string' ? a : a && a.name)).filter((n) => n && !/^https?:/i.test(n));
  }

  function formatarData(bruta) {
    if (!bruta) return '';
    const d = new Date(bruta);
    if (isNaN(d)) return normalizarEspacos(String(bruta)).slice(0, 40);
    const dia = d.toLocaleDateString('pt-BR', { timeZone: 'America/Sao_Paulo' });
    const temHora = /T\d{2}:\d{2}/.test(String(bruta));
    if (!temHora) return dia;
    const hora = d.toLocaleTimeString('pt-BR', { timeZone: 'America/Sao_Paulo', hour: '2-digit', minute: '2-digit' }).replace(':', 'h');
    return `${dia} às ${hora}`;
  }

  function extrairMetadados(doc, artigo, url, titulo) {
    const meta = (...nomes) => {
      for (const n of nomes) {
        const v = doc.querySelector(`meta[property="${n}"],meta[name="${n}"],meta[itemprop="${n}"]`)?.getAttribute('content')?.trim();
        if (v) return v;
      }
      return '';
    };
    const ld = lerDadosEstruturados(doc);
    const fontes = {};

    // Subtítulo (linha fina): elemento explícito → alternativeHeadline → description/og:description (= excerpt da Readability)
    let subtitulo = textoDoElemento(doc.querySelector('[itemprop="alternativeHeadline"], h2.content-head__subtitle, .subtitle, .subtitulo, .linha-fina, .article-subtitle, .c-subtitle, header h2') || doc.createElement('i'));
    fontes.subtitulo = subtitulo ? 'elemento da página' : '';
    if (!subtitulo && ld && ld.alternativeHeadline) { subtitulo = normalizarEspacos(ld.alternativeHeadline); fontes.subtitulo = 'dados estruturados'; }
    if (!subtitulo) { subtitulo = normalizarEspacos(meta('og:description', 'description', 'twitter:description') || ld?.description || ''); fontes.subtitulo = subtitulo ? 'meta description' : ''; }
    if (subtitulo === titulo || subtitulo.length > 400) subtitulo = '';

    // Autor: Readability → dados estruturados → meta → elemento "Por …"
    let autor = normalizarEspacos(artigo?.byline || '');
    fontes.autor = autor ? 'Readability' : '';
    if (!autor && ld) { autor = nomesDeAutores(ld.author).join(', '); fontes.autor = autor ? 'dados estruturados' : ''; }
    if (!autor) { const m = meta('author', 'article:author', 'parsely-author', 'sailthru.author'); if (m && !/^https?:/i.test(m)) { autor = m; fontes.autor = 'meta author'; } }
    if (!autor) {
      const el = doc.querySelector('[itemprop="author"], [rel="author"], .content-publication-data__from, [class*="byline"], [class*="author-name"], [class*="autor"], [class*="author"]');
      const t = el ? textoDoElemento(el) : '';
      if (t && t.length <= 160) { autor = t; fontes.autor = 'elemento da página'; }
    }
    if (autor && !/^por\s/i.test(autor)) autor = 'Por ' + autor;

    // Veículo
    const veiculo = normalizarEspacos(artigo?.siteName || meta('og:site_name', 'application-name') || ld?.publisher?.name || (() => { try { return new URL(url).hostname.replace(/^www\./, ''); } catch (e) { return ''; } })());

    // Data de publicação
    let dataBruta = artigo?.publishedTime || ld?.datePublished || meta('article:published_time', 'datePublished', 'date', 'pubdate', 'publishdate', 'DC.date.issued');
    fontes.data = artigo?.publishedTime ? 'Readability' : ld?.datePublished ? 'dados estruturados' : dataBruta ? 'meta' : '';
    if (!dataBruta) {
      const t = doc.querySelector('[itemprop="datePublished"], article time[datetime], time[datetime]');
      dataBruta = t ? (t.getAttribute('datetime') || t.getAttribute('content') || '') : '';
      fontes.data = dataBruta ? 'elemento <time>' : '';
    }
    const data = formatarData(dataBruta);

    log.info('Metadados encontrados', { subtitulo: subtitulo ? subtitulo.slice(0, 60) + '…' : '(nenhum)', autor: autor || '(nenhum)', veiculo, data: data || '(nenhuma)', fontes });
    return { subtitulo, autor, veiculo, data };
  }

  /**
   * Extrai a matéria de um HTML. Devolve { titulo, subtitulo, autor, veiculo, data, blocos[] }.
   * Os blocos já vêm limpos e na ordem do site (itens de lista com "• ").
   */
  function extrairArtigoDoHtml(html, url) {
    if (!window.Readability) throw new Error('Biblioteca Readability não carregou (assets/vendor/Readability.min.js).');
    const t0 = performance.now();
    // DOMParser cria um documento inerte: scripts da página NÃO são executados
    const docBruto = new DOMParser().parseFromString(html, 'text/html');
    const base = prepararDocumento(docBruto);

    const artigo = new Readability(base.cloneNode(true), { charThreshold: 300 }).parse();
    log.debug('Readability concluído', { temArtigo: !!artigo, titulo: artigo?.title, tamanhoConteudo: artigo?.content?.length, siteName: artigo?.siteName, byline: artigo?.byline, publishedTime: artigo?.publishedTime });
    const nomes = nomesDoSite(docBruto, url);

    // Título: Readability → <h1> → <title>
    let titulo = (artigo?.title || '').trim();
    if (!titulo) titulo = textoDoElemento(docBruto.querySelector('h1') || docBruto.createElement('i'));
    if (!titulo && docBruto.title) titulo = docBruto.title.trim().split(/\s+[|\-–—]\s+/)[0].trim();
    titulo = removerNomeDoSite(normalizarEspacos(titulo), nomes);

    // Blocos que a Readability escolheu
    const conteudo = new DOMParser().parseFromString(artigo?.content || '', 'text/html');
    const daReadability = folhasDeTexto(conteudo.body);
    const chaves = new Set(daReadability.map((t) => chaveBloco(t.textContent)));

    // Recuperação: acha o corpo da matéria no documento e percorre na ordem original
    const casados = folhasDeTexto(base.body).filter((t) => chaves.has(chaveBloco(t.textContent)));
    let corpo = ancestralComum(casados);
    const artigoAncestral = corpo && corpo.closest('article,[itemprop="articleBody"]');
    if (artigoAncestral && artigoAncestral !== base.body) corpo = artigoAncestral;
    const usarRecuperacao = !!corpo && corpo !== base.body && corpo !== base.documentElement && casados.length >= 3;

    const elementos = [];
    const recuperados = [];
    if (usarRecuperacao) {
      for (const t of folhasDeTexto(corpo)) {
        const txt = textoDoElemento(t);
        if (!txt) continue;
        if (chaves.has(chaveBloco(txt))) { elementos.push(t); continue; }
        if (t.nodeName === 'P' && txt.length >= 80 && /[.!?:;"”)»]$/.test(txt) && !dentroDeLixo(t, corpo)) {
          elementos.push(t);
          recuperados.push(txt.slice(0, 60));
        }
      }
    } else {
      elementos.push(...daReadability);
    }

    // Texto final, sem lixo e sem repetições
    const blocos = [];
    const descartados = [];
    for (const t of elementos) {
      let texto = textoDoElemento(t);
      if (!texto) continue;
      if (RE_TEXTO_LIXO.test(texto) || RE_CREDITO_FOTO.test(texto)) { descartados.push(texto.slice(0, 50)); continue; }
      if (t.nodeName === 'LI' || t.closest('li')) texto = '• ' + texto;
      if (texto === titulo || blocos[blocos.length - 1] === texto) continue;
      blocos.push(texto);
    }

    const metadados = extrairMetadados(docBruto, artigo, url, titulo);
    // Se o subtítulo também apareceu como 1º bloco do texto, não repete
    if (metadados.subtitulo && blocos.length && chaveBloco(blocos[0]) === chaveBloco(metadados.subtitulo)) blocos.shift();

    log.info(`Extração concluída: ${blocos.length} bloco(s) em ${Math.round(performance.now() - t0)} ms`, {
      titulo, daReadability: daReadability.length, recuperacao: usarRecuperacao ? `${recuperados.length} parágrafo(s) recuperado(s)` : 'não aplicada',
      corpo: corpo ? `${corpo.nodeName}.${classeDe(corpo).slice(0, 40)}` : null, descartadosComoLixo: descartados.length,
    });
    if (recuperados.length) log.debug('Parágrafos recuperados', recuperados);
    if (descartados.length) log.debug('Blocos descartados (chamadas/créditos)', descartados);
    return { titulo, ...metadados, blocos };
  }

  /** Monta o HTML do editor: título, (subtítulo em itálico e linha de autoria), corpo. */
  function htmlDoArtigo(a, incluirMetadados) {
    const partes = [];
    if (a.titulo) partes.push(`<p>${escaparHtml(a.titulo)}</p>`);
    if (incluirMetadados) {
      if (a.subtitulo) partes.push(`<p><i>${escaparHtml(a.subtitulo)}</i></p>`);
      const linha = [a.autor, a.veiculo, a.data].filter(Boolean).join(' | ');
      if (linha) partes.push(`<p>${escaparHtml(linha)}</p>`);
    }
    for (const b of a.blocos) partes.push(`<p>${escaparHtml(b)}</p>`);
    return partes.join('');
  }

  /** Compatibilidade/testes: devolve só a lista de parágrafos em texto (título primeiro). */
  function extrairParagrafosDoHtml(html, url, incluirMetadados = false) {
    const a = extrairArtigoDoHtml(html, url);
    const linha = [a.autor, a.veiculo, a.data].filter(Boolean).join(' | ');
    return [a.titulo, ...(incluirMetadados ? [a.subtitulo, linha] : []), ...a.blocos].filter(Boolean);
  }

  const chkMetadados = $('chkMetadados');
  chkMetadados.checked = lsGet(LS.metadados, true);
  chkMetadados.addEventListener('change', () => {
    lsSet(LS.metadados, chkMetadados.checked);
    log.debug(`Incluir subtítulo/autor/veículo/data: ${chkMetadados.checked ? 'sim' : 'não'}`);
  });

  $('formUrl').addEventListener('submit', (e) => {
    e.preventDefault();
    comBotaoOcupado($('btnExtrair'), async () => {
      let url = $('campoUrl').value.trim();
      if (!url) { aviso('Cole uma URL para extrair.', 'alerta'); return; }
      if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
      try { new URL(url); } catch (err) { aviso('URL inválida.', 'erro'); return; }

      if (!editorVazio() && !confirm('O editor já tem texto. Substituir pelo conteúdo da URL? (Ctrl+Z desfaz)')) {
        log.debug('Extração cancelada pelo usuário (editor não vazio)');
        return;
      }
      try {
        aviso('Buscando a página…');
        const r = await chamarBackend('extrair', { url }, { timeoutMs: 45000 });
        log.debug(`HTML recebido: ${formatarBytes(r.html.length)}, charset ${r.charset}, HTTP ${r.status}`);
        const artigo = extrairArtigoDoHtml(r.html, url);
        if (artigo.blocos.length < 1) {
          log.warn('Pouco ou nenhum conteúdo extraído', { blocos: artigo.blocos.length });
          aviso('A página respondeu, mas não deu para extrair o texto (paywall, bloqueio anti-bot ou página só em JavaScript).', 'alerta', 8000);
          if (!artigo.titulo) return;
        }
        substituirConteudo(htmlDoArtigo(artigo, chkMetadados.checked), 'extração de ' + url);
        fonteAtual = { url, titulo: artigo.titulo };
        lsSet(LS.fonte, fonteAtual);
        nomeEditadoManualmente = false;
        atualizarNomeAutomatico();
        aviso(`Texto extraído: ${artigo.blocos.length} parágrafo(s). Revise abaixo.`, 'ok');
      } catch (err) {
        log.error('Falha na extração', err.message);
        aviso(err.message, 'erro', 8000);
      }
    });
  });

  // ================================================================
  // E-MAIL
  // ================================================================
  function blobParaBase64(blob) {
    return new Promise((resolve, reject) => {
      const leitor = new FileReader();
      leitor.onload = () => resolve(String(leitor.result).split(',')[1] || '');
      leitor.onerror = () => reject(leitor.error);
      leitor.readAsDataURL(blob);
    });
  }

  $('formEmail').addEventListener('submit', (e) => {
    e.preventDefault();
    comBotaoOcupado($('btnEmail'), async () => {
      const para = $('campoEmail').value.trim();
      if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(para)) { aviso('Informe um e-mail válido.', 'alerta'); $('campoEmail').focus(); return; }
      try {
        const { blob, nome, titulo } = await gerarDocx();
        if (blob.size > LIMITE_EMAIL_BYTES) throw new Error(`Arquivo grande demais para e-mail (${formatarBytes(blob.size)}).`);
        const base64 = await blobParaBase64(blob);
        const origem = fonteAtual && fonteAtual.titulo === titulo ? fonteAtual.url : '';
        await chamarBackend('email', { para, assunto: titulo.slice(0, 200), nomeArquivo: nome, base64, origem }, { timeoutMs: 60000 });
        aviso(`Enviado para ${para} ✔`, 'ok', 6000);
      } catch (err) {
        log.error('Falha no envio por e-mail', err.message);
        aviso(err.message, 'erro', 8000);
      }
    });
  });

  // ================================================================
  // DIÁLOGO DE CONFIGURAÇÕES
  // ================================================================
  const dlg = $('dlgConfig');
  function abrirConfig() {
    const cfg = Config.ler();
    $('cfgUrl').value = cfg.url;
    $('cfgChave').value = cfg.chave;
    $('cfgEmailPadrao').value = cfg.emailPadrao;
    $('resultadoTeste').textContent = '';
    if (typeof dlg.showModal === 'function') dlg.showModal(); else dlg.setAttribute('open', '');
    log.debug('Configurações abertas');
  }
  function cfgDoFormulario() {
    return { url: $('cfgUrl').value.trim(), chave: $('cfgChave').value.trim(), emailPadrao: $('cfgEmailPadrao').value.trim() };
  }
  $('btnConfig').addEventListener('click', abrirConfig);
  $('btnCancelarConfig').addEventListener('click', () => dlg.close());
  $('btnSalvarConfig').addEventListener('click', () => {
    const cfg = cfgDoFormulario();
    Config.salvar(cfg);
    if (cfg.emailPadrao && !$('campoEmail').value) $('campoEmail').value = cfg.emailPadrao;
    atualizarDicaEmail();
    dlg.close();
    aviso('Configurações salvas neste navegador.', 'ok');
  });
  $('btnMostrarChave').addEventListener('click', () => {
    const campo = $('cfgChave');
    const mostrar = campo.type === 'password';
    campo.type = mostrar ? 'text' : 'password';
    $('btnMostrarChave').setAttribute('aria-pressed', String(mostrar));
  });
  $('btnTestarBackend').addEventListener('click', () => comBotaoOcupado($('btnTestarBackend'), async () => {
    const saida = $('resultadoTeste');
    saida.textContent = 'Testando…';
    try {
      const r = await chamarBackend('ping', {}, { timeoutMs: 30000, cfg: cfgDoFormulario() });
      saida.textContent = `✅ Conectado. Backend versão ${r.versao}. Destinos de e-mail liberados: ${r.destinatarios || '—'}`;
    } catch (e) {
      saida.textContent = '❌ ' + e.message;
    }
  }));

  function atualizarDicaEmail() {
    const cfg = Config.ler();
    $('dicaEmail').textContent = cfg.url
      ? 'Enviado pelo seu backend no Apps Script, a partir da sua conta Google, só para os destinos liberados nele.'
      : 'Para enviar por e-mail, configure o backend em ⚙️ Configurações (instruções no README do repositório).';
  }

  // ================================================================
  // ADICIONAR DISPOSITIVO (QR CODE / LINK DE CONFIGURAÇÃO)
  //
  // O link tem o formato  https://…/Guarial/#cfg=<base64url de {"v":1,"u":URL,"k":CHAVE,"e":EMAIL}>
  // Tudo vai depois do "#": essa parte da URL NUNCA é enviada a servidor nenhum (nem ao GitHub),
  // fica só no navegador. Ao abrir, a página lê, pede confirmação, salva e apaga o "#cfg=…" da barra.
  // ================================================================
  const RE_URL_BACKEND = /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/;
  const QR_SEGUNDOS = 120;
  let qrTimer = null;
  let qrLinkAtual = '';

  function base64urlCodificar(texto) {
    const bytes = new TextEncoder().encode(texto);
    let bin = '';
    for (const b of bytes) bin += String.fromCharCode(b);
    return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  function base64urlDecodificar(b64) {
    const normal = b64.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((b64.length + 3) % 4);
    const bin = atob(normal);
    return new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0)));
  }

  function montarLinkDeConfiguracao(cfg) {
    const pacote = { v: 1, u: cfg.url, k: cfg.chave };
    if (cfg.emailPadrao) pacote.e = cfg.emailPadrao;
    const base = location.origin + location.pathname; // sem ?query e sem #hash atuais
    return `${base}#cfg=${base64urlCodificar(JSON.stringify(pacote))}`;
  }

  function mascararChave(chave) {
    return chave.length <= 8 ? '••••' : `${chave.slice(0, 4)}••••••${chave.slice(-4)} (${chave.length} caracteres)`;
  }

  function ocultarQr(motivo) {
    clearInterval(qrTimer);
    qrTimer = null;
    qrLinkAtual = '';
    if (!$('areaQr').hidden) log.info(`QR code de configuração ocultado${motivo ? ' (' + motivo + ')' : ''}`);
    $('caixaQr').replaceChildren(); // tira o QR (e a chave) do DOM
    $('areaQr').hidden = true;
    $('btnGerarQr').textContent = 'Mostrar QR code';
  }

  $('btnGerarQr').addEventListener('click', () => {
    if (!$('areaQr').hidden) { ocultarQr('pelo botão'); return; }
    const cfg = cfgDoFormulario();
    if (!RE_URL_BACKEND.test(cfg.url) || cfg.chave.length < 16) {
      aviso('Preencha (e de preferência teste) a URL do backend e a chave antes de gerar o QR code.', 'alerta', 7000);
      log.warn('QR code não gerado: URL ou chave ausente/inválida', { urlValida: RE_URL_BACKEND.test(cfg.url), tamanhoChave: cfg.chave.length });
      return;
    }
    if (typeof window.qrcode !== 'function') {
      aviso('Biblioteca de QR code não carregou. Recarregue a página.', 'erro');
      log.error('qrcode.min.js não carregou');
      return;
    }
    const t0 = performance.now();
    qrLinkAtual = montarLinkDeConfiguracao(cfg);
    const qr = window.qrcode(0, 'M'); // versão automática, correção de erro média
    qr.addData(qrLinkAtual, 'Byte');
    qr.make();
    // SVG gerado localmente pela biblioteca (nenhum serviço externo); sempre preto sobre branco
    $('caixaQr').innerHTML = qr.createSvgTag({ cellSize: 4, margin: 4, scalable: true });
    $('areaQr').hidden = false;
    $('btnGerarQr').textContent = 'Ocultar QR code';
    log.info('QR code de configuração gerado', {
      tamanhoLink: qrLinkAtual.length, modulos: qr.getModuleCount(), ms: Math.round(performance.now() - t0),
      chave: mascararChave(cfg.chave), email: cfg.emailPadrao || '(nenhum)',
    });

    let restante = QR_SEGUNDOS;
    $('contagemQr').textContent = restante;
    clearInterval(qrTimer);
    qrTimer = setInterval(() => {
      restante--;
      $('contagemQr').textContent = restante;
      if (restante <= 0) ocultarQr('tempo esgotado');
    }, 1000);
  });

  $('btnOcultarQr').addEventListener('click', () => ocultarQr('pelo botão'));
  $('btnCopiarLinkQr').addEventListener('click', async () => {
    if (!qrLinkAtual) return;
    try {
      await navigator.clipboard.writeText(qrLinkAtual);
      aviso('Link copiado. Ele contém a sua chave: envie só para você mesmo.', 'alerta', 7000);
      log.info('Link de configuração copiado para a área de transferência');
    } catch (e) {
      aviso('Não foi possível copiar: ' + e.message, 'erro');
      log.warn('Falha ao copiar link de configuração', e.message);
    }
  });
  dlg.addEventListener('close', () => ocultarQr('configurações fechadas'));

  // ---------- Receber a configuração (abrir o link do QR code) ----------
  const dlgImportar = $('dlgImportar');
  let configRecebida = null;

  function limparHashDaBarra() {
    try {
      history.replaceState(null, '', location.pathname + location.search);
      log.debug('Trecho #cfg= removido da barra de endereço e do histórico');
    } catch (e) {
      location.hash = '';
      log.warn('history.replaceState falhou; hash limpo com location.hash', e.message);
    }
  }

  function processarLinkDeConfiguracao() {
    const hash = location.hash || '';
    if (!hash.startsWith('#cfg=')) return;
    log.info('Link de configuração detectado no endereço');
    const bruto = hash.slice(5);
    limparHashDaBarra(); // a chave sai da barra imediatamente, aceitando ou não

    let pacote;
    try {
      pacote = JSON.parse(base64urlDecodificar(bruto));
    } catch (e) {
      log.error('Link de configuração corrompido', e.message);
      aviso('O link de configuração está incompleto ou corrompido. Gere um novo QR code.', 'erro', 8000);
      return;
    }
    const recebida = { url: String(pacote.u || '').trim(), chave: String(pacote.k || '').trim(), emailPadrao: String(pacote.e || '').trim() };
    log.debug('Configuração recebida', { versao: pacote.v, url: recebida.url, chave: mascararChave(recebida.chave), email: recebida.emailPadrao || '(nenhum)' });

    if (pacote.v !== 1 || !RE_URL_BACKEND.test(recebida.url) || recebida.chave.length < 16) {
      log.error('Link de configuração inválido', { versao: pacote.v, urlValida: RE_URL_BACKEND.test(recebida.url), tamanhoChave: recebida.chave.length });
      aviso('O link de configuração não é válido. Gere um novo QR code em ⚙️ Configurações.', 'erro', 8000);
      return;
    }

    const atual = Config.ler();
    if (atual.url === recebida.url && atual.chave === recebida.chave) {
      log.info('Este navegador já tem exatamente essa configuração; nada a fazer');
      aviso('Este navegador já estava configurado com esse backend. ✔', 'ok');
      return;
    }

    configRecebida = recebida;
    $('importUrl').textContent = recebida.url.replace(/^(https:\/\/script\.google\.com\/macros\/s\/)(.{6}).*(.{6}\/exec)$/, '$1$2…$3');
    $('importChave').textContent = mascararChave(recebida.chave);
    $('importEmail').textContent = recebida.emailPadrao || '(nenhum)';
    $('importAvisoSubstituir').hidden = !atual.url;
    if (typeof dlgImportar.showModal === 'function') dlgImportar.showModal(); else dlgImportar.setAttribute('open', '');
  }

  $('btnImportarCancelar').addEventListener('click', () => {
    log.info('Configuração recebida descartada pelo usuário');
    configRecebida = null;
    dlgImportar.close();
  });

  $('btnImportarConfirmar').addEventListener('click', () => comBotaoOcupado($('btnImportarConfirmar'), async () => {
    if (!configRecebida) { dlgImportar.close(); return; }
    const cfg = configRecebida;
    configRecebida = null;
    Config.salvar(cfg);
    if (cfg.emailPadrao) $('campoEmail').value = cfg.emailPadrao;
    atualizarDicaEmail();
    dlgImportar.close();
    aviso('Configuração salva. Testando a conexão…');
    try {
      const r = await chamarBackend('ping', {}, { timeoutMs: 30000, cfg });
      aviso(`✅ Este dispositivo está pronto. Backend v${r.versao}.`, 'ok', 6000);
    } catch (e) {
      log.error('Configuração salva, mas o teste falhou', e.message);
      aviso('Configuração salva, mas o teste falhou: ' + e.message, 'erro', 9000);
    }
  }));

  // ================================================================
  // TEMA (claro / escuro / automático) — a lógica fica em assets/tema.js
  // ================================================================
  const ROTULOS_TEMA = {
    auto: { icone: '🌓', texto: 'automático (segue o sistema)' },
    escuro: { icone: '🌙', texto: 'escuro' },
    claro: { icone: '☀️', texto: 'claro' },
  };
  function atualizarBotaoTema() {
    if (!window.GuarialTema) return;
    const pref = window.GuarialTema.preferencia();
    const r = ROTULOS_TEMA[pref] || ROTULOS_TEMA.auto;
    $('btnTema').textContent = r.icone;
    $('btnTema').title = `Tema: ${r.texto}. Clique para trocar.`;
  }
  $('btnTema').addEventListener('click', () => {
    if (!window.GuarialTema) { log.error('assets/tema.js não carregou'); return; }
    const pref = window.GuarialTema.alternar();
    atualizarBotaoTema();
    const r = ROTULOS_TEMA[pref] || ROTULOS_TEMA.auto;
    log.info(`Tema alterado para "${pref}" (aplicado: ${window.GuarialTema.atual()})`);
    aviso(`${r.icone} Tema ${r.texto}`, 'info', 2500);
  });
  document.addEventListener('guarial:tema', (e) => log.debug('Tema aplicado', e.detail));

  // ================================================================
  // NOVO DOCUMENTO / LOG
  // ================================================================
  $('btnNovo').addEventListener('click', () => {
    if (!editorVazio() && !confirm('Começar um documento novo? (Ctrl+Z desfaz)')) return;
    substituirConteudo('<p><br></p>', 'novo documento');
    fonteAtual = null;
    lsDel(LS.fonte);
    $('campoUrl').value = '';
    nomeEditadoManualmente = false;
    atualizarNomeAutomatico();
    editor.focus();
  });

  $('chkLogDetalhado').addEventListener('change', () => {
    Log.detalhado = $('chkLogDetalhado').checked;
    lsSet(LS.logDetalhado, Log.detalhado);
    Log.render();
  });
  $('btnCopiarLog').addEventListener('click', async () => {
    try { await navigator.clipboard.writeText(Log.texto()); aviso('Log copiado.', 'ok'); } catch (e) { aviso('Não foi possível copiar: ' + e.message, 'erro'); }
  });
  $('btnLimparLog').addEventListener('click', () => { Log.linhas = []; Log.render(); });

  // ================================================================
  // INICIALIZAÇÃO
  // ================================================================
  (function iniciar() {
    $('versao').textContent = 'v' + VERSAO;
    Log.detalhado = lsGet(LS.logDetalhado, true);
    $('chkLogDetalhado').checked = Log.detalhado;
    try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) { /* ignora */ }

    log.info(`Guarial v${VERSAO} iniciado`, { navegador: navigator.userAgent.slice(0, 120) });
    log.debug('Bibliotecas', { docx: !!window.docx, Readability: !!window.Readability, DOMPurify: !!window.DOMPurify, qrcode: typeof window.qrcode === 'function', tema: !!window.GuarialTema });
    for (const [nome, ok] of [['docx.js', !!window.docx], ['Readability', !!window.Readability], ['DOMPurify', !!window.DOMPurify], ['qrcode', typeof window.qrcode === 'function'], ['tema.js', !!window.GuarialTema]]) {
      if (!ok) { log.error(`Biblioteca ${nome} não carregou`); aviso(`Falha ao carregar ${nome}. Recarregue a página.`, 'erro', 10000); }
    }

    // Restaura o rascunho, limpando qualquer HTML fora do permitido
    const rascunho = lsGet(LS.rascunho, null);
    if (rascunho && rascunho.html && window.DOMPurify) {
      editor.innerHTML = window.DOMPurify.sanitize(rascunho.html, { ALLOWED_TAGS: ['p', 'b', 'strong', 'i', 'em', 'u', 'br'], ALLOWED_ATTR: [] });
      normalizarEditor();
      const quando = new Date(rascunho.salvoEm).toLocaleString('pt-BR');
      log.info(`Rascunho restaurado (salvo em ${quando})`);
      $('estadoRascunho').textContent = 'Rascunho restaurado de ' + quando;
    } else {
      editor.innerHTML = '<p><br></p>';
    }

    const cfg = Config.ler();
    if (cfg.emailPadrao) $('campoEmail').value = cfg.emailPadrao;
    log.debug('Configuração carregada', { backend: cfg.url ? 'configurado' : 'não configurado', temChave: !!cfg.chave });
    atualizarDicaEmail();
    atualizarPlaceholder();
    atualizarEstatisticas();
    atualizarNomeAutomatico();
    atualizarBotaoTema();
    if (window.GuarialTema) log.debug('Tema', { preferencia: window.GuarialTema.preferencia(), aplicado: window.GuarialTema.atual() });

    // Link de configuração vindo do QR code (#cfg=…)
    processarLinkDeConfiguracao();
    window.addEventListener('hashchange', processarLinkDeConfiguracao);

    // Permite abrir já com uma URL: index.html?url=https://...
    const urlParam = new URLSearchParams(location.search).get('url');
    if (urlParam) { $('campoUrl').value = urlParam; log.info('URL recebida pelo endereço da página', urlParam); }
  })();

  // Exposto só para testes/depuração no console: Guarial.extrairParagrafosDoHtml(html, url) etc.
  window.Guarial = { VERSAO, extrairParagrafosDoHtml, extrairArtigoDoHtml, htmlDoArtigo, lerParagrafos, gerarDocx, sanitizarTitulo, log: Log };
})();
