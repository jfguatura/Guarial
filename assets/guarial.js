/*
 * Guarial — formatação Arial 16 no navegador.
 *
 * Tudo roda aqui, no navegador: edição, extração do artigo (Mozilla Readability), revisor ortográfico (Hunspell, assets/revisor.js),
 * geração do .docx (docx.js) e do .pdf (jsPDF, assets/pdf.js).
 * O backend (Google Apps Script) só é chamado para duas coisas que o navegador não consegue fazer sozinho:
 *   1) buscar o HTML de uma URL de outro site (bloqueio de CORS);
 *   2) enviar o .docx e o .pdf por e-mail (e guardar a cópia de segurança).
 *
 * Log: tudo é registrado no console (prefixo [Guarial]) e no painel "Log de depuração" da página.
 */
(function () {
  'use strict';

  const VERSAO = '3.1.0';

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
  // Fontes oferecidas (id curto → nome no Word + pilha CSS para a prévia). O padrão continua Arial 16.
  const FONTES = [
    { id: 'arial', nome: 'Arial' },
    { id: 'calibri', nome: 'Calibri' },
    { id: 'cambria', nome: 'Cambria' },
    { id: 'courier', nome: 'Courier New' },
    { id: 'garamond', nome: 'Garamond' },
    { id: 'georgia', nome: 'Georgia' },
    { id: 'segoe', nome: 'Segoe UI' },
    { id: 'tahoma', nome: 'Tahoma' },
    { id: 'times', nome: 'Times New Roman' },
    { id: 'verdana', nome: 'Verdana' },
  ];
  const FONTE_POR_ID = Object.fromEntries(FONTES.map((f) => [f.id, f]));
  const TAMANHOS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36];
  const PADRAO_DOC = { fonte: 'arial', tamanho: 16 };
  const RE_CLASSE_FORMATO = /^(f-[a-z]+|t-\d+)$/;

  const MIME_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  const MIME_PDF = 'application/pdf';
  const LIMITE_EMAIL_BYTES = 10 * 1024 * 1024;         // por arquivo (o mesmo limite do backend)
  const LIMITE_EMAIL_TOTAL_BYTES = 18 * 1024 * 1024;   // soma dos anexos
  const FORMATOS_ARQUIVO = { docx: ['docx'], pdf: ['pdf'], ambos: ['docx', 'pdf'] };
  const TAGS_DE_TEXTO = ['p', 'h2', 'h3', 'h4', 'li', 'blockquote'];
  const LS = { config: 'guarial.config', rascunho: 'guarial.rascunho', fonte: 'guarial.fonte', logDetalhado: 'guarial.logDetalhado', metadados: 'guarial.metadados', formatoArquivo: 'guarial.formatoArquivo' };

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
    return el;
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
    ler() { return Object.assign({ url: '', chave: '', emailPadrao: '', papel: '', nome: '', emailUsuario: '' }, lsGet(LS.config, {})); },
    salvar(cfg) { lsSet(LS.config, cfg); log.info('Configurações salvas', { url: cfg.url ? cfg.url.slice(0, 60) + '…' : '(vazia)', temChave: !!cfg.chave, emailPadrao: cfg.emailPadrao || '(vazio)', papel: cfg.papel || '(desconhecido)' }); },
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
        // Fonte/tamanho do trecho: <span class="f-times t-12">
        if (no.classList) {
          for (const c of no.classList) {
            if (c.startsWith('f-') && FONTE_POR_ID[c.slice(2)]) f.fonte = c.slice(2);
            else if (/^t-\d+$/.test(c)) f.tamanho = Number(c.slice(2));
          }
        }
        const st = no.style;
        if (st) {
          if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) f.negrito = true;
          if (st.fontStyle === 'italic') f.italico = true;
          if ((st.textDecorationLine || st.textDecoration || '').includes('underline')) f.sublinhado = true;
        }
        for (const filho of no.childNodes) percorrer(filho, f);
      })(bloco, { negrito: false, italico: false, sublinhado: false, fonte: null, tamanho: null });

      for (const trechos of partes) {
        // Junta trechos com a mesma formatação e apara espaços nas pontas do parágrafo
        const junto = [];
        for (const t of trechos) {
          const ult = junto[junto.length - 1];
          if (ult && ult.negrito === t.negrito && ult.italico === t.italico && ult.sublinhado === t.sublinhado &&
              ult.fonte === t.fonte && ult.tamanho === t.tamanho) ult.texto += t.texto;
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

  // ---------- Fonte e tamanho ----------
  // Documento: vale para o texto todo (prévia + .docx). Trecho: exceção no trecho selecionado.
  // Para respeitar a CSP (sem style inline vindo de HTML), a prévia usa classes: f-<fonte> e t-<tamanho>.
  let formatoDoc = { ...PADRAO_DOC };

  function preencherSeletores() {
    const opcoesFonte = FONTES.map((f) => `<option value="${f.id}">${escaparHtml(f.nome)}</option>`).join('');
    const opcoesTam = TAMANHOS.map((t) => `<option value="${t}">${t}</option>`).join('');
    $('selFonteDoc').innerHTML = opcoesFonte;
    $('selTamDoc').innerHTML = opcoesTam;
    $('selFonteTrecho').innerHTML = '<option value="">Fonte…</option>' + opcoesFonte;
    $('selTamTrecho').innerHTML = '<option value="">Tam.…</option>' + opcoesTam;
  }

  function definirFormatoDoc(formato, motivo) {
    const fonte = FONTE_POR_ID[formato && formato.fonte] ? formato.fonte : PADRAO_DOC.fonte;
    const tamanho = TAMANHOS.includes(Number(formato && formato.tamanho)) ? Number(formato.tamanho) : PADRAO_DOC.tamanho;
    formatoDoc = { fonte, tamanho };
    for (const c of [...editor.classList]) if (/^doc-(f|t)-/.test(c)) editor.classList.remove(c);
    editor.classList.add('doc-f-' + fonte, 'doc-t-' + tamanho);
    $('selFonteDoc').value = fonte;
    $('selTamDoc').value = String(tamanho);
    const ehPadrao = fonte === PADRAO_DOC.fonte && tamanho === PADRAO_DOC.tamanho;
    $('grupoFormatoDoc').classList.toggle('alterado', !ehPadrao);
    log.info(`Formato do documento: ${FONTE_POR_ID[fonte].nome} ${tamanho}${ehPadrao ? ' (padrão)' : ''}${motivo ? ' — ' + motivo : ''}`);
  }

  $('selFonteDoc').addEventListener('change', () => { definirFormatoDoc({ ...formatoDoc, fonte: $('selFonteDoc').value }, 'escolhido na barra'); aposMudanca(); });
  $('selTamDoc').addEventListener('change', () => { definirFormatoDoc({ ...formatoDoc, tamanho: Number($('selTamDoc').value) }, 'escolhido na barra'); aposMudanca(); });
  $('btnFormatoPadrao').addEventListener('click', () => { definirFormatoDoc(PADRAO_DOC, 'voltou ao padrão'); aposMudanca(); aviso('Documento de volta ao padrão Arial 16.', 'ok', 2500); });

  /** Guarda/recupera a seleção do editor (os <select> roubam o foco). */
  let ultimaSelecao = null;
  document.addEventListener('selectionchange', () => {
    const sel = window.getSelection();
    if (sel.rangeCount && editor.contains(sel.anchorNode) && !sel.isCollapsed) ultimaSelecao = sel.getRangeAt(0).cloneRange();
  });

  function aplicarNoTrecho(tipo, valor) {
    if (!valor) return;
    const sel = window.getSelection();
    if (ultimaSelecao && (!sel.rangeCount || !editor.contains(sel.anchorNode) || sel.isCollapsed)) {
      sel.removeAllRanges();
      sel.addRange(ultimaSelecao);
    }
    if (!sel.rangeCount || sel.isCollapsed || !editor.contains(sel.anchorNode)) {
      aviso('Selecione um trecho do texto antes de escolher a fonte ou o tamanho do trecho.', 'alerta');
      log.debug(`Fonte/tamanho do trecho ignorado: nada selecionado (${tipo}=${valor})`);
      return;
    }
    editor.focus();
    try { document.execCommand('styleWithCSS', false, false); } catch (e) { /* ignora */ }
    // O navegador marca o trecho com <font>; depois trocamos por <span class="…"> (compatível com a CSP e com o .docx)
    const marca = tipo === 'fonte' ? 'guarial-marca' : '7';
    document.execCommand(tipo === 'fonte' ? 'fontName' : 'fontSize', false, marca);
    const seletor = tipo === 'fonte' ? 'font[face="guarial-marca"]' : 'font[size="7"]';
    const classe = tipo === 'fonte' ? 'f-' + valor : 't-' + valor;
    const prefixo = tipo === 'fonte' ? 'f-' : 't-';
    let trechos = 0;
    editor.querySelectorAll(seletor).forEach((font) => {
      const span = document.createElement('span');
      span.className = classe;
      while (font.firstChild) span.appendChild(font.firstChild);
      font.replaceWith(span);
      // Dentro do trecho, a escolha nova vale sobre escolhas antigas do mesmo tipo
      span.querySelectorAll('span').forEach((s) => {
        for (const c of [...s.classList]) if (c.startsWith(prefixo)) s.classList.remove(c);
        if (!s.classList.length) s.replaceWith(...s.childNodes);
      });
      trechos++;
    });
    log.info(`Trecho formatado: ${tipo === 'fonte' ? FONTE_POR_ID[valor].nome : valor + ' pt'} (${trechos} parte(s))`);
    aposMudanca();
  }

  for (const [id, tipo] of [['selFonteTrecho', 'fonte'], ['selTamTrecho', 'tamanho']]) {
    $(id).addEventListener('change', () => {
      aplicarNoTrecho(tipo, $(id).value);
      $(id).value = '';
    });
  }

  /** Só deixa passar as tags de formatação e as classes de fonte/tamanho do próprio Guarial. */
  function sanitizarHtmlDoEditor(html) {
    const limpo = window.DOMPurify.sanitize(html, { ALLOWED_TAGS: ['p', 'b', 'strong', 'i', 'em', 'u', 'br', 'span'], ALLOWED_ATTR: ['class'] });
    const tmp = document.createElement('div');
    tmp.innerHTML = limpo;
    tmp.querySelectorAll('[class]').forEach((el) => {
      const ok = [...el.classList].filter((c) => RE_CLASSE_FORMATO.test(c) && (c.startsWith('t-') ? TAMANHOS.includes(Number(c.slice(2))) : FONTE_POR_ID[c.slice(2)]));
      if (ok.length) el.className = ok.join(' '); else el.removeAttribute('class');
    });
    tmp.querySelectorAll('span:not([class])').forEach((s) => s.replaceWith(...s.childNodes));
    return tmp.innerHTML;
  }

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
  const salvarRascunhoAgora = () => {
    const html = editor.innerHTML;
    if (editorVazio()) { lsDel(LS.rascunho); $('estadoRascunho').textContent = ''; return; }
    if (lsSet(LS.rascunho, { html, formato: formatoDoc, salvoEm: Date.now() })) {
      $('estadoRascunho').textContent = 'Rascunho salvo neste navegador às ' + new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
      log.debug(`Rascunho salvo (${formatarBytes(html.length)})`);
    }
  };
  const salvarRascunho = debounce(salvarRascunhoAgora, 800);
  // Ao fechar/recarregar a página, grava na hora (o salvamento normal espera 800 ms sem digitação)
  window.addEventListener('pagehide', () => salvarRascunhoAgora());
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') salvarRascunhoAgora(); });

  let revisor = null; // criado na inicialização (assets/revisor.js)

  function aposMudanca() {
    atualizarPlaceholder();
    atualizarEstatisticas();
    atualizarNomeAutomatico();
    salvarRascunho();
    if (revisor) revisor.agendar();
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
    return `${sanitizarTitulo(titulo)} - ${dataHoje()}`;
  }
  function atualizarNomeAutomatico() {
    if (!nomeEditadoManualmente) $('campoNomeArquivo').value = editorVazio() ? '' : nomeAutomatico();
  }
  /** Nome final com a extensão pedida (o campo fica sem extensão; se a pessoa digitar .docx/.pdf, é trocada). */
  function nomeFinal(ext = 'docx') {
    let nome = $('campoNomeArquivo').value.trim() || nomeAutomatico();
    nome = nome.replace(/\.(docx|pdf)$/i, '');
    nome = sanitizarTitulo(nome, 150);
    return `${nome}.${ext}`;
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
    const { Document, Packer, Paragraph, TextRun, AlignmentType, Footer, PageNumber, LineRuleType } = window.docx;
    const t0 = performance.now();
    const fonteDoc = FONTE_POR_ID[formatoDoc.fonte].nome;
    const tamDoc = formatoDoc.tamanho * 2; // meios-pontos
    const excecoes = paras.flat().filter((t) => t.fonte || t.tamanho).length;
    log.debug('Formato do documento', { fonte: fonteDoc, tamanho: formatoDoc.tamanho, trechosComFonteOuTamanhoProprio: excecoes });

    const paragrafos = paras.map((trechos, i) => new Paragraph({
      alignment: AlignmentType.JUSTIFIED,
      // lineRule "auto" explícito: o Word já assume, mas o LibreOffice/Google Docs leriam "exatamente 12 pt"
      spacing: { before: DOC.espacoAntesDepoisTwips, after: DOC.espacoAntesDepoisTwips, line: 240, lineRule: (LineRuleType && LineRuleType.AUTO) || 'auto' },
      children: trechos.map((t) => new TextRun({
        text: t.texto,
        font: t.fonte ? FONTE_POR_ID[t.fonte].nome : fonteDoc,
        size: t.tamanho ? t.tamanho * 2 : tamDoc,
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
            run: { font: fonteDoc, size: tamDoc }, // estilo Normal = fonte do documento: o que for digitado depois no Word sai igual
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
              children: [new TextRun({ children: [PageNumber.CURRENT], font: fonteDoc, size: DOC.tamanhoRodapeMeiosPontos, color: DOC.corRodape })],
            })],
          }),
        },
        children: paragrafos,
      }],
    });

    const blob = await Packer.toBlob(doc);
    const nome = nomeFinal('docx');
    log.info(`DOCX gerado: "${nome}"`, { fonte: `${fonteDoc} ${formatoDoc.tamanho}`, paragrafos: paras.length, tamanho: formatarBytes(blob.size), ms: Math.round(performance.now() - t0) });
    return { blob, nome, titulo: textoDoParagrafo(paras[0]), mime: MIME_DOCX, ext: 'docx' };
  }

  // ================================================================
  // GERAÇÃO DO .PDF (jsPDF, em assets/pdf.js) — mesma página do .docx
  // ================================================================
  async function gerarPdf() {
    if (!window.GuarialPdf) throw new Error('Módulo de PDF não carregou (assets/pdf.js). Recarregue a página.');
    normalizarEditor();
    const paras = lerParagrafos();
    if (!paras.length) throw new Error('O documento está vazio.');
    const titulo = textoDoParagrafo(paras[0]);
    const r = await window.GuarialPdf.gerar({ paragrafos: paras, fonteDoc: formatoDoc.fonte, tamanhoDoc: formatoDoc.tamanho, titulo, log });
    if (r.aproximadas.length) log.info(`No PDF, fonte parecida no lugar da original: ${r.aproximadas.join(', ')} (as linhas podem quebrar um pouco diferente do Word)`);
    if (r.removidos) aviso('Alguns símbolos (como emojis) não existem nas fontes do PDF e ficaram de fora. Veja o log.', 'alerta', 6000);
    return { blob: r.blob, nome: nomeFinal('pdf'), titulo, mime: MIME_PDF, ext: 'pdf', paginas: r.paginas };
  }

  function formatoEscolhido() {
    const marcado = document.querySelector('input[name="formatoArquivo"]:checked');
    return marcado && FORMATOS_ARQUIVO[marcado.value] ? marcado.value : 'docx';
  }

  /** Gera os arquivos do formato pedido ('docx', 'pdf' ou 'ambos'), na ordem .docx → .pdf. */
  async function gerarArquivos(formato) {
    const t0 = performance.now();
    const saida = [];
    for (const ext of FORMATOS_ARQUIVO[formato] || FORMATOS_ARQUIVO.docx) saida.push(ext === 'pdf' ? await gerarPdf() : await gerarDocx());
    log.debug(`Arquivos gerados (${formato})`, { arquivos: saida.map((a) => `${a.nome} · ${formatarBytes(a.blob.size)}`), ms: Math.round(performance.now() - t0) });
    return saida;
  }

  function atualizarBotoesFormato() {
    const f = formatoEscolhido();
    const rotulo = { docx: '.docx', pdf: '.pdf', ambos: '.docx + .pdf' }[f];
    $('btnBaixar').textContent = `⬇️ Baixar ${rotulo}`;
    $('btnCompartilhar').textContent = `📤 Compartilhar ${rotulo}…`;
  }
  document.querySelectorAll('input[name="formatoArquivo"]').forEach((r) => r.addEventListener('change', () => {
    lsSet(LS.formatoArquivo, formatoEscolhido());
    atualizarBotoesFormato();
    log.info(`Formato do arquivo: ${formatoEscolhido()}`);
    // Já deixa o jsPDF e as fontes a caminho, para o clique em "Baixar" sair rápido
    if (formatoEscolhido() !== 'docx' && window.GuarialPdf) window.GuarialPdf.preparar(formatoDoc.fonte, log).catch((e) => log.debug('Pré-carga do PDF falhou (tenta de novo no clique)', e.message));
  }));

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

  const espera = (ms) => new Promise((r) => setTimeout(r, ms));

  $('btnBaixar').addEventListener('click', () => comBotaoOcupado($('btnBaixar'), async () => {
    try {
      const arquivos = await gerarArquivos(formatoEscolhido());
      for (const [i, a] of arquivos.entries()) {
        if (i) await espera(600); // dois downloads seguidos: o navegador pode pedir para permitir "vários arquivos"
        baixarBlob(a.blob, a.nome);
      }
      aviso(arquivos.length > 1 ? `Arquivos gerados: ${arquivos.map((a) => a.nome).join(' e ')}` : `Arquivo gerado: ${arquivos[0].nome}`, 'ok', 5000);
      enviarBackup(arquivos, 'download'); // em segundo plano
    } catch (e) {
      log.error('Falha ao gerar/baixar o arquivo', e.message);
      aviso(e.message, 'erro', 7000);
    }
  }));

  // Compartilhar (celular: manda direto para Gmail, WhatsApp, Drive… sem backend)
  (function prepararCompartilhar() {
    try {
      const teste = [new File([''], 'teste.docx', { type: MIME_DOCX }), new File([''], 'teste.pdf', { type: MIME_PDF })];
      if (navigator.canShare && navigator.canShare({ files: teste })) {
        $('btnCompartilhar').hidden = false;
        log.debug('Compartilhamento de arquivos disponível neste navegador');
      } else {
        log.debug('Compartilhamento de arquivos indisponível neste navegador (normal no computador)');
      }
    } catch (e) { log.debug('Web Share não suportado', e.message); }
  })();

  $('btnCompartilhar').addEventListener('click', () => comBotaoOcupado($('btnCompartilhar'), async () => {
    try {
      const arquivos = await gerarArquivos(formatoEscolhido());
      const files = arquivos.map((a) => new File([a.blob], a.nome, { type: a.mime }));
      await navigator.share({ files, title: arquivos[0].titulo });
      log.info(`${files.length} arquivo(s) entregue(s) ao menu de compartilhamento do sistema`);
      enviarBackup(arquivos, 'compartilhar'); // em segundo plano
    } catch (e) {
      if (e.name === 'AbortError') { log.debug('Compartilhamento cancelado pelo usuário'); return; }
      log.error('Falha ao compartilhar', e.message);
      aviso('Não foi possível compartilhar: ' + e.message, 'erro', 7000);
    }
  }));

  // ================================================================
  // BACKEND (Google Apps Script)
  // ================================================================
  async function chamarBackend(acao, dados = {}, { timeoutMs = 60000, cfg = Config.ler(), semChave = false } = {}) {
    if (!cfg.url) throw new Error('Backend não configurado. Abra ⚙️ Configurações e informe a URL do Apps Script.');
    if (!RE_URL_BACKEND.test(cfg.url)) {
      throw new Error('A URL do backend deve ser a de uma implantação do Apps Script, terminando em /exec.');
    }
    if (!cfg.chave && !semChave) throw new Error('Informe a chave de acesso em ⚙️ Configurações (ou peça acesso lá).');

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
  // Sinais fortes (palavra inteira na classe/id): valem até para o que a Readability escolheu
  const RE_CLASSE_LIXO_FORTE = /(^|[\s_-])(share|sharing|compartilh\w*|social|related|relacionad\w*|newsletter|outbrain|taboola|comments?|comentarios?|breadcrumbs?|recommend\w*|leia-?tambem|veja-?tambem)([\s_-]|$)/i;
  const RE_TEXTO_LIXO = /^(agora no \S+$|compartilh(e|ar)\b|(siga|acompanhe) .{1,40} n[oa]s? (redes|whatsapp|telegram|instagram)|agora no g1|assista( ao próximo)?|leia (também|mais)|veja (também|mais)|saiba mais|vídeos?( em alta)?:?$|publicidade$|continua (depois|após) (da )?publicidade|siga .{1,40} n[oa]s? |clique aqui|receba as notícias|📲|🔔|📱)/i;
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

  function dentroDeLixoForte(el, limite) {
    for (let e = el; e && e !== limite; e = e.parentElement) {
      if (RE_CLASSE_LIXO_FORTE.test(classeDe(e)) || RE_CLASSE_LIXO_FORTE.test(e.id || '')) return true;
    }
    return false;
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

    fontes.veiculo = artigo?.siteName ? 'Readability' : meta('og:site_name', 'application-name') ? 'meta og:site_name' : ld?.publisher?.name ? 'dados estruturados' : 'endereço do site';
    log.info('Metadados encontrados', { subtitulo: subtitulo ? subtitulo.slice(0, 60) + '…' : '(nenhum)', autor: autor || '(nenhum)', veiculo, data: data || '(nenhuma)', fontes });
    return { subtitulo, autor, veiculo, data, fontes };
  }

  // ---------- Pontuação no estilo da Readability (para o painel de análise) ----------
  // A Readability não expõe as notas internas; o painel mostra uma estimativa com a mesma fórmula:
  // 1 + nº de vírgulas + 1 a cada 100 caracteres (máx. 3), descontada a proporção de links,
  // e o "peso" (+25/−25) que a classe/id do bloco pai recebe.
  const RE_PESO_POSITIVO = /article|body|content|entry|hentry|h-entry|main|page|pagination|post|text|blog|story/i;
  const RE_PESO_NEGATIVO = /-ad-|hidden|^hid$| hid$| hid |^hid |banner|combx|comment|com-|contact|footer|gdpr|masthead|media|meta|outbrain|promo|related|scroll|share|shoutbox|sidebar|skyscraper|sponsor|shopping|tags|widget/i;

  const STATUS = {
    readability: { rotulo: 'Incluído pela Readability', incluido: true, css: 'st-ok' },
    recuperado: { rotulo: 'Recuperado: a Readability tinha descartado', incluido: true, css: 'st-rec' },
    extra: { rotulo: 'Incluído pela Readability (bloco reconstruído)', incluido: true, css: 'st-ok' },
    limpeza: { rotulo: 'Removido na limpeza: legenda, figura, menu, formulário…', incluido: false, css: 'st-fora' },
    'texto-lixo': { rotulo: 'Chamada do site ("Leia também", "Agora no g1"…)', incluido: false, css: 'st-lixo' },
    'credito-foto': { rotulo: 'Crédito ou legenda de foto', incluido: false, css: 'st-lixo' },
    'classe-lixo': { rotulo: 'Dentro de bloco de autoria/compartilhamento/relacionados', incluido: false, css: 'st-lixo' },
    curto: { rotulo: 'No corpo da matéria, mas curto ou sem pontuação final', incluido: false, css: 'st-curto' },
    duplicado: { rotulo: 'Repetido (título, subtítulo ou bloco anterior)', incluido: false, css: 'st-lixo' },
    fora: { rotulo: 'Fora do corpo da matéria', incluido: false, css: 'st-fora' },
  };

  function pesoDaClasse(el) {
    if (!el) return 0;
    const s = `${classeDe(el)} ${el.id || ''}`;
    let p = 0;
    if (RE_PESO_NEGATIVO.test(s)) p -= 25;
    if (RE_PESO_POSITIVO.test(s)) p += 25;
    return p;
  }

  function descreverClasse(el) {
    for (let e = el, k = 0; e && k < 3; e = e.parentElement, k++) {
      const c = classeDe(e).trim();
      if (c || e.id) return `${e === el ? '' : '↑ '}${e.nodeName.toLowerCase()}${e.id ? '#' + e.id : ''}${c ? '.' + c.split(/\s+/).slice(0, 3).join('.') : ''}`;
    }
    return el.nodeName.toLowerCase();
  }

  function medirElemento(el) {
    const texto = textoDoElemento(el);
    const len = texto.length;
    const textoLinks = [...el.querySelectorAll('a')].reduce((s, a) => s + normalizarEspacos(a.textContent).length, 0);
    const densidade = len ? Math.min(1, textoLinks / len) : 0;
    const virgulas = (texto.match(/,/g) || []).length;
    const bruta = len >= 25 ? 1 + virgulas + Math.min(Math.floor(len / 100), 3) : 0;
    return { texto, len, virgulas, densidade, pontuacao: Math.round(bruta * (1 - densidade) * 10) / 10, peso: pesoDaClasse(el.parentElement) };
  }

  /**
   * Extrai a matéria de um HTML.
   * Devolve { titulo, subtitulo, autor, veiculo, data, fontesMeta, blocos[], analise }.
   * `analise.itens` traz TODOS os blocos de texto da página, na ordem, com status/motivo e métricas.
   */
  function extrairArtigoDoHtml(html, url) {
    if (!window.Readability) throw new Error('Biblioteca Readability não carregou (assets/vendor/Readability.min.js).');
    const t0 = performance.now();
    // DOMParser cria um documento inerte: scripts da página NÃO são executados
    const docBruto = new DOMParser().parseFromString(html, 'text/html');

    // Cópia "leve" (sem scripts/estilos) com um número em cada elemento, para rastrear o que acontece com cada um
    const leve = docBruto.cloneNode(true);
    leve.querySelectorAll('script,style,noscript,template').forEach((e) => e.remove());
    let n = 0;
    for (const el of leve.body ? leve.body.querySelectorAll('*') : []) el.setAttribute('data-n', String(++n));
    const leafLeve = folhasDeTexto(leve.body || leve.documentElement);
    const itens = [];
    for (const el of leafLeve) {
      const m = medirElemento(el);
      if (!m.texto) continue;
      itens.push({ id: el.getAttribute('data-n'), tag: el.nodeName, li: el.nodeName === 'LI' || !!el.parentElement?.closest('li'), classe: descreverClasse(el), ...m, status: null });
    }
    const porId = new Map(itens.map((i) => [i.id, i]));
    const levePorId = new Map(leafLeve.map((el) => [el.getAttribute('data-n'), el]));

    const base = prepararDocumento(leve);
    const basePorId = new Map([...base.querySelectorAll('[data-n]')].map((el) => [el.getAttribute('data-n'), el]));

    const artigo = new Readability(base.cloneNode(true), { charThreshold: 300 }).parse();
    log.debug('Readability concluído', { temArtigo: !!artigo, titulo: artigo?.title, tamanhoConteudo: artigo?.content?.length, siteName: artigo?.siteName, byline: artigo?.byline, publishedTime: artigo?.publishedTime, elementosNaPagina: n, blocosDeTexto: itens.length });
    const nomes = nomesDoSite(docBruto, url);

    // Título: Readability → <h1> → <title>
    let titulo = (artigo?.title || '').trim();
    let fonteTitulo = titulo ? 'Readability' : '';
    if (!titulo) { titulo = textoDoElemento(docBruto.querySelector('h1') || docBruto.createElement('i')); fonteTitulo = titulo ? '<h1>' : ''; }
    if (!titulo && docBruto.title) { titulo = docBruto.title.trim().split(/\s+[|\-–—]\s+/)[0].trim(); fonteTitulo = '<title>'; }
    titulo = removerNomeDoSite(normalizarEspacos(titulo), nomes);

    // Blocos que a Readability escolheu → ids
    const conteudo = new DOMParser().parseFromString(artigo?.content || '', 'text/html');
    const chaveParaId = new Map();
    for (const i of itens) if (!chaveParaId.has(chaveBloco(i.texto))) chaveParaId.set(chaveBloco(i.texto), i.id);
    const idsReadability = new Set();
    const extras = []; // blocos que a Readability reconstruiu (ex.: <div> virou <p>) e que não existem como folha no original
    let ultimoId = null;
    for (const t of folhasDeTexto(conteudo.body)) {
      const txt = textoDoElemento(t);
      if (!txt) continue;
      const id = t.getAttribute('data-n') || chaveParaId.get(chaveBloco(txt));
      if (id && porId.has(id)) { idsReadability.add(id); ultimoId = id; } else extras.push({ depoisDe: ultimoId, texto: txt, tag: t.nodeName });
    }

    // Corpo da matéria: ancestral comum do que a Readability escolheu (ou o <article> que o contém)
    const casados = [...idsReadability].map((id) => basePorId.get(id)).filter(Boolean);
    let corpo = ancestralComum(casados);
    const artigoAncestral = corpo && corpo.closest('article,[itemprop="articleBody"]');
    if (artigoAncestral && artigoAncestral !== base.body) corpo = artigoAncestral;
    const usarRecuperacao = !!corpo && corpo !== base.body && corpo !== base.documentElement && casados.length >= 3;
    const corpoLeve = corpo && corpo.getAttribute && levePorIdQualquer(leve, corpo.getAttribute('data-n'));

    // Status de cada bloco
    for (const i of itens) {
      const el = basePorId.get(i.id);
      const elLeve = levePorId.get(i.id);
      i.noCorpo = !!(corpoLeve && elLeve && corpoLeve.contains(elLeve));
      if (!el) i.status = 'limpeza';
      else if (idsReadability.has(i.id)) i.status = 'readability';
      else if (usarRecuperacao && corpo.contains(el)) {
        if (dentroDeLixo(el, corpo)) i.status = 'classe-lixo';
        else if (el.nodeName === 'P' && i.len >= 80 && /[.!?:;"”)»]$/.test(i.texto)) i.status = 'recuperado';
        else i.status = 'curto';
      } else i.status = 'fora';
      if (STATUS[i.status].incluido) {
        if (el && usarRecuperacao && corpo.contains(el) && dentroDeLixoForte(el, corpo)) i.status = 'classe-lixo';
        else if (RE_TEXTO_LIXO.test(i.texto)) i.status = 'texto-lixo';
        else if (RE_CREDITO_FOTO.test(i.texto)) i.status = 'credito-foto';
      }
    }
    // Blocos reconstruídos pela Readability entram logo depois do bloco anterior conhecido
    extras.forEach((x, k) => {
      const m = { texto: x.texto, len: x.texto.length, virgulas: (x.texto.match(/,/g) || []).length, densidade: 0, peso: 0 };
      m.pontuacao = m.len >= 25 ? 1 + m.virgulas + Math.min(Math.floor(m.len / 100), 3) : 0;
      const item = { id: 'r' + (k + 1), tag: x.tag, li: x.tag === 'LI', classe: '(reconstruído pela Readability)', ...m, status: 'extra', noCorpo: true };
      const pos = x.depoisDe ? itens.findIndex((i) => i.id === x.depoisDe) + 1 : itens.findIndex((i) => i.noCorpo);
      itens.splice(pos > 0 ? pos : itens.length, 0, item);
    });

    // Texto final de cada bloco, títulos e repetições
    let anterior = null;
    for (const i of itens) {
      i.textoFinal = i.li ? '• ' + i.texto : i.texto;
      if (STATUS[i.status].incluido) {
        if (i.texto === titulo || i.textoFinal === anterior) i.status = 'duplicado';
        else anterior = i.textoFinal;
      }
      i.incluidoAuto = STATUS[i.status].incluido;
    }

    const metadados = extrairMetadados(docBruto, artigo, url, titulo);
    const primeiro = itens.find((i) => i.incluidoAuto);
    if (metadados.subtitulo && primeiro && chaveBloco(primeiro.texto) === chaveBloco(metadados.subtitulo)) {
      primeiro.status = 'duplicado';
      primeiro.incluidoAuto = false;
    }
    const blocos = itens.filter((i) => i.incluidoAuto).map((i) => i.textoFinal);

    const contagem = {};
    for (const i of itens) contagem[i.status] = (contagem[i.status] || 0) + 1;
    log.info(`Extração concluída: ${blocos.length} bloco(s) em ${Math.round(performance.now() - t0)} ms`, {
      titulo, blocosNaPagina: itens.length, porStatus: contagem,
      corpo: corpo ? `${corpo.nodeName}.${classeDe(corpo).slice(0, 40)}` : null, recuperacao: usarRecuperacao,
    });
    return {
      titulo, ...metadados, fontesMeta: { titulo: fonteTitulo, ...metadados.fontes }, blocos,
      analise: { url, itens, contagem, corpo: corpo ? descreverClasse(corpo) : '(não identificado)', recuperacao: usarRecuperacao },
    };
  }

  function levePorIdQualquer(doc, id) {
    return id ? doc.querySelector(`[data-n="${id}"]`) : null;
  }

  /**
   * Monta o HTML do editor: título, subtítulo (itálico), linha de autoria e corpo.
   * `meta` pode ser true/false (todos os metadados) ou { subtitulo, autor, veiculo, data } com true/false para cada um.
   */
  function htmlDoArtigo(a, meta, blocos = a.blocos) {
    const quer = (campo) => (typeof meta === 'object' && meta ? !!meta[campo] : !!meta);
    const partes = [];
    if (a.titulo) partes.push(`<p>${escaparHtml(a.titulo)}</p>`);
    if (a.subtitulo && quer('subtitulo')) partes.push(`<p><i>${escaparHtml(a.subtitulo)}</i></p>`);
    const linha = [quer('autor') && a.autor, quer('veiculo') && a.veiculo, quer('data') && a.data].filter(Boolean).join(' | ');
    if (linha) partes.push(`<p>${escaparHtml(linha)}</p>`);
    for (const b of blocos) partes.push(`<p>${escaparHtml(b)}</p>`);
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

  // ================================================================
  // PAINEL DE ANÁLISE DA EXTRAÇÃO (barra lateral)
  // ================================================================
  let analise = null; // { artigo, selecao: Map(id → bool), meta: {subtitulo, autor, veiculo, data}, htmlAplicado }
  let filtroAnalise = 'incluidos';
  const painel = $('painelAnalise');

  function abrirPainel(abrir) {
    const mostrar = abrir ?? painel.hidden;
    painel.hidden = !mostrar;
    document.body.classList.toggle('com-painel', mostrar);
    $('btnAnalise').classList.toggle('ativo', mostrar);
    $('btnAnalise').setAttribute('aria-expanded', String(mostrar));
    if (mostrar) renderizarAnalise();
    log.debug(`Painel de análise ${mostrar ? 'aberto' : 'fechado'}`);
  }
  $('btnAnalise').addEventListener('click', () => abrirPainel());
  $('btnFecharAnalise').addEventListener('click', () => abrirPainel(false));
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !painel.hidden && !document.querySelector('dialog[open]')) abrirPainel(false); });

  function iniciarAnalise(artigo, metaPadrao) {
    const selecao = new Map(artigo.analise.itens.map((i) => [i.id, i.incluidoAuto]));
    const meta = {};
    for (const c of ['subtitulo', 'autor', 'veiculo', 'data']) meta[c] = !!artigo[c] && metaPadrao;
    analise = { artigo, selecao, meta, htmlAplicado: null };
    $('contadorAnalise').textContent = String(artigo.blocos.length);
    $('contadorAnalise').hidden = false;
    if (!painel.hidden) renderizarAnalise();
  }

  function blocosSelecionados() {
    const out = [];
    for (const i of analise.artigo.analise.itens) {
      if (!analise.selecao.get(i.id)) continue;
      if (out[out.length - 1] === i.textoFinal) continue;
      out.push(i.textoFinal);
    }
    return out;
  }

  function contarAlteracoes() {
    let n = 0;
    for (const i of analise.artigo.analise.itens) if (analise.selecao.get(i.id) !== i.incluidoAuto) n++;
    return n;
  }

  function el(tag, props = {}, ...filhos) {
    // Cria elementos só com textContent: o texto vem de páginas de terceiros e nunca vira HTML
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(props)) {
      if (k === 'class') e.className = v;
      else if (k === 'text') e.textContent = v;
      else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
      else if (v !== undefined && v !== null && v !== false) e.setAttribute(k, v === true ? '' : v);
    }
    for (const f of filhos) if (f) e.append(f);
    return e;
  }

  function renderizarAnalise() {
    const vazio = !analise;
    $('analiseVazia').hidden = !vazio;
    $('analiseConteudo').hidden = vazio;
    $('analiseRodape').hidden = vazio;
    if (vazio) return;
    const { artigo } = analise;
    const itens = artigo.analise.itens;
    const sel = analise.selecao;

    // Resumo
    const incluidos = itens.filter((i) => sel.get(i.id)).length;
    $('analiseResumo').textContent = `${itens.length} blocos de texto na página · ${incluidos} no documento · corpo da matéria: ${artigo.analise.corpo}` +
      (artigo.analise.recuperacao ? ' · recuperação ativa' : '');

    // Metadados
    const lm = $('analiseMeta');
    lm.replaceChildren();
    const linhasMeta = [
      ['titulo', 'Título', artigo.titulo, artigo.fontesMeta.titulo],
      ['subtitulo', 'Subtítulo', artigo.subtitulo, artigo.fontesMeta.subtitulo],
      ['autor', 'Autor', artigo.autor, artigo.fontesMeta.autor],
      ['veiculo', 'Veículo', artigo.veiculo, artigo.fontesMeta.veiculo],
      ['data', 'Data', artigo.data, artigo.fontesMeta.data],
    ];
    for (const [campo, rotulo, valor, fonte] of linhasMeta) {
      const chk = el('input', { type: 'checkbox', disabled: campo === 'titulo' || !valor });
      chk.checked = campo === 'titulo' ? !!valor : !!analise.meta[campo];
      chk.addEventListener('change', () => { analise.meta[campo] = chk.checked; atualizarRodapeAnalise(); log.debug(`Metadado "${rotulo}" ${chk.checked ? 'incluído' : 'excluído'}`); });
      lm.append(el('label', { class: 'meta-linha' + (valor ? '' : ' meta-vazio') }, chk,
        el('span', { class: 'meta-rotulo', text: rotulo }),
        el('span', { class: 'meta-valor', text: valor || 'não encontrado' }),
        valor ? el('span', { class: 'meta-fonte', text: fonte || '' }) : null));
    }

    // Filtros
    const busca = $('buscaAnalise').value.trim().toLowerCase();
    const grupos = {
      incluidos: (i) => sel.get(i.id),
      ignorados: (i) => !sel.get(i.id) && (i.noCorpo || i.status !== 'fora' && i.status !== 'limpeza'),
      todos: () => true,
    };
    for (const b of document.querySelectorAll('#painelAnalise .filtro')) {
      const g = b.dataset.filtro;
      b.classList.toggle('ativo', g === filtroAnalise);
      b.setAttribute('aria-selected', String(g === filtroAnalise));
      b.querySelector('span').textContent = itens.filter(grupos[g]).length;
    }
    const visiveis = itens.filter(grupos[filtroAnalise]).filter((i) => !busca || i.texto.toLowerCase().includes(busca) || i.classe.toLowerCase().includes(busca));

    const lista = $('listaAnalise');
    lista.replaceChildren();
    const LIMITE = 400;
    for (const i of visiveis.slice(0, LIMITE)) {
      const st = STATUS[i.status];
      const marcado = !!sel.get(i.id);
      const chk = el('input', { type: 'checkbox', 'aria-label': 'Incluir no documento' });
      chk.checked = marcado;
      const card = el('div', { class: `item-analise ${st.css}${marcado !== i.incluidoAuto ? ' mudado' : ''}`, 'data-id': i.id });
      chk.addEventListener('change', () => {
        sel.set(i.id, chk.checked);
        card.classList.toggle('mudado', chk.checked !== i.incluidoAuto);
        log.debug(`Bloco ${i.id} ${chk.checked ? 'incluído' : 'excluído'} manualmente`, i.texto.slice(0, 60));
        atualizarRodapeAnalise();
      });
      const amostra = el('p', { class: 'amostra', text: i.textoFinal, title: 'Clique para ver o texto inteiro' });
      amostra.addEventListener('click', () => amostra.classList.toggle('aberta'));
      const metricas = `${i.len} caract. · ${i.virgulas} vírgula(s) · links ${Math.round(i.densidade * 100)}% · pontuação ${String(i.pontuacao).replace('.', ',')}` +
        (i.peso ? ` · peso do bloco ${i.peso > 0 ? '+' : ''}${i.peso}` : '');
      card.append(
        el('label', { class: 'item-topo' }, chk, el('span', { class: 'tag-el', text: i.tag.toLowerCase() }), el('span', { class: 'status-el', text: st.rotulo + (marcado !== i.incluidoAuto ? ' · alterado por você' : '') })),
        amostra,
        el('p', { class: 'metricas', text: metricas }),
        el('p', { class: 'classe-el', text: i.classe }),
      );
      lista.append(card);
    }
    if (visiveis.length > LIMITE) lista.append(el('p', { class: 'dica', text: `Mostrando ${LIMITE} de ${visiveis.length}. Use o filtro de texto para achar o resto.` }));
    if (!visiveis.length) lista.append(el('p', { class: 'dica', text: 'Nada neste filtro.' }));
    atualizarRodapeAnalise();
  }

  function atualizarRodapeAnalise() {
    if (!analise) return;
    const n = contarAlteracoes();
    $('analiseAlteracoes').textContent = n ? `${n} alteração(ões) suas na seleção` : 'Seleção automática';
  }

  for (const b of document.querySelectorAll('#painelAnalise .filtro')) {
    b.addEventListener('click', () => { filtroAnalise = b.dataset.filtro; renderizarAnalise(); });
  }
  $('buscaAnalise').addEventListener('input', debounce(renderizarAnalise, 200));

  $('btnAnaliseRestaurar').addEventListener('click', () => {
    if (!analise) return;
    for (const i of analise.artigo.analise.itens) analise.selecao.set(i.id, i.incluidoAuto);
    for (const c of Object.keys(analise.meta)) analise.meta[c] = !!analise.artigo[c] && chkMetadados.checked;
    log.info('Seleção do painel voltou à automática');
    renderizarAnalise();
  });

  $('btnAnaliseAplicar').addEventListener('click', () => {
    if (!analise) return;
    const editado = analise.htmlAplicado !== null && editor.innerHTML !== analise.htmlAplicado;
    if (editado && !confirm('Você editou o texto depois da extração. Aplicar a seleção vai substituir o texto do editor. Continuar? (Ctrl+Z desfaz)')) return;
    const blocos = blocosSelecionados();
    substituirConteudo(htmlDoArtigo(analise.artigo, analise.meta, blocos), 'seleção do painel de análise');
    analise.htmlAplicado = editor.innerHTML;
    $('contadorAnalise').textContent = String(blocos.length);
    log.info(`Seleção aplicada ao editor: ${blocos.length} bloco(s), ${contarAlteracoes()} alteração(ões) manuais`);
    aviso(`Texto atualizado com ${blocos.length} bloco(s). Ctrl+Z desfaz.`, 'ok');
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
        const avisoBusca = aviso('Buscando a página…', 'info', 45000);
        let r;
        try { r = await chamarBackend('extrair', { url }, { timeoutMs: 45000 }); } finally { avisoBusca.remove(); }
        log.debug(`HTML recebido: ${formatarBytes(r.html.length)}, charset ${r.charset}, HTTP ${r.status}`);
        const artigo = extrairArtigoDoHtml(r.html, url);
        if (artigo.blocos.length < 1) {
          log.warn('Pouco ou nenhum conteúdo extraído', { blocos: artigo.blocos.length });
          aviso('A página respondeu, mas não deu para extrair o texto (paywall, bloqueio anti-bot ou página só em JavaScript). Veja 🔬 Análise.', 'alerta', 8000);
          if (!artigo.titulo) return;
        }
        iniciarAnalise(artigo, chkMetadados.checked);
        substituirConteudo(htmlDoArtigo(artigo, analise.meta), 'extração de ' + url);
        analise.htmlAplicado = editor.innerHTML;
        fonteAtual = { url, titulo: artigo.titulo };
        lsSet(LS.fonte, fonteAtual);
        nomeEditadoManualmente = false;
        atualizarNomeAutomatico();
        aviso(`Texto extraído: ${artigo.blocos.length} parágrafo(s). Revise abaixo ou veja 🔬 Análise.`, 'ok');
      } catch (err) {
        log.error('Falha na extração', err.message);
        aviso(err.message, 'erro', 8000);
      }
    });
  });

  // ================================================================
  // E-MAIL
  // ================================================================
  /**
   * Monta os anexos para o backend. O 1º arquivo vai nos campos antigos (nomeArquivo/base64), assim um backend
   * anterior à v3.1 continua funcionando com o .docx; os demais vão em "anexosExtras" (o backend novo anexa todos).
   */
  async function pacoteDeAnexos(arquivos) {
    const [primeiro, ...resto] = arquivos;
    return {
      nomeArquivo: primeiro.nome,
      base64: await blobParaBase64(primeiro.blob),
      anexosExtras: await Promise.all(resto.map(async (a) => ({ nomeArquivo: a.nome, base64: await blobParaBase64(a.blob) }))),
    };
  }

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
        // Sempre os dois: .docx (para editar) e .pdf (para ler/imprimir)
        const arquivos = await gerarArquivos('ambos');
        const titulo = arquivos[0].titulo;
        const grande = arquivos.find((a) => a.blob.size > LIMITE_EMAIL_BYTES);
        if (grande) throw new Error(`Arquivo grande demais para e-mail: ${grande.nome} (${formatarBytes(grande.blob.size)}).`);
        const total = arquivos.reduce((s, a) => s + a.blob.size, 0);
        if (total > LIMITE_EMAIL_TOTAL_BYTES) throw new Error(`Os anexos somam ${formatarBytes(total)}, acima do limite do e-mail.`);
        const origem = fonteAtual && fonteAtual.titulo === titulo ? fonteAtual.url : '';
        const r = await chamarBackend('email', { para, assunto: titulo.slice(0, 200), origem, ...(await pacoteDeAnexos(arquivos)) }, { timeoutMs: 90000 });
        if (r.anexos === undefined) {
          log.warn('O backend é de uma versão anterior à 3.1: só o .docx foi anexado. Atualize o Code.gs no Apps Script.');
          aviso(`Enviado para ${para}, mas só com o .docx: o backend precisa ser atualizado para anexar o PDF (veja o README).`, 'alerta', 9000);
          return;
        }
        aviso(`Enviado para ${para} ✔ (${r.anexos} anexo(s))${r.backup && r.backup.salvo ? ' · cópia salva no Drive' : ''}`, 'ok', 6000);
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
  const ROTULO_PAPEL = { admin: '🛡️ Você é o administrador deste backend.', usuario: '👤 Acesso pessoal' };

  function abrirConfig(secao) {
    const cfg = Config.ler();
    $('cfgUrl').value = cfg.url;
    $('cfgChave').value = cfg.chave;
    $('cfgEmailPadrao').value = cfg.emailPadrao;
    $('resultadoTeste').textContent = '';
    $('resultadoPedido').textContent = '';
    mostrarPapel(cfg);
    // Sem chave: a seção "Pedir acesso" abre sozinha
    $('secPedir').open = !cfg.chave;
    $('secConexao').open = !!cfg.chave || !cfg.url;
    if (secao && $(secao)) $(secao).open = true;
    if (typeof dlg.showModal === 'function') dlg.showModal(); else dlg.setAttribute('open', '');
    log.debug('Configurações abertas', { papel: cfg.papel || '(desconhecido)' });
    // Confere em segundo plano quem é você (e mostra a Administração se for o caso)
    if (cfg.url && cfg.chave) atualizarPapel(cfg).catch((e) => log.warn('Não foi possível conferir o papel', e.message));
  }

  function mostrarPapel(cfg) {
    const ehAdmin = cfg.papel === 'admin';
    document.querySelectorAll('#dlgConfig .so-admin').forEach((s) => { s.hidden = !ehAdmin; });
    const p = $('papelAtual');
    if (!cfg.papel) { p.hidden = true; return; }
    p.hidden = false;
    p.textContent = cfg.papel === 'admin' ? ROTULO_PAPEL.admin : `${ROTULO_PAPEL.usuario}: ${cfg.nome || ''}${cfg.emailUsuario ? ' <' + cfg.emailUsuario + '>' : ''}`;
  }

  /** Faz ping, guarda papel/nome na configuração deste navegador e atualiza a tela. */
  async function atualizarPapel(cfg) {
    const r = await chamarBackend('ping', {}, { timeoutMs: 30000, cfg });
    const atual = Config.ler();
    if (atual.url === cfg.url && atual.chave === cfg.chave) {
      Config.salvar({ ...atual, papel: r.papel, nome: r.nome, emailUsuario: r.email || '' });
    }
    mostrarPapel({ ...cfg, papel: r.papel, nome: r.nome, emailUsuario: r.email || '' });
    return r;
  }

  function cfgDoFormulario() {
    return { url: $('cfgUrl').value.trim(), chave: $('cfgChave').value.trim(), emailPadrao: $('cfgEmailPadrao').value.trim() };
  }
  $('btnConfig').addEventListener('click', () => abrirConfig());
  $('btnFecharConfig').addEventListener('click', () => dlg.close());
  $('btnSalvarConfig').addEventListener('click', () => comBotaoOcupado($('btnSalvarConfig'), async () => {
    const cfg = cfgDoFormulario();
    const anterior = Config.ler();
    const mesmaConexao = anterior.url === cfg.url && anterior.chave === cfg.chave;
    Config.salvar(mesmaConexao ? { ...anterior, ...cfg } : cfg);
    if (cfg.emailPadrao && !$('campoEmail').value) $('campoEmail').value = cfg.emailPadrao;
    atualizarDicaEmail();
    dlg.close();
    aviso('Configurações salvas neste navegador.', 'ok');
    // Confere em segundo plano quem é você com essa chave (admin/usuário)
    if (cfg.url && cfg.chave) {
      atualizarPapel(cfg).catch((e) => { log.warn('Conexão salva, mas o teste falhou', e.message); aviso('Configuração salva, mas o teste de conexão falhou: ' + e.message, 'alerta', 8000); });
    }
  }));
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
      saida.textContent = `✅ Conectado como ${r.papel === 'admin' ? 'administrador' : r.nome}. Backend v${r.versao}. ` +
        `Pode enviar para: ${r.destinatarios || '—'}. Backup ${r.backup ? 'ligado' : 'desligado'}.`;
      mostrarPapel({ papel: r.papel, nome: r.nome, emailUsuario: r.email });
    } catch (e) {
      saida.textContent = '❌ ' + e.message;
    }
  }));

  function atualizarDicaEmail() {
    const cfg = Config.ler();
    $('dicaEmail').textContent = cfg.url && cfg.chave
      ? 'Enviado pelo backend do Guarial (conta Google do administrador), só para os destinos liberados.'
      : 'Para enviar por e-mail, configure o backend ou peça acesso em ⚙️ Configurações.';
  }

  // ---------- Pedir acesso ----------
  $('btnPedirAcesso').addEventListener('click', () => comBotaoOcupado($('btnPedirAcesso'), async () => {
    const saida = $('resultadoPedido');
    const url = $('cfgUrl').value.trim();
    const nome = $('pedNome').value.trim();
    const email = $('pedEmail').value.trim();
    if (!RE_URL_BACKEND.test(url)) { saida.textContent = '❌ Preencha a URL do backend (ela vem no link de convite) na seção Conexão.'; $('secConexao').open = true; return; }
    if (nome.length < 2) { saida.textContent = '❌ Informe seu nome.'; $('pedNome').focus(); return; }
    if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) { saida.textContent = '❌ Informe um e-mail válido.'; $('pedEmail').focus(); return; }
    saida.textContent = 'Enviando…';
    try {
      const r = await chamarBackend('solicitarAcesso', { nome, email, motivo: $('pedMotivo').value.trim(), pagina: location.origin + location.pathname },
        { timeoutMs: 30000, cfg: { url, chave: '' }, semChave: true });
      saida.textContent = '✅ ' + r.mensagem;
      // Guarda a URL (sem chave) para quando o link de aprovação chegar
      const atual = Config.ler();
      if (!atual.url) Config.salvar({ ...atual, url, emailPadrao: atual.emailPadrao || email });
    } catch (e) {
      saida.textContent = '❌ ' + e.message;
    }
  }));

  // ---------- Administração ----------
  function linhaAdmin(principal, detalhe, botoes, inativo) {
    const quem = el('div', { class: 'quem' }, el('strong', { text: principal }), el('small', { text: detalhe }));
    return el('div', { class: 'item-admin' + (inativo ? ' inativo' : '') }, quem, ...(botoes.length ? [el('div', { class: 'linha' }, ...botoes)] : []));
  }
  function botaoAdmin(rotulo, classe, fn) {
    const b = el('button', { type: 'button', class: `btn ${classe} btn-pequeno`, text: rotulo });
    b.addEventListener('click', () => comBotaoOcupado(b, fn));
    return b;
  }
  const dataCurta = (iso) => { try { return iso ? new Date(iso).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' }) : '—'; } catch (e) { return iso; } };

  function renderizarAdmin(d) {
    $('adminInfo').textContent = ` Backend v${d.versao} · ${d.cotaEmail} e-mails restantes hoje · admin: ${d.admin}`;
    const ped = $('adminPedidos');
    ped.replaceChildren(...(d.pedidos.length ? d.pedidos.map((p) => linhaAdmin(
      `${p.nome} <${p.email}>`, `${p.motivo ? '“' + p.motivo + '” · ' : ''}pedido em ${dataCurta(p.criadoEm)}`,
      [botaoAdmin('✅ Aprovar', 'btn-primario', () => decidirPedido(p.id, 'aprovar')), botaoAdmin('✖ Recusar', 'btn-claro', () => decidirPedido(p.id, 'recusar'))],
    )) : [el('p', { class: 'dica', text: 'Nenhum pedido aguardando.' })]));
    const us = $('adminUsuarios');
    us.replaceChildren(...(d.usuarios.length ? d.usuarios.slice().reverse().map((u) => linhaAdmin(
      `${u.nome} <${u.email}>`, `${u.status} · desde ${dataCurta(u.criadoEm)} · último uso ${dataCurta(u.ultimoUso)} · ${u.usos} uso(s)`,
      u.status === 'ativo' ? [botaoAdmin('Revogar', 'btn-claro', () => revogar(u))] : [], u.status !== 'ativo',
    )) : [el('p', { class: 'dica', text: 'Ninguém além de você ainda.' })]));
    $('adminDestinatarios').value = d.destinatarios.join('\n');
    $('adminBackupAtivo').checked = d.backup.ativo;
    $('adminBackupEmail').value = d.backup.email;
    $('adminBackupHora').value = d.backup.hora;
    const links = $('adminBackupLinks');
    links.replaceChildren();
    if (d.backup.pastaUrl) links.append(el('a', { href: d.backup.pastaUrl, target: '_blank', rel: 'noopener', text: '📁 Pasta de backup no Drive' }), ' · ');
    if (d.backup.planilhaUrl) links.append(el('a', { href: d.backup.planilhaUrl, target: '_blank', rel: 'noopener', text: '📊 Planilha de registro' }));
  }

  async function carregarAdmin() {
    $('adminInfo').textContent = ' Carregando…';
    try {
      renderizarAdmin(await chamarBackend('adminListar', {}, { timeoutMs: 45000 }));
    } catch (e) {
      $('adminInfo').textContent = ' ❌ ' + e.message;
    }
  }
  async function decidirPedido(id, decisao) {
    try { const r = await chamarBackend('adminDecidir', { id, decisao }); aviso(r.mensagem, 'ok', 6000); } catch (e) { aviso(e.message, 'erro', 8000); }
    await carregarAdmin();
  }
  async function revogar(u) {
    if (!confirm(`Revogar o acesso de ${u.nome} <${u.email}>? A chave dele(a) deixa de funcionar em todos os aparelhos.`)) return;
    try { const r = await chamarBackend('adminRevogar', { id: u.id }); aviso(r.mensagem, 'ok'); } catch (e) { aviso(e.message, 'erro', 8000); }
    await carregarAdmin();
  }
  $('secAdmin').addEventListener('toggle', () => { if ($('secAdmin').open) carregarAdmin(); });
  $('btnAdminCarregar').addEventListener('click', () => comBotaoOcupado($('btnAdminCarregar'), carregarAdmin));
  $('btnAdminSalvarDest').addEventListener('click', () => comBotaoOcupado($('btnAdminSalvarDest'), async () => {
    const lista = $('adminDestinatarios').value.split(/[\s,;]+/).map((s) => s.trim()).filter(Boolean);
    try { const r = await chamarBackend('adminDestinatarios', { lista }); $('adminDestinatarios').value = r.destinatarios.join('\n'); aviso(`${r.destinatarios.length} destinatário(s) liberado(s).`, 'ok'); } catch (e) { aviso(e.message, 'erro', 8000); }
  }));
  $('btnAdminSalvarBackup').addEventListener('click', () => comBotaoOcupado($('btnAdminSalvarBackup'), async () => {
    try {
      renderizarAdmin(await chamarBackend('adminBackup', { ativo: $('adminBackupAtivo').checked, email: $('adminBackupEmail').value.trim(), hora: Number($('adminBackupHora').value) }));
      aviso('Backup atualizado.', 'ok');
    } catch (e) { aviso(e.message, 'erro', 8000); }
  }));
  $('btnAdminResumo').addEventListener('click', () => comBotaoOcupado($('btnAdminResumo'), async () => {
    try { const r = await chamarBackend('adminResumoAgora', {}, { timeoutMs: 60000 }); aviso(r.mensagem, 'ok', 7000); } catch (e) { aviso(e.message, 'erro', 8000); }
  }));

  // ---------- Cópia de segurança (download/compartilhamento; o e-mail o backend já guarda) ----------
  async function enviarBackup(arquivos, tipo) {
    const cfg = Config.ler();
    if (!cfg.url || !cfg.chave) { log.debug('Backup não enviado: backend não configurado neste navegador'); return; }
    try {
      const origem = fonteAtual ? fonteAtual.url : '';
      const r = await chamarBackend('backup', { tipo, origem, ...(await pacoteDeAnexos(arquivos)) }, { timeoutMs: 90000 });
      if (r.backup && r.backup.salvo) { log.info('Cópia de segurança salva no Drive', r.backup.arquivo); aviso('☁️ Cópia de segurança salva no Drive.', 'info', 2500); }
      else log.info('Backup não salvo', r.backup && r.backup.motivo);
    } catch (e) {
      log.warn('Falha ao enviar a cópia de segurança (o arquivo foi entregue normalmente)', e.message);
    }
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

  // ---------- Convite (link/QR só com a URL do backend, sem chave) ----------
  let linkConvite = '';
  $('btnGerarConvite').addEventListener('click', () => {
    const area = $('areaConvite');
    if (!area.hidden) { area.hidden = true; $('caixaConvite').replaceChildren(); $('btnGerarConvite').textContent = 'Mostrar convite'; return; }
    const url = $('cfgUrl').value.trim();
    if (!RE_URL_BACKEND.test(url)) { aviso('Preencha a URL do backend primeiro.', 'alerta'); return; }
    linkConvite = `${location.origin}${location.pathname}#convite=${base64urlCodificar(JSON.stringify({ v: 1, u: url }))}`;
    const qr = window.qrcode(0, 'M');
    qr.addData(linkConvite, 'Byte');
    qr.make();
    $('caixaConvite').innerHTML = qr.createSvgTag({ cellSize: 4, margin: 4, scalable: true });
    area.hidden = false;
    $('btnGerarConvite').textContent = 'Ocultar convite';
    log.info('Convite gerado (sem chave)', { tamanhoLink: linkConvite.length });
  });
  $('btnCopiarConvite').addEventListener('click', async () => {
    try { await navigator.clipboard.writeText(linkConvite); aviso('Link do convite copiado. Ele não contém a sua chave.', 'ok'); } catch (e) { aviso('Não foi possível copiar: ' + e.message, 'erro'); }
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
  dlg.addEventListener('close', () => {
    ocultarQr('configurações fechadas');
    $('areaConvite').hidden = true;
    $('caixaConvite').replaceChildren();
    $('btnGerarConvite').textContent = 'Mostrar convite';
  });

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

  function processarConvite(bruto) {
    limparHashDaBarra();
    try {
      const pacote = JSON.parse(base64urlDecodificar(bruto));
      const url = String(pacote.u || '').trim();
      if (pacote.v !== 1 || !RE_URL_BACKEND.test(url)) throw new Error('convite inválido');
      const atual = Config.ler();
      if (atual.chave && atual.url === url) { aviso('Você já tem acesso a este Guarial. ✔', 'ok'); return; }
      log.info('Convite recebido', { url });
      abrirConfig('secPedir');
      $('cfgUrl').value = url;
      $('pedNome').focus();
      aviso('Preencha seu nome e e-mail e clique em Enviar pedido.', 'info', 7000);
    } catch (e) {
      log.error('Convite inválido', e.message);
      aviso('O link de convite está incompleto ou corrompido.', 'erro', 8000);
    }
  }

  function processarLinkDeConfiguracao() {
    const hash = location.hash || '';
    if (hash.startsWith('#convite=')) { processarConvite(hash.slice(9)); return; }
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
      const r = await atualizarPapel(cfg);
      aviso(`✅ Este dispositivo está pronto${r.papel === 'usuario' ? ', ' + r.nome : ''}. Backend v${r.versao}.`, 'ok', 6000);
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
    definirFormatoDoc(PADRAO_DOC, 'novo documento');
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
    log.debug('Bibliotecas', { docx: !!window.docx, Readability: !!window.Readability, DOMPurify: !!window.DOMPurify, qrcode: typeof window.qrcode === 'function', tema: !!window.GuarialTema, pdf: !!window.GuarialPdf, revisor: !!window.GuarialRevisor });
    for (const [nome, ok] of [['docx.js', !!window.docx], ['Readability', !!window.Readability], ['DOMPurify', !!window.DOMPurify], ['qrcode', typeof window.qrcode === 'function'], ['tema.js', !!window.GuarialTema], ['pdf.js', !!window.GuarialPdf], ['revisor.js', !!window.GuarialRevisor]]) {
      if (!ok) { log.error(`Biblioteca ${nome} não carregou`); aviso(`Falha ao carregar ${nome}. Recarregue a página.`, 'erro', 10000); }
    }

    // Altura real do topo (o painel lateral começa logo abaixo dele)
    const medirTopo = () => document.documentElement.style.setProperty('--altura-topo', document.querySelector('.topo').offsetHeight + 'px');
    medirTopo();
    window.addEventListener('resize', debounce(medirTopo, 150));

    preencherSeletores();
    definirFormatoDoc(PADRAO_DOC);

    // Restaura o rascunho, limpando qualquer HTML fora do permitido
    const rascunho = lsGet(LS.rascunho, null);
    if (rascunho && rascunho.html && window.DOMPurify) {
      editor.innerHTML = sanitizarHtmlDoEditor(rascunho.html);
      normalizarEditor();
      if (rascunho.formato) definirFormatoDoc(rascunho.formato, 'rascunho restaurado');
      const quando = new Date(rascunho.salvoEm).toLocaleString('pt-BR');
      log.info(`Rascunho restaurado (salvo em ${quando})`);
      $('estadoRascunho').textContent = 'Rascunho restaurado de ' + quando;
    } else {
      editor.innerHTML = '<p><br></p>';
    }

    // Formato do arquivo (.docx / .pdf / os dois)
    const formatoSalvo = lsGet(LS.formatoArquivo, 'docx');
    const radio = document.querySelector(`input[name="formatoArquivo"][value="${FORMATOS_ARQUIVO[formatoSalvo] ? formatoSalvo : 'docx'}"]`);
    if (radio) radio.checked = true;
    atualizarBotoesFormato();

    // Revisor ortográfico (liga sozinho se estava ligado da última vez)
    if (window.GuarialRevisor) {
      try { revisor = window.GuarialRevisor.iniciar({ editor, log, aviso, lsGet, lsSet }); } catch (e) { log.error('Revisor não iniciou', e.message); }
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
  window.Guarial = { VERSAO, getAnalise: () => analise, renderizarAnalise, definirFormatoDoc, aplicarNoTrecho, extrairParagrafosDoHtml, extrairArtigoDoHtml, htmlDoArtigo, lerParagrafos, gerarDocx, gerarPdf, gerarArquivos, sanitizarTitulo, revisor: () => revisor, log: Log };
})();
