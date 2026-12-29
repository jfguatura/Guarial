/*
 * Guarial — revisor ortográfico (pt-BR) com dicionário local.
 *
 * - O Hunspell roda num Web Worker (assets/revisor-worker.js); o texto NUNCA sai do aparelho.
 * - Os erros são sublinhados com a API de destaques do CSS (CSS.highlights): o HTML do editor não é alterado,
 *   então o .docx, o PDF, o rascunho e o Ctrl+Z não são afetados.
 * - Clique numa palavra sublinhada (ou use ◀ ▶) para ver sugestões, ignorar ou adicionar ao dicionário pessoal.
 * - Correções usam execCommand('insertText'): o Ctrl+Z desfaz.
 *
 * Uso: const revisor = GuarialRevisor.iniciar({ editor, log, aviso, lsGet, lsSet }); revisor.agendar() após mudanças.
 */
(function () {
  'use strict';

  const LS_REVISOR = 'guarial.revisor';
  const LS_PESSOAL = 'guarial.dicionarioPessoal';
  const NOME_DESTAQUE = 'guarial-ortografia';
  const NOME_ATUAL = 'guarial-ortografia-atual';
  const RE_PALAVRA = /[\p{L}\p{M}]+(?:[-'’][\p{L}\p{M}]+)*/gu;
  const RE_ANTES_IGNORA = /[\p{N}@_\/\\#.&=]/u;   // e-mail, URL, hashtag, número colado
  const RE_DEPOIS_IGNORA = /[\p{N}@_\/\\]/u;
  const RE_FIM_DE_FRASE = /(^|[.!?…:;"“”«»(\[—–-]|\n)\s*$/u;
  const MAX_PALAVRAS_POR_LOTE = 4000;

  function iniciar({ editor, log, aviso, lsGet, lsSet }) {
    const $ = (id) => document.getElementById(id);
    const suportaDestaque = typeof CSS !== 'undefined' && CSS.highlights && typeof Highlight === 'function';
    const prefs = Object.assign({ ligado: false, ignorarNomes: true }, lsGet(LS_REVISOR, {}));
    const pessoal = new Set(lsGet(LS_PESSOAL, []));
    const ignoradas = new Set(); // só nesta sessão
    const cache = new Map();     // palavra → true (certa) / false (errada)

    let worker = null, pronto = false, carregando = null, proximoId = 1;
    const pendentes = new Map();
    let erros = [];              // [{ range, palavra }]
    let atual = -1;
    let timer = null, versao = 0;

    // ---------- worker ----------
    function chamar(tipo, dados = {}) {
      return new Promise((resolve, reject) => {
        const id = proximoId++;
        pendentes.set(id, { resolve, reject });
        worker.postMessage({ id, tipo, ...dados });
      });
    }

    function carregar() {
      if (carregando) return carregando;
      const t0 = performance.now();
      mostrarEstado('⏳ Carregando o dicionário (≈ 1,7 MB na primeira vez)…');
      log.info('Revisor: iniciando o dicionário pt-BR (Hunspell/VERO)');
      carregando = (async () => {
        worker = new Worker('assets/revisor-worker.js');
        worker.onmessage = (e) => {
          const m = e.data || {};
          if (m.tipo === 'log') { (log[m.nivel] || log.debug)('Revisor (worker): ' + m.msg, m.dados); return; }
          const p = pendentes.get(m.id);
          if (!p) return;
          pendentes.delete(m.id);
          if (m.erro) p.reject(new Error(m.erro)); else p.resolve(m);
        };
        worker.onerror = (e) => {
          log.error('Revisor: erro no worker', e.message);
          for (const p of pendentes.values()) p.reject(new Error(e.message || 'falha no worker'));
          pendentes.clear();
        };
        const r = await chamar('iniciar', {
          aff: new URL('assets/dicionario/pt_BR.aff', location.href).href,
          dic: new URL('assets/dicionario/pt_BR.dic', location.href).href,
        });
        if (pessoal.size) await chamar('adicionar', { palavras: [...pessoal] });
        pronto = true;
        log.info(`Revisor pronto em ${Math.round(performance.now() - t0)} ms`, { dicionario: `${(r.bytes / 1048576).toFixed(1)} MB`, palavrasPessoais: pessoal.size, sublinhado: suportaDestaque ? 'CSS.highlights' : 'indisponível (só navegação)' });
      })().catch((err) => {
        carregando = null;
        if (worker) { worker.terminate(); worker = null; }
        log.error('Revisor: não foi possível carregar o dicionário', err.message);
        mostrarEstado('❌ Não foi possível carregar o dicionário. Tente de novo.');
        throw err;
      });
      return carregando;
    }

    // ---------- leitura do texto ----------
    /** Junta os nós de texto de cada parágrafo (palavras podem atravessar <b>, <i>, <span>). */
    function ocorrencias() {
      const lista = [];
      for (const bloco of editor.children) {
        const nos = [];
        let texto = '';
        const andar = document.createTreeWalker(bloco, NodeFilter.SHOW_TEXT);
        for (let n = andar.nextNode(); n; n = andar.nextNode()) { nos.push({ no: n, inicio: texto.length }); texto += n.data; }
        if (!texto.trim()) continue;
        const ponto = (pos) => {
          let k = nos.length - 1;
          while (k > 0 && nos[k].inicio > pos) k--;
          return { no: nos[k].no, offset: Math.min(pos - nos[k].inicio, nos[k].no.data.length) };
        };
        for (const m of texto.matchAll(RE_PALAVRA)) {
          const bruta = m[0];
          const ini = m.index, fim = ini + bruta.length;
          if (bruta.length < 2) continue;
          const antes = texto[ini - 1] || '', depois = texto[fim] || '', depois2 = texto[fim + 1] || '';
          if (antes && RE_ANTES_IGNORA.test(antes)) continue;
          if (depois && (RE_DEPOIS_IGNORA.test(depois) || (depois === '.' && /\p{L}/u.test(depois2)))) continue;
          if (bruta === bruta.toUpperCase()) continue; // siglas (PT, STF, IBGE)
          const palavra = bruta.replace(/’/g, "'").replace(/^['-]+|['-]+$/g, '');
          if (prefs.ignorarNomes && /^\p{Lu}/u.test(palavra) && !RE_FIM_DE_FRASE.test(texto.slice(Math.max(0, ini - 6), ini))) continue;
          lista.push({ palavra, ini, fim, ponto });
        }
      }
      return lista;
    }

    function aceita(p) {
      return pessoal.has(p) || pessoal.has(p.toLowerCase()) || ignoradas.has(p) || ignoradas.has(p.toLowerCase());
    }

    // ---------- verificação ----------
    async function verificar(motivo) {
      if (!prefs.ligado) return;
      const minhaVersao = ++versao;
      try { await carregar(); } catch (e) { return; }
      if (minhaVersao !== versao || !prefs.ligado) return;
      const t0 = performance.now();
      const lista = ocorrencias();
      const novas = [...new Set(lista.map((o) => o.palavra).filter((p) => !cache.has(p) && !aceita(p)))];
      for (let i = 0; i < novas.length; i += MAX_PALAVRAS_POR_LOTE) {
        const lote = novas.slice(i, i + MAX_PALAVRAS_POR_LOTE);
        let r;
        try { r = await chamar('verificar', { palavras: lote }); } catch (e) { log.error('Revisor: falha ao verificar', e.message); return; }
        const erradas = new Set(r.erradas);
        lote.forEach((p) => cache.set(p, !erradas.has(p)));
      }
      if (minhaVersao !== versao) return; // o texto mudou enquanto verificava: a próxima rodada vale
      erros = lista.filter((o) => cache.get(o.palavra) === false && !aceita(o.palavra)).map((o) => {
        const r = document.createRange();
        const a = o.ponto(o.ini), b = o.ponto(o.fim);
        r.setStart(a.no, a.offset); r.setEnd(b.no, b.offset);
        return { range: r, palavra: o.palavra };
      });
      atual = -1;
      pintar();
      const unicas = new Set(erros.map((e) => e.palavra)).size;
      mostrarEstado(erros.length
        ? `🔤 ${erros.length.toLocaleString('pt-BR')} possível(is) erro(s)${unicas !== erros.length ? ` (${unicas} palavra(s) diferentes)` : ''}${suportaDestaque ? '' : ' · use ◀ ▶ para ver'}`
        : '✔ Nenhum erro de ortografia encontrado');
      $('btnErroAnterior').disabled = $('btnErroProximo').disabled = !erros.length;
      log.debug(`Revisor: ${lista.length} palavra(s) lidas, ${novas.length} nova(s) consultada(s), ${erros.length} erro(s) — ${motivo || 'verificação'}`, { ms: Math.round(performance.now() - t0), exemplos: [...new Set(erros.map((e) => e.palavra))].slice(0, 12) });
    }

    function pintar() {
      if (!suportaDestaque) return;
      CSS.highlights.set(NOME_DESTAQUE, new Highlight(...erros.map((e) => e.range)));
      if (atual >= 0 && erros[atual]) CSS.highlights.set(NOME_ATUAL, new Highlight(erros[atual].range));
      else CSS.highlights.delete(NOME_ATUAL);
    }

    function limparDestaques() {
      erros = []; atual = -1;
      if (suportaDestaque) { CSS.highlights.delete(NOME_DESTAQUE); CSS.highlights.delete(NOME_ATUAL); }
    }

    function agendar(ms = 700) {
      if (!prefs.ligado) return;
      clearTimeout(timer);
      versao++; // invalida uma verificação em andamento (as posições das palavras mudaram)
      fecharPop();
      timer = setTimeout(() => verificar('após edição'), ms);
    }

    function mostrarEstado(texto) { $('estadoRevisor').textContent = texto; }

    // ---------- liga/desliga ----------
    function aplicarLigado(ligado, motivo) {
      prefs.ligado = ligado;
      lsSet(LS_REVISOR, prefs);
      $('btnRevisor').classList.toggle('ativo', ligado);
      $('btnRevisor').setAttribute('aria-pressed', String(ligado));
      $('barraRevisor').hidden = !ligado;
      // Com o revisor ligado, o corretor do navegador sai (para não sublinhar duas vezes)
      editor.setAttribute('spellcheck', ligado ? 'false' : 'true');
      log.info(`Revisor ${ligado ? 'ligado' : 'desligado'}${motivo ? ' — ' + motivo : ''}`);
      if (ligado) verificar('revisor ligado'); else { clearTimeout(timer); versao++; limparDestaques(); fecharPop(); }
    }

    // ---------- janelinha de sugestões ----------
    const pop = $('popRevisor');
    let erroDoPop = null;

    function fecharPop() {
      if (pop.hidden) return;
      pop.hidden = true; erroDoPop = null;
      if (suportaDestaque) CSS.highlights.delete(NOME_ATUAL);
    }

    async function abrirPop(indice, { selecionar = false } = {}) {
      const e = erros[indice];
      if (!e) return;
      atual = indice; erroDoPop = e;
      pintar();
      const rect = e.range.getBoundingClientRect();
      if (selecionar) {
        const sel = window.getSelection();
        sel.removeAllRanges(); sel.addRange(e.range.cloneRange());
        const alvo = e.range.startContainer.parentElement;
        if (alvo && (rect.top < 80 || rect.bottom > window.innerHeight - 40)) alvo.scrollIntoView({ block: 'center' });
      }
      $('popPalavra').textContent = e.palavra;
      const caixa = $('popSugestoes');
      caixa.replaceChildren(Object.assign(document.createElement('span'), { className: 'mudo', textContent: 'Buscando sugestões…' }));
      $('chkTrocarTodas').checked = false;
      const repeticoes = erros.filter((x) => x.palavra === e.palavra).length;
      $('linhaTrocarTodas').hidden = repeticoes < 2;
      $('contaRepeticoes').textContent = String(repeticoes);
      pop.hidden = false;
      posicionar();
      try {
        const r = await chamar('sugerir', { palavra: e.palavra });
        if (erroDoPop !== e) return;
        const sugestoes = r.sugestoes.map((s) => ajustarCaixa(e.palavra, s));
        log.debug(`Revisor: sugestões para "${e.palavra}"`, { sugestoes, ms: r.ms });
        caixa.replaceChildren(...(sugestoes.length ? sugestoes.map((s) => {
          const b = document.createElement('button');
          b.type = 'button'; b.className = 'btn btn-claro sugestao'; b.textContent = s;
          b.addEventListener('click', () => trocar(e, s, $('chkTrocarTodas').checked));
          return b;
        }) : [Object.assign(document.createElement('span'), { className: 'mudo', textContent: 'Sem sugestões.' })]));
        posicionar();
        const primeiro = caixa.querySelector('button');
        if (selecionar && primeiro) primeiro.focus({ preventScroll: true });
      } catch (err) {
        caixa.replaceChildren(Object.assign(document.createElement('span'), { className: 'mudo', textContent: 'Não foi possível buscar sugestões.' }));
        log.error('Revisor: falha nas sugestões', err.message);
      }
    }

    function posicionar() {
      if (!erroDoPop || pop.hidden) return;
      const r = erroDoPop.range.getBoundingClientRect();
      const larg = pop.offsetWidth, alt = pop.offsetHeight;
      let x = Math.min(Math.max(8, r.left), window.innerWidth - larg - 8);
      let y = r.bottom + 6;
      if (y + alt > window.innerHeight - 8) y = Math.max(8, r.top - alt - 6);
      pop.style.setProperty('--x', `${Math.round(x)}px`);
      pop.style.setProperty('--y', `${Math.round(y)}px`);
    }

    /** "Brasilia" → "Brasília"; se a palavra começa com maiúscula, a sugestão também. */
    function ajustarCaixa(original, sug) {
      if (/^\p{Lu}/u.test(original) && /^\p{Ll}/u.test(sug)) return sug[0].toUpperCase() + sug.slice(1);
      return sug;
    }

    function trocar(e, nova, todas) {
      const alvos = todas ? erros.filter((x) => x.palavra === e.palavra) : [e];
      const sel = window.getSelection();
      editor.focus();
      // De trás para a frente, para as posições das outras ocorrências não mudarem
      for (const a of alvos.slice().reverse()) {
        sel.removeAllRanges(); sel.addRange(a.range);
        const ok = document.execCommand('insertText', false, ajustarCaixa(a.range.toString(), nova));
        if (!ok) { a.range.deleteContents(); a.range.insertNode(document.createTextNode(nova)); }
      }
      log.info(`Revisor: "${e.palavra}" → "${nova}" (${alvos.length} ocorrência(s))`);
      fecharPop();
      cache.delete(nova);
      editor.dispatchEvent(new Event('input', { bubbles: true }));
      verificar('após correção');
    }

    async function ignorar(e) {
      ignoradas.add(e.palavra);
      log.info(`Revisor: "${e.palavra}" ignorada nesta sessão`);
      fecharPop();
      verificar('palavra ignorada');
    }

    async function adicionarAoPessoal(palavra) {
      palavra = palavra.trim();
      if (!palavra || /\s/.test(palavra)) return false;
      pessoal.add(palavra);
      lsSet(LS_PESSOAL, [...pessoal].sort((a, b) => a.localeCompare(b, 'pt-BR')));
      cache.delete(palavra);
      if (pronto) await chamar('adicionar', { palavras: [palavra] }).catch((err) => log.warn('Revisor: falha ao adicionar no Hunspell', err.message));
      atualizarContadorPessoal();
      log.info(`Revisor: "${palavra}" adicionada ao dicionário pessoal (${pessoal.size} palavra(s))`);
      return true;
    }

    async function removerDoPessoal(palavra) {
      pessoal.delete(palavra);
      lsSet(LS_PESSOAL, [...pessoal]);
      cache.delete(palavra);
      if (pronto) await chamar('remover', { palavras: [palavra] }).catch((err) => log.warn('Revisor: falha ao remover do Hunspell', err.message));
      atualizarContadorPessoal();
      log.info(`Revisor: "${palavra}" removida do dicionário pessoal`);
    }

    function atualizarContadorPessoal() { $('contadorPessoal').textContent = String(pessoal.size); }

    // ---------- navegação ----------
    function irPara(direcao) {
      if (!erros.length) return;
      let i;
      const sel = window.getSelection();
      if (atual >= 0) i = (atual + direcao + erros.length) % erros.length;
      else if (sel.rangeCount && editor.contains(sel.anchorNode)) {
        const cursor = sel.getRangeAt(0);
        i = direcao > 0
          ? erros.findIndex((e) => e.range.compareBoundaryPoints(Range.START_TO_END, cursor) > 0)
          : erros.map((e, k) => k).reverse().find((k) => erros[k].range.compareBoundaryPoints(Range.END_TO_START, cursor) < 0);
        if (i === -1 || i === undefined) i = direcao > 0 ? 0 : erros.length - 1;
      } else i = direcao > 0 ? 0 : erros.length - 1;
      abrirPop(i, { selecionar: true });
    }

    // ---------- eventos ----------
    $('btnRevisor').addEventListener('mousedown', (e) => e.preventDefault());
    $('btnRevisor').addEventListener('click', () => aplicarLigado(!prefs.ligado, 'botão da barra'));
    $('btnErroAnterior').addEventListener('click', () => irPara(-1));
    $('btnErroProximo').addEventListener('click', () => irPara(1));
    $('chkIgnorarNomes').checked = prefs.ignorarNomes;
    $('chkIgnorarNomes').addEventListener('change', () => {
      prefs.ignorarNomes = $('chkIgnorarNomes').checked;
      lsSet(LS_REVISOR, prefs);
      log.info(`Revisor: nomes próprios no meio da frase ${prefs.ignorarNomes ? 'ignorados' : 'verificados'}`);
      verificar('opção de nomes próprios');
    });
    $('popIgnorar').addEventListener('click', () => erroDoPop && ignorar(erroDoPop));
    $('popAdicionar').addEventListener('click', async () => {
      if (!erroDoPop) return;
      const p = erroDoPop.palavra;
      fecharPop();
      await adicionarAoPessoal(p);
      aviso(`"${p}" adicionada às suas palavras.`, 'ok', 2500);
      verificar('palavra adicionada');
    });
    $('popFechar').addEventListener('click', fecharPop);

    editor.addEventListener('click', () => {
      if (!prefs.ligado || !erros.length) return;
      const sel = window.getSelection();
      if (!sel.rangeCount || !sel.isCollapsed) return;
      const r = sel.getRangeAt(0);
      const i = erros.findIndex((e) => e.range.isPointInRange(r.startContainer, r.startOffset));
      if (i >= 0) abrirPop(i); else fecharPop();
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && !pop.hidden) { fecharPop(); editor.focus(); }
      if (prefs.ligado && e.key === 'F7') { e.preventDefault(); irPara(e.shiftKey ? -1 : 1); }
    });
    document.addEventListener('mousedown', (e) => { if (!pop.hidden && !pop.contains(e.target) && !editor.contains(e.target)) fecharPop(); });
    window.addEventListener('resize', posicionar);
    window.addEventListener('scroll', posicionar, { passive: true });

    // Dicionário pessoal (lista com remoção e inclusão manual)
    const dlg = $('dlgDicionario');
    function renderizarPessoal() {
      const lista = $('listaPessoal');
      const palavras = [...pessoal].sort((a, b) => a.localeCompare(b, 'pt-BR'));
      lista.replaceChildren(...(palavras.length ? palavras.map((p) => {
        const li = document.createElement('li');
        const s = document.createElement('span'); s.textContent = p;
        const b = document.createElement('button');
        b.type = 'button'; b.className = 'btn btn-claro btn-mini'; b.textContent = '✕'; b.title = `Remover "${p}"`;
        b.addEventListener('click', async () => { await removerDoPessoal(p); renderizarPessoal(); verificar('palavra removida'); });
        li.append(s, b);
        return li;
      }) : [Object.assign(document.createElement('li'), { className: 'mudo', textContent: 'Nenhuma palavra ainda. Use "Adicionar ao dicionário" nas sugestões.' })]));
    }
    $('btnDicionarioPessoal').addEventListener('click', () => { renderizarPessoal(); dlg.showModal(); });
    $('btnFecharDicionario').addEventListener('click', () => dlg.close());
    $('formPalavraPessoal').addEventListener('submit', async (e) => {
      e.preventDefault();
      const campo = $('campoPalavraPessoal');
      if (await adicionarAoPessoal(campo.value)) { campo.value = ''; renderizarPessoal(); verificar('palavra adicionada'); }
      else aviso('Digite uma palavra só, sem espaços.', 'alerta');
    });

    atualizarContadorPessoal();
    if (prefs.ligado) aplicarLigado(true, 'preferência salva');

    return {
      agendar,
      verificar,
      ligado: () => prefs.ligado,
      ligar: (v = true) => aplicarLigado(v, 'chamada externa'),
      erros: () => erros.map((e) => e.palavra),
      sugerir: async (p) => { await carregar(); return (await chamar('sugerir', { palavra: p })).sugestoes; },
    };
  }

  window.GuarialRevisor = { iniciar };
})();
