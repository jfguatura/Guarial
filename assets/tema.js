/*
 * Guarial: tema claro/escuro.
 * Carregado no <head>, ANTES do CSS ser aplicado, para a página não piscar em branco no tema escuro.
 * Preferência salva em localStorage "guarial.tema": "auto" (segue o sistema), "claro" ou "escuro".
 * Aplica o tema resolvido em <html data-tema="claro|escuro">; o CSS usa :root[data-tema="escuro"].
 */
(function () {
  'use strict';
  var CHAVE = 'guarial.tema';
  var ORDEM = ['auto', 'escuro', 'claro'];
  var midia = window.matchMedia ? window.matchMedia('(prefers-color-scheme: dark)') : null;

  function lerPreferencia() {
    try {
      var v = localStorage.getItem(CHAVE);
      return ORDEM.indexOf(v) >= 0 ? v : 'auto';
    } catch (e) { return 'auto'; }
  }

  function resolver(pref) {
    if (pref === 'claro' || pref === 'escuro') return pref;
    return midia && midia.matches ? 'escuro' : 'claro';
  }

  function aplicar(pref) {
    var tema = resolver(pref);
    var raiz = document.documentElement;
    raiz.setAttribute('data-tema', tema);
    raiz.setAttribute('data-tema-preferencia', pref);
    var meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', tema === 'escuro' ? '#15253b' : '#1f3a5f');
    console.debug('[Guarial tema] preferência=' + pref + ' → aplicado=' + tema);
    try { document.dispatchEvent(new CustomEvent('guarial:tema', { detail: { preferencia: pref, tema: tema } })); } catch (e) { /* navegador antigo */ }
    return tema;
  }

  function definir(pref) {
    if (ORDEM.indexOf(pref) < 0) pref = 'auto';
    try { localStorage.setItem(CHAVE, pref); } catch (e) { console.warn('[Guarial tema] não foi possível salvar a preferência', e); }
    return aplicar(pref);
  }

  // Se a preferência é "auto", acompanha a troca de tema do sistema em tempo real
  if (midia) {
    var aoMudarSistema = function () { if (lerPreferencia() === 'auto') aplicar('auto'); };
    if (midia.addEventListener) midia.addEventListener('change', aoMudarSistema);
    else if (midia.addListener) midia.addListener(aoMudarSistema);
  }

  aplicar(lerPreferencia());

  window.GuarialTema = {
    preferencia: lerPreferencia,
    atual: function () { return document.documentElement.getAttribute('data-tema'); },
    definir: definir,
    /** auto → escuro → claro → auto */
    alternar: function () {
      var atual = lerPreferencia();
      return definir(ORDEM[(ORDEM.indexOf(atual) + 1) % ORDEM.length]) && lerPreferencia();
    },
  };
})();
