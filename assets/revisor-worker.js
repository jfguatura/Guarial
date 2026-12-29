/*
 * Guarial — worker do revisor ortográfico.
 * Roda o Hunspell (WebAssembly) com o dicionário pt-BR do projeto VERO (LibreOffice), fora da tela principal,
 * para a digitação não travar. Nada sai do aparelho: o dicionário vem do próprio site e fica no cache do navegador.
 *
 * Mensagens (todas com "id", respondidas com o mesmo "id"):
 *   { tipo: 'iniciar', aff, dic }            → { ok, ms, bytes }
 *   { tipo: 'verificar', palavras: [...] }   → { erradas: [...] }
 *   { tipo: 'sugerir', palavra }             → { sugestoes: [...] }
 *   { tipo: 'adicionar', palavras: [...] }   → { ok }
 *   { tipo: 'remover', palavras: [...] }     → { ok }
 */
'use strict';
importScripts('vendor/hunspell.min.js');

let hunspell = null;
let iniciando = null;

function log(nivel, msg, dados) { self.postMessage({ tipo: 'log', nivel, msg, dados }); }

async function iniciar(aff, dic) {
  const t0 = performance.now();
  const [fabrica, bAff, bDic] = await Promise.all([
    self.GuarialHunspell.loadModule(),
    fetch(aff).then((r) => { if (!r.ok) throw new Error('Dicionário (.aff) indisponível: HTTP ' + r.status); return r.arrayBuffer(); }),
    fetch(dic).then((r) => { if (!r.ok) throw new Error('Dicionário (.dic) indisponível: HTTP ' + r.status); return r.arrayBuffer(); }),
  ]);
  const tBaixado = performance.now();
  const pAff = fabrica.mountBuffer(new Uint8Array(bAff), 'pt_BR.aff');
  const pDic = fabrica.mountBuffer(new Uint8Array(bDic), 'pt_BR.dic');
  hunspell = fabrica.create(pAff, pDic);
  const ms = Math.round(performance.now() - t0);
  log('debug', `Hunspell pronto: download ${Math.round(tBaixado - t0)} ms, carga ${Math.round(performance.now() - tBaixado)} ms`);
  return { ok: true, ms, bytes: bAff.byteLength + bDic.byteLength };
}

/** Palavra com hífen (guarda-chuva, disse-lhe): vale se o todo existir ou se cada parte existir. */
function correta(p) {
  if (hunspell.spell(p)) return true;
  if (p.includes('-')) return p.split('-').every((parte) => parte && hunspell.spell(parte));
  return false;
}

self.onmessage = async (e) => {
  const m = e.data || {};
  try {
    let resposta;
    if (m.tipo === 'iniciar') {
      if (!iniciando) iniciando = iniciar(m.aff, m.dic);
      resposta = await iniciando;
    } else {
      if (!hunspell) await iniciando;
      if (!hunspell) throw new Error('Revisor não iniciado.');
      if (m.tipo === 'verificar') {
        const t0 = performance.now();
        const erradas = (m.palavras || []).filter((p) => !correta(p));
        resposta = { erradas, ms: Math.round(performance.now() - t0) };
      } else if (m.tipo === 'sugerir') {
        const t0 = performance.now();
        resposta = { sugestoes: hunspell.suggest(String(m.palavra || '')).slice(0, 8), ms: Math.round(performance.now() - t0) };
      } else if (m.tipo === 'adicionar') {
        (m.palavras || []).forEach((p) => hunspell.addWord(String(p)));
        resposta = { ok: true };
      } else if (m.tipo === 'remover') {
        (m.palavras || []).forEach((p) => hunspell.removeWord(String(p)));
        resposta = { ok: true };
      } else {
        throw new Error('Mensagem desconhecida: ' + m.tipo);
      }
    }
    self.postMessage({ id: m.id, ...resposta });
  } catch (err) {
    iniciando = m.tipo === 'iniciar' ? null : iniciando;
    self.postMessage({ id: m.id, erro: String(err && err.message || err) });
  }
};
