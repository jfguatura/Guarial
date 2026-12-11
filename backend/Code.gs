/**
 * Guarial — backend no Google Apps Script.
 *
 * Faz só duas coisas que a página (GitHub Pages) não consegue fazer sozinha no navegador:
 *   - "extrair": baixa o HTML de uma URL (o navegador bloqueia por CORS) e devolve para a página;
 *     o Readability e a formatação rodam na página, não aqui.
 *   - "email": envia o .docx gerado na página como anexo, a partir da SUA conta Google.
 *
 * Segurança:
 *   - Toda chamada exige a CHAVE_ACESSO (Propriedades do script; nunca vai para o GitHub).
 *   - E-mail só sai para endereços em DESTINATARIOS_PERMITIDOS (impede uso como "relé" de spam).
 *   - Limite de chamadas por minuto e bloqueio temporário após várias chaves erradas.
 *   - Não guarda nada: nem o texto, nem o arquivo, nem as URLs (só o log de execução do Apps Script).
 *
 * Propriedades do script (Configurações do projeto → Propriedades do script):
 *   CHAVE_ACESSO               uma senha longa e aleatória (ex.: 40 caracteres)
 *   DESTINATARIOS_PERMITIDOS   e-mails separados por vírgula (ex.: eu@gmail.com,eu@presidencia.gov.br)
 *
 * Implantação: Implantar → Nova implantação → Tipo "App da Web"
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 */

const VERSAO_BACKEND = '2.0.0';
const LIMITE_CHAMADAS_POR_MINUTO = 30;
const LIMITE_FALHAS_CHAVE = 10;           // em 15 minutos → bloqueia por 15 minutos
const TAMANHO_MAX_PAGINA = 15 * 1024 * 1024;
const TAMANHO_MAX_ANEXO = 10 * 1024 * 1024;
const USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:132.0) Gecko/20100101 Firefox/132.0';

// ================================================================
// ENTRADA
// ================================================================

function doGet() {
  // Não revela nada além de que o serviço existe
  return responder({ ok: true, servico: 'Guarial', versao: VERSAO_BACKEND });
}

function doPost(e) {
  const inicio = Date.now();
  let acao = '(desconhecida)';
  try {
    const corpo = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    acao = String(corpo.acao || '');
    console.log('[Guarial] Requisição recebida: ação=%s, tamanho=%s bytes', acao, (e.postData.contents || '').length);

    verificarLimiteDeUso();
    verificarChave(corpo.chave);

    let resultado;
    switch (acao) {
      case 'ping':    resultado = acaoPing(); break;
      case 'extrair': resultado = acaoExtrair(corpo); break;
      case 'email':   resultado = acaoEmail(corpo); break;
      default: throw erroUsuario('Ação inválida: ' + acao);
    }
    console.log('[Guarial] Ação %s concluída em %s ms', acao, Date.now() - inicio);
    return responder(Object.assign({ ok: true }, resultado));
  } catch (err) {
    const msg = err && err.usuario ? err.message : 'Erro interno no backend: ' + (err && err.message || err);
    console.error('[Guarial] Ação %s falhou em %s ms: %s', acao, Date.now() - inicio, err && err.stack || err);
    return responder({ ok: false, erro: msg });
  }
}

// ================================================================
// AÇÕES
// ================================================================

function acaoPing() {
  return { versao: VERSAO_BACKEND, destinatarios: listarDestinatarios().join(', ') };
}

function acaoExtrair(corpo) {
  const url = validarUrl(corpo.url);
  console.log('[Guarial] Buscando %s', url);

  const resp = UrlFetchApp.fetch(url, {
    method: 'get',
    followRedirects: true,
    muteHttpExceptions: true,
    validateHttpsCertificates: true,
    headers: {
      'User-Agent': USER_AGENT,
      'Accept': 'text/html,application/xhtml+xml;q=0.9,*/*;q=0.8',
      'Accept-Language': 'pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7',
    },
  });

  const status = resp.getResponseCode();
  const cabecalhos = resp.getHeaders();
  const tipo = String(cabecalhos['Content-Type'] || cabecalhos['content-type'] || '').toLowerCase();
  console.log('[Guarial] HTTP %s, Content-Type: %s', status, tipo || '(ausente)');

  if (status >= 400) throw erroUsuario('O site respondeu com erro HTTP ' + status + (status === 403 ? ' (provável bloqueio anti-robô).' : '.'));
  if (tipo && tipo.indexOf('html') === -1 && tipo.indexOf('xml') === -1) {
    throw erroUsuario('O link não é uma página HTML (tipo do conteúdo: ' + tipo.split(';')[0] + ').');
  }

  const bytes = resp.getContent();
  if (bytes.length > TAMANHO_MAX_PAGINA) throw erroUsuario('A página é grande demais para ser processada.');

  // Charset: cabeçalho → <meta charset> → UTF-8 (evita "AÃ§Ã£o" em sites antigos em ISO-8859-1)
  let charset = (tipo.match(/charset=([^;\s]+)/) || [])[1];
  if (!charset) {
    const inicioHtml = Utilities.newBlob(bytes.slice(0, 4096)).getDataAsString('ISO-8859-1');
    charset = (inicioHtml.match(/<meta[^>]+charset\s*=\s*["']?\s*([\w-]+)/i) || [])[1];
  }
  charset = (charset || 'UTF-8').replace(/["']/g, '');
  let html;
  try {
    html = resp.getContentText(charset);
  } catch (err) {
    console.warn('[Guarial] Charset "%s" inválido (%s); usando UTF-8', charset, err.message);
    charset = 'UTF-8';
    html = resp.getContentText('UTF-8');
  }
  console.log('[Guarial] HTML decodificado: %s caracteres, charset %s', html.length, charset);
  return { html: html, charset: charset, status: status, bytes: bytes.length };
}

function acaoEmail(corpo) {
  const para = String(corpo.para || '').trim().toLowerCase();
  const permitidos = listarDestinatarios();
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(para)) throw erroUsuario('E-mail de destino inválido.');
  if (permitidos.indexOf(para) === -1) {
    throw erroUsuario('Destino não liberado. Inclua "' + para + '" em DESTINATARIOS_PERMITIDOS nas propriedades do script.');
  }

  const nomeArquivo = limparNomeArquivo(corpo.nomeArquivo);
  const bytes = Utilities.base64Decode(String(corpo.base64 || ''));
  if (!bytes.length) throw erroUsuario('Anexo vazio.');
  if (bytes.length > TAMANHO_MAX_ANEXO) throw erroUsuario('Anexo grande demais.');
  // Um .docx é um ZIP: confere a assinatura "PK" para não aceitar qualquer coisa como anexo
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4B) throw erroUsuario('O anexo não parece ser um .docx válido.');

  const assunto = String(corpo.assunto || nomeArquivo).replace(/[\r\n]+/g, ' ').slice(0, 200);
  const origem = /^https?:\/\//i.test(String(corpo.origem || '')) ? String(corpo.origem).slice(0, 2000) : '';
  const texto = 'Segue em anexo o documento formatado (Arial 16) gerado pelo Guarial.\n\n' +
    'Arquivo: ' + nomeArquivo + '\n' + (origem ? 'Fonte: ' + origem + '\n' : '');

  const quotaAntes = MailApp.getRemainingDailyQuota();
  if (quotaAntes < 1) throw erroUsuario('Cota diária de e-mails do Google esgotada. Tente amanhã.');

  MailApp.sendEmail({
    to: para,
    subject: '[Guarial] ' + assunto,
    body: texto,
    name: 'Guarial',
    attachments: [Utilities.newBlob(bytes, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', nomeArquivo)],
  });
  console.log('[Guarial] E-mail enviado para %s (%s bytes). Cota restante: %s', para, bytes.length, quotaAntes - 1);
  return { enviadoPara: para, cotaRestante: quotaAntes - 1 };
}

// ================================================================
// SEGURANÇA
// ================================================================

function verificarChave(chaveRecebida) {
  const props = PropertiesService.getScriptProperties();
  const chave = props.getProperty('CHAVE_ACESSO');
  if (!chave || chave.length < 16) {
    throw erroUsuario('Backend sem CHAVE_ACESSO configurada (mínimo de 16 caracteres) nas propriedades do script.');
  }
  const cache = CacheService.getScriptCache();
  const falhas = Number(cache.get('falhas_chave') || 0);
  if (falhas >= LIMITE_FALHAS_CHAVE) throw erroUsuario('Muitas tentativas com chave errada. Aguarde 15 minutos.');

  if (!compararSeguro(String(chaveRecebida || ''), chave)) {
    cache.put('falhas_chave', String(falhas + 1), 15 * 60);
    console.warn('[Guarial] Chave inválida (falha %s de %s)', falhas + 1, LIMITE_FALHAS_CHAVE);
    throw erroUsuario('Chave de acesso inválida.');
  }
}

/** Comparação em tempo constante (não revela quantos caracteres batem). */
function compararSeguro(a, b) {
  let dif = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    dif |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  }
  return dif === 0;
}

function verificarLimiteDeUso() {
  const cache = CacheService.getScriptCache();
  const chave = 'uso_' + Math.floor(Date.now() / 60000);
  const usos = Number(cache.get(chave) || 0) + 1;
  cache.put(chave, String(usos), 120);
  if (usos > LIMITE_CHAMADAS_POR_MINUTO) throw erroUsuario('Muitas chamadas em pouco tempo. Aguarde um minuto.');
}

function validarUrl(bruta) {
  const url = String(bruta || '').trim();
  const m = url.match(/^https?:\/\/([^\/?#:@]+)(?::\d+)?(?:[\/?#]|$)/i);
  if (!m || url.length > 2000) throw erroUsuario('URL inválida. Use um link começando com http:// ou https://');
  const host = m[1].toLowerCase();
  // Não aceita endereços internos/locais (defesa extra; o Apps Script roda na rede do Google)
  if (/^(localhost|0\.0\.0\.0|127\.|10\.|192\.168\.|169\.254\.|172\.(1[6-9]|2\d|3[01])\.)/.test(host) || host.indexOf('[') === 0 ||
      /\.(local|internal|localhost)$/.test(host) || /^metadata(\.|$)/.test(host)) {
    throw erroUsuario('Endereço não permitido.');
  }
  return url;
}

function listarDestinatarios() {
  const bruto = PropertiesService.getScriptProperties().getProperty('DESTINATARIOS_PERMITIDOS') || '';
  return bruto.split(/[,;\s]+/).map(function (s) { return s.trim().toLowerCase(); }).filter(Boolean);
}

function limparNomeArquivo(nome) {
  let n = String(nome || 'Documento.docx').replace(/[\x00-\x1f\\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim();
  if (!/\.docx$/i.test(n)) n += '.docx';
  return n.slice(-150);
}

// ================================================================
// AUXILIARES
// ================================================================

function erroUsuario(msg) {
  const e = new Error(msg);
  e.usuario = true; // mensagem segura para mostrar na página
  return e;
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Rode esta função UMA vez pelo editor (botão ▶ Executar) para autorizar os serviços
 * (envio de e-mail e acesso a URLs externas) e conferir as propriedades.
 */
function configurarETestar() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CHAVE_ACESSO')) {
    const chave = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    props.setProperty('CHAVE_ACESSO', chave);
    console.log('[Guarial] CHAVE_ACESSO criada automaticamente. Copie-a em Configurações do projeto → Propriedades do script.');
  }
  if (!props.getProperty('DESTINATARIOS_PERMITIDOS')) {
    props.setProperty('DESTINATARIOS_PERMITIDOS', Session.getEffectiveUser().getEmail());
    console.log('[Guarial] DESTINATARIOS_PERMITIDOS iniciado com o seu e-mail.');
  }
  console.log('[Guarial] Destinatários liberados: %s', listarDestinatarios().join(', '));
  console.log('[Guarial] Cota de e-mails restante hoje: %s', MailApp.getRemainingDailyQuota());
  const teste = UrlFetchApp.fetch('https://example.com', { muteHttpExceptions: true });
  console.log('[Guarial] Teste de busca de URL: HTTP %s', teste.getResponseCode());
}
