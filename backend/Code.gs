/**
 * Guarial — backend no Google Apps Script (v3.1).
 *
 * O que ele faz (a formatação, o .docx e o .pdf continuam 100% no navegador):
 *   - "extrair": baixa o HTML de uma URL (o navegador bloqueia por CORS);
 *   - "email": envia o .docx e o .pdf como anexos, a partir da conta Google do administrador;
 *   - "backup": guarda uma cópia de cada arquivo baixado/compartilhado/enviado numa pasta do Drive,
 *     registra numa planilha e manda um resumo diário por e-mail;
 *   - acesso de outras pessoas: pedido pela página → e-mail ao administrador com "Aprovar/Recusar" →
 *     a pessoa recebe um link de configuração com uma chave só dela (revogável);
 *   - administração pela página: pedidos, usuários, destinatários liberados e backup.
 *
 * Segurança:
 *   - Chave do administrador: CHAVE_ACESSO (Propriedades do script). Chaves de usuários: só o hash SHA-256 é guardado.
 *   - E-mail só sai para destinatários liberados (lista global + o próprio e-mail do usuário).
 *   - Limite de chamadas por minuto, de pedidos de acesso por hora e bloqueio após várias chaves erradas.
 *   - Funções internas terminam com "_": o Apps Script não deixa que elas sejam chamadas de fora.
 *
 * Propriedades do script (criadas/geridas automaticamente; dá para ver em Configurações do projeto):
 *   CHAVE_ACESSO, DESTINATARIOS_PERMITIDOS, USUARIOS, SOLICITACOES, ADMIN_EMAIL,
 *   BACKUP_ATIVO, BACKUP_EMAIL, RESUMO_HORA, PASTA_BACKUP_ID, PLANILHA_REGISTRO_ID, ULTIMO_RESUMO
 *
 * Implantação: Implantar → Nova implantação → Tipo "App da Web"
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * Depois de atualizar este código: rode configurarETestar() uma vez (novas autorizações: Drive, Planilhas,
 * gatilhos) e publique em Gerenciar implantações → Editar → Nova versão (a URL continua a mesma).
 */

const VERSAO_BACKEND = '3.1.0';
const FUSO = 'America/Sao_Paulo';
const LIMITE_CHAMADAS_POR_MINUTO = 40;
const LIMITE_FALHAS_CHAVE = 10;            // em 15 minutos → bloqueia por 15 minutos
const LIMITE_PEDIDOS_POR_HORA = 5;
const MAX_PEDIDOS_PENDENTES = 20;
const MAX_DESTINATARIOS = 50;
const TAMANHO_MAX_PAGINA = 15 * 1024 * 1024;
const TAMANHO_MAX_ANEXO = 10 * 1024 * 1024;        // por arquivo
const TAMANHO_MAX_ANEXOS = 20 * 1024 * 1024;       // soma dos arquivos de uma chamada
const MAX_ANEXOS = 3;
const MIME_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const MIME_PDF = 'application/pdf';
const USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:132.0) Gecko/20100101 Firefox/132.0';
const RE_EMAIL = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/;

// ================================================================
// ENTRADA (públicas)
// ================================================================

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.revisar) return paginaRevisao_(String(p.revisar), String(p.t || ''));
  // Não revela nada além de que o serviço existe
  return responder_({ ok: true, servico: 'Guarial', versao: VERSAO_BACKEND });
}

function doPost(e) {
  const inicio = Date.now();
  let acao = '(desconhecida)';
  try {
    const corpo = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    acao = String(corpo.acao || '');
    console.log('[Guarial] Requisição: ação=%s, tamanho=%s bytes', acao, (e.postData.contents || '').length);
    verificarLimiteDeUso_();

    // Única ação sem chave: pedir acesso
    if (acao === 'solicitarAcesso') return responder_(Object.assign({ ok: true }, acaoSolicitarAcesso_(corpo)));

    const quem = identificar_(corpo.chave);
    console.log('[Guarial] Identificado: %s (%s)', quem.nome, quem.papel);
    const soAdmin = function () { if (quem.papel !== 'admin') throw erroUsuario_('Só o administrador pode fazer isso.'); };

    let resultado;
    switch (acao) {
      case 'ping':               resultado = acaoPing_(quem); break;
      case 'extrair':            resultado = acaoExtrair_(corpo); break;
      case 'email':              resultado = acaoEmail_(corpo, quem); break;
      case 'backup':             resultado = acaoBackup_(corpo, quem); break;
      case 'adminListar':        soAdmin(); resultado = adminListar_(); break;
      case 'adminDecidir':       soAdmin(); resultado = { mensagem: decidirSolicitacao_(String(corpo.id || ''), corpo.decisao, 'página') }; break;
      case 'adminRevogar':       soAdmin(); resultado = adminRevogar_(String(corpo.id || '')); break;
      case 'adminDestinatarios': soAdmin(); resultado = adminDestinatarios_(corpo.lista); break;
      case 'adminBackup':        soAdmin(); resultado = adminBackup_(corpo); break;
      case 'adminResumoAgora':   soAdmin(); resultado = { mensagem: enviarResumo_(true) }; break;
      default: throw erroUsuario_('Ação inválida: ' + acao);
    }
    console.log('[Guarial] Ação %s concluída em %s ms', acao, Date.now() - inicio);
    return responder_(Object.assign({ ok: true }, resultado));
  } catch (err) {
    // Erro inesperado: na tela, só um aviso genérico com um código; o detalhe fica no log privado (Execuções)
    const codigo = Utilities.getUuid().slice(0, 8);
    const msg = err && err.usuario ? err.message : 'Erro interno no backend (código ' + codigo + '). Tente de novo.';
    if (!(err && err.usuario)) console.error('[Guarial] Código do erro: %s', codigo);
    console.error('[Guarial] Ação %s falhou em %s ms: %s', acao, Date.now() - inicio, err && err.stack || err);
    return responder_({ ok: false, erro: msg });
  }
}

/** Chamada pela página de revisão (link do e-mail). Exige o token secreto do pedido. */
function decidirPeloLink(id, token, decisao) {
  const pedido = lerJson_('SOLICITACOES', []).filter(function (s) { return s.id === String(id); })[0];
  if (!pedido || pedido.status !== 'pendente') return 'Este pedido não está mais pendente.';
  if (!pedido.tokenHash || !compararSeguro_(sha256_(String(token || '')), pedido.tokenHash)) return 'Link inválido.';
  return decidirSolicitacao_(pedido.id, decisao, 'link do e-mail');
}

/** Gatilho diário (criado por configurarETestar). */
function enviarResumoDiario() {
  enviarResumo_(false);
}

/**
 * Rode UMA vez pelo editor (▶ Executar) depois de colar/atualizar o código:
 * autoriza os serviços, cria chave/pasta/planilha que faltarem e agenda o resumo diário.
 */
function configurarETestar() {
  const props = PropertiesService.getScriptProperties();
  const dono = Session.getEffectiveUser().getEmail();
  if (!props.getProperty('CHAVE_ACESSO')) {
    props.setProperty('CHAVE_ACESSO', gerarSegredo_());
    console.log('[Guarial] CHAVE_ACESSO criada. Copie-a em Configurações do projeto → Propriedades do script.');
  }
  if (!props.getProperty('DESTINATARIOS_PERMITIDOS')) props.setProperty('DESTINATARIOS_PERMITIDOS', dono);
  if (!props.getProperty('ADMIN_EMAIL')) props.setProperty('ADMIN_EMAIL', dono);
  if (!props.getProperty('BACKUP_ATIVO')) props.setProperty('BACKUP_ATIVO', 'sim');
  if (!props.getProperty('BACKUP_EMAIL')) props.setProperty('BACKUP_EMAIL', dono);
  if (!props.getProperty('RESUMO_HORA')) props.setProperty('RESUMO_HORA', '20');

  const pasta = obterPastaBackup_();
  const planilha = obterPlanilha_();
  agendarResumo_(Number(props.getProperty('RESUMO_HORA')));

  console.log('[Guarial] Versão do backend: %s', VERSAO_BACKEND);
  console.log('[Guarial] Administrador: %s', props.getProperty('ADMIN_EMAIL'));
  console.log('[Guarial] Destinatários liberados: %s', listarDestinatarios_().join(', '));
  console.log('[Guarial] Backup: %s → pasta %s', props.getProperty('BACKUP_ATIVO'), pasta.getUrl());
  console.log('[Guarial] Registro: %s', planilha.getUrl());
  console.log('[Guarial] Resumo diário às %sh para %s', props.getProperty('RESUMO_HORA'), props.getProperty('BACKUP_EMAIL'));
  console.log('[Guarial] Cota de e-mails restante hoje: %s', MailApp.getRemainingDailyQuota());
  const teste = UrlFetchApp.fetch('https://example.com', { muteHttpExceptions: true });
  console.log('[Guarial] Teste de busca de URL: HTTP %s', teste.getResponseCode());
  try { console.log('[Guarial] URL do app da Web: %s', ScriptApp.getService().getUrl() || '(implante como App da Web)'); } catch (e) { /* sem implantação ainda */ }
}

// ================================================================
// IDENTIFICAÇÃO
// ================================================================

function identificar_(chaveRecebida) {
  const props = PropertiesService.getScriptProperties();
  const chaveAdmin = props.getProperty('CHAVE_ACESSO');
  if (!chaveAdmin || chaveAdmin.length < 16) throw erroUsuario_('Backend sem CHAVE_ACESSO configurada. Rode configurarETestar() no editor do Apps Script.');

  const cache = CacheService.getScriptCache();
  const falhas = Number(cache.get('falhas_chave') || 0);
  if (falhas >= LIMITE_FALHAS_CHAVE) throw erroUsuario_('Muitas tentativas com chave errada. Aguarde 15 minutos.');

  const chave = String(chaveRecebida || '');
  if (chave && compararSeguro_(chave, chaveAdmin)) {
    return { papel: 'admin', id: 'admin', nome: 'Administrador', email: emailAdmin_() };
  }
  if (chave.length >= 16) {
    const hash = sha256_(chave);
    const usuarios = lerJson_('USUARIOS', []);
    const u = usuarios.filter(function (x) { return compararSeguro_(x.hash, hash); })[0];
    if (u && u.status === 'ativo') {
      registrarUso_(u.id);
      return { papel: 'usuario', id: u.id, nome: u.nome, email: u.email };
    }
    if (u) {
      console.warn('[Guarial] Chave de usuário %s com status %s', u.id, u.status);
      throw erroUsuario_('Este acesso foi revogado. Peça um novo acesso ao administrador.');
    }
  }
  cache.put('falhas_chave', String(falhas + 1), 15 * 60);
  console.warn('[Guarial] Chave inválida (falha %s de %s)', falhas + 1, LIMITE_FALHAS_CHAVE);
  throw erroUsuario_('Chave de acesso inválida.');
}

/** Atualiza "último uso" no máximo a cada 10 minutos (evita gravar a cada chamada). */
function registrarUso_(idUsuario) {
  const cache = CacheService.getScriptCache();
  if (cache.get('uso_u_' + idUsuario)) return;
  cache.put('uso_u_' + idUsuario, '1', 600);
  comTrava_(function () {
    const usuarios = lerJson_('USUARIOS', []);
    usuarios.forEach(function (u) { if (u.id === idUsuario) { u.ultimoUso = agoraIso_(); u.usos = (u.usos || 0) + 1; } });
    gravarJson_('USUARIOS', usuarios);
  });
}

function destinatariosDe_(quem) {
  const lista = listarDestinatarios_();
  const proprio = quem.papel === 'admin' ? emailAdmin_() : quem.email;
  if (proprio && lista.indexOf(proprio.toLowerCase()) === -1) lista.unshift(proprio.toLowerCase());
  return lista;
}

// ================================================================
// AÇÕES
// ================================================================

function acaoPing_(quem) {
  return {
    versao: VERSAO_BACKEND, papel: quem.papel, nome: quem.nome, email: quem.email,
    destinatarios: destinatariosDe_(quem).join(', '),
    backup: PropertiesService.getScriptProperties().getProperty('BACKUP_ATIVO') !== 'nao',
  };
}

function acaoExtrair_(corpo) {
  const url = validarUrl_(corpo.url);
  console.log('[Guarial] Buscando %s', url);
  const resp = UrlFetchApp.fetch(url, {
    method: 'get', followRedirects: true, muteHttpExceptions: true, validateHttpsCertificates: true,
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
  if (status >= 400) throw erroUsuario_('O site respondeu com erro HTTP ' + status + (status === 403 ? ' (provável bloqueio anti-robô).' : '.'));
  if (tipo && tipo.indexOf('html') === -1 && tipo.indexOf('xml') === -1) {
    throw erroUsuario_('O link não é uma página HTML (tipo do conteúdo: ' + tipo.split(';')[0] + ').');
  }
  const bytes = resp.getContent();
  if (bytes.length > TAMANHO_MAX_PAGINA) throw erroUsuario_('A página é grande demais para ser processada.');

  // Charset: cabeçalho → <meta charset> → UTF-8
  let charset = (tipo.match(/charset=([^;\s]+)/) || [])[1];
  if (!charset) {
    const inicioHtml = Utilities.newBlob(bytes.slice(0, 4096)).getDataAsString('ISO-8859-1');
    charset = (inicioHtml.match(/<meta[^>]+charset\s*=\s*["']?\s*([\w-]+)/i) || [])[1];
  }
  charset = (charset || 'UTF-8').replace(/["']/g, '');
  let html;
  try { html = resp.getContentText(charset); } catch (err) {
    console.warn('[Guarial] Charset "%s" inválido (%s); usando UTF-8', charset, err.message);
    charset = 'UTF-8';
    html = resp.getContentText('UTF-8');
  }
  console.log('[Guarial] HTML decodificado: %s caracteres, charset %s', html.length, charset);
  return { html: html, charset: charset, status: status, bytes: bytes.length };
}

function acaoEmail_(corpo, quem) {
  const para = String(corpo.para || '').trim().toLowerCase();
  if (!RE_EMAIL.test(para)) throw erroUsuario_('E-mail de destino inválido.');
  if (destinatariosDe_(quem).indexOf(para) === -1) {
    throw erroUsuario_(quem.papel === 'admin'
      ? 'Destino não liberado. Inclua "' + para + '" em ⚙️ Configurações → Administração → Destinatários.'
      : 'Destino não liberado. Você pode enviar para ' + quem.email + ' ou para os destinos que o administrador liberar.');
  }
  const arqs = lerAnexos_(corpo);
  const assunto = String(corpo.assunto || arqs[0].nome).replace(/[\r\n]+/g, ' ').slice(0, 200);
  const origem = urlSegura_(corpo.origem);
  const quota = MailApp.getRemainingDailyQuota();
  if (quota < 1) throw erroUsuario_('Cota diária de e-mails do Google esgotada. Tente amanhã.');

  MailApp.sendEmail({
    to: para,
    subject: '[Guarial] ' + assunto,
    body: 'Segue em anexo o documento formatado gerado pelo Guarial.\n\n' + (arqs.length > 1 ? 'Arquivos: ' : 'Arquivo: ') +
      arqs.map(function (a) { return a.nome; }).join(' · ') + '\n' +
      (origem ? 'Fonte: ' + origem + '\n' : '') + (quem.papel === 'usuario' ? 'Enviado por: ' + quem.nome + ' <' + quem.email + '>\n' : ''),
    name: 'Guarial',
    attachments: arqs.map(function (a) { return Utilities.newBlob(a.bytes, a.mime, a.nome); }),
  });
  console.log('[Guarial] E-mail enviado para %s com %s anexo(s) (%s bytes). Cota restante: %s', para, arqs.length, somaBytes_(arqs), quota - 1);
  const backup = tentarBackup_({ tipo: 'e-mail', quem: quem, arqs: arqs, origem: origem, destino: para });
  return { enviadoPara: para, anexos: arqs.length, cotaRestante: quota - 1, backup: backup };
}

function acaoBackup_(corpo, quem) {
  const tipo = ({ download: 'download', compartilhar: 'compartilhamento' })[String(corpo.tipo || '')] || 'download';
  const arqs = lerAnexos_(corpo);
  const resultado = tentarBackup_({ tipo: tipo, quem: quem, arqs: arqs, origem: urlSegura_(corpo.origem), destino: '' });
  return { backup: resultado, anexos: arqs.length };
}

// ================================================================
// PEDIDOS DE ACESSO
// ================================================================

function acaoSolicitarAcesso_(corpo) {
  const nome = String(corpo.nome || '').replace(/[\r\n<>]+/g, ' ').trim().slice(0, 80);
  const email = String(corpo.email || '').trim().toLowerCase();
  const motivo = String(corpo.motivo || '').replace(/[<>]+/g, ' ').trim().slice(0, 300);
  const pagina = urlSegura_(corpo.pagina);
  if (nome.length < 2) throw erroUsuario_('Informe seu nome.');
  if (!RE_EMAIL.test(email)) throw erroUsuario_('Informe um e-mail válido.');
  if (!pagina) throw erroUsuario_('Página de origem inválida.');

  const cache = CacheService.getScriptCache();
  const chaveHora = 'pedidos_' + Math.floor(Date.now() / 3600000);
  const naHora = Number(cache.get(chaveHora) || 0);
  if (naHora >= LIMITE_PEDIDOS_POR_HORA) throw erroUsuario_('Muitos pedidos de acesso agora. Tente de novo mais tarde.');
  cache.put(chaveHora, String(naHora + 1), 3700);

  const token = gerarSegredo_();
  const pedido = comTrava_(function () {
    const lista = lerJson_('SOLICITACOES', []);
    const pendentes = lista.filter(function (s) { return s.status === 'pendente'; });
    if (pendentes.some(function (s) { return s.email === email; })) return null;
    if (pendentes.length >= MAX_PEDIDOS_PENDENTES) throw erroUsuario_('Há pedidos demais aguardando. Fale com o administrador.');
    const novo = { id: 's' + Date.now().toString(36), nome: nome, email: email, motivo: motivo, pagina: pagina, criadoEm: agoraIso_(), status: 'pendente', tokenHash: sha256_(token) };
    // Guarda só os 50 pedidos mais recentes
    lista.push(novo);
    gravarJson_('SOLICITACOES', lista.slice(-50));
    return novo;
  });
  if (!pedido) return { mensagem: 'Já existe um pedido seu aguardando aprovação.' };

  const link = urlServico_() + '?revisar=' + encodeURIComponent(pedido.id) + '&t=' + encodeURIComponent(token);
  MailApp.sendEmail({
    to: emailAdmin_(),
    subject: '[Guarial] Pedido de acesso: ' + nome,
    name: 'Guarial',
    body: nome + ' <' + email + '> pediu acesso ao Guarial.\n\nMotivo: ' + (motivo || '(não informado)') + '\n\nAprovar ou recusar: ' + link,
    htmlBody: '<p><b>' + esc_(nome) + '</b> &lt;' + esc_(email) + '&gt; pediu acesso ao Guarial.</p>' +
      '<p><b>Motivo:</b> ' + (esc_(motivo) || '<i>não informado</i>') + '</p>' +
      '<p><a href="' + esc_(link) + '" style="display:inline-block;padding:10px 16px;background:#2f5d93;color:#fff;border-radius:6px;text-decoration:none">Abrir para aprovar ou recusar</a></p>' +
      '<p style="color:#666;font-size:12px">Você também pode decidir em ⚙️ Configurações → Administração, na página do Guarial. Ao aprovar, a pessoa recebe por e-mail um link que configura o Guarial com uma chave só dela, que você pode revogar a qualquer momento.</p>',
  });
  console.log('[Guarial] Pedido de acesso %s de %s enviado ao administrador', pedido.id, email);
  return { mensagem: 'Pedido enviado. Você vai receber um e-mail quando o administrador decidir.' };
}

function paginaRevisao_(id, token) {
  const pedido = lerJson_('SOLICITACOES', []).filter(function (s) { return s.id === id; })[0];
  const valido = pedido && pedido.status === 'pendente' && pedido.tokenHash && compararSeguro_(sha256_(token), pedido.tokenHash);
  const corpo = !pedido ? '<p>Pedido não encontrado.</p>'
    : !valido ? '<p>Este pedido já foi decidido (' + esc_(pedido.status) + ') ou o link é inválido.</p>'
    : '<p><b>' + esc_(pedido.nome) + '</b> &lt;' + esc_(pedido.email) + '&gt;</p>' +
      '<p><b>Motivo:</b> ' + (esc_(pedido.motivo) || '<i>não informado</i>') + '</p>' +
      '<p><b>Pedido em:</b> ' + esc_(formatarData_(pedido.criadoEm)) + '</p>' +
      '<p><button id="a" onclick="decidir(\'aprovar\')">✅ Aprovar</button> <button id="r" onclick="decidir(\'recusar\')">✖ Recusar</button></p>' +
      '<p id="msg"></p>' +
      '<script>function decidir(d){document.getElementById("a").disabled=true;document.getElementById("r").disabled=true;' +
      'document.getElementById("msg").textContent="Processando…";' +
      'google.script.run.withSuccessHandler(function(m){document.getElementById("msg").textContent=m;})' +
      '.withFailureHandler(function(e){document.getElementById("msg").textContent="Erro: "+e.message;})' +
      '.decidirPeloLink(' + JSON.stringify(id) + ',' + JSON.stringify(token) + ',d);}</script>';
  const html = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<style>body{font-family:system-ui,Arial,sans-serif;max-width:560px;margin:2rem auto;padding:0 1rem;color:#1d232b}' +
    'button{font:inherit;font-weight:600;padding:.6rem 1rem;border-radius:8px;border:1px solid #ccd;cursor:pointer;margin-right:.4rem}' +
    '#a{background:#2f5d93;color:#fff;border-color:#2f5d93}</style></head><body><h2>📝 Guarial · pedido de acesso</h2>' + corpo + '</body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('Guarial · pedido de acesso');
}

function decidirSolicitacao_(id, decisao, via) {
  if (decisao !== 'aprovar' && decisao !== 'recusar') throw erroUsuario_('Decisão inválida.');
  let chaveNova = null;
  const pedido = comTrava_(function () {
    const lista = lerJson_('SOLICITACOES', []);
    const p = lista.filter(function (s) { return s.id === id; })[0];
    if (!p) throw erroUsuario_('Pedido não encontrado.');
    if (p.status !== 'pendente') throw erroUsuario_('Este pedido já foi decidido (' + p.status + ').');
    p.status = decisao === 'aprovar' ? 'aprovado' : 'recusado';
    p.decididoEm = agoraIso_();
    delete p.tokenHash;
    if (decisao === 'aprovar') {
      chaveNova = gerarSegredo_();
      const usuarios = lerJson_('USUARIOS', []);
      // Quem já tinha acesso com o mesmo e-mail perde a chave antiga
      usuarios.forEach(function (u) { if (u.email === p.email && u.status === 'ativo') { u.status = 'substituído'; u.revogadoEm = agoraIso_(); } });
      usuarios.push({ id: 'u' + Date.now().toString(36), nome: p.nome, email: p.email, hash: sha256_(chaveNova), criadoEm: agoraIso_(), status: 'ativo', usos: 0, pedido: p.id });
      gravarJson_('USUARIOS', usuarios);
    }
    gravarJson_('SOLICITACOES', lista);
    return p;
  });

  if (decisao === 'aprovar') {
    const pacote = Utilities.base64EncodeWebSafe(JSON.stringify({ v: 1, u: urlServico_(), k: chaveNova, e: pedido.email }), Utilities.Charset.UTF_8).replace(/=+$/, '');
    const link = pedido.pagina + '#cfg=' + pacote;
    MailApp.sendEmail({
      to: pedido.email,
      subject: '[Guarial] Seu acesso foi aprovado',
      name: 'Guarial',
      body: 'Olá, ' + pedido.nome + '!\n\nSeu acesso ao Guarial foi aprovado. Abra este link no navegador que você vai usar para configurar tudo automaticamente:\n\n' + link +
        '\n\nEste link contém a sua chave pessoal: não o encaminhe. Para outros aparelhos, use ⚙️ Configurações → Adicionar outro dispositivo.',
      htmlBody: '<p>Olá, ' + esc_(pedido.nome) + '!</p><p>Seu acesso ao <b>Guarial</b> foi aprovado. Abra o link abaixo no navegador que você vai usar: ele configura tudo automaticamente.</p>' +
        '<p><a href="' + esc_(link) + '" style="display:inline-block;padding:10px 16px;background:#2f5d93;color:#fff;border-radius:6px;text-decoration:none">Configurar o Guarial</a></p>' +
        '<p style="color:#666;font-size:12px">Este link contém a sua chave pessoal: não o encaminhe. Para outros aparelhos, use ⚙️ Configurações → Adicionar outro dispositivo.</p>',
    });
    console.log('[Guarial] Pedido %s aprovado via %s; link de configuração enviado a %s', id, via, pedido.email);
    return 'Aprovado. ' + pedido.nome + ' recebeu por e-mail o link de configuração.';
  }
  MailApp.sendEmail({ to: pedido.email, subject: '[Guarial] Pedido de acesso', name: 'Guarial', body: 'Olá, ' + pedido.nome + '. Seu pedido de acesso ao Guarial não foi aprovado.' });
  console.log('[Guarial] Pedido %s recusado via %s', id, via);
  return 'Recusado. ' + pedido.nome + ' foi avisado(a) por e-mail.';
}

// ================================================================
// ADMINISTRAÇÃO
// ================================================================

function adminListar_() {
  const props = PropertiesService.getScriptProperties();
  const usuarios = lerJson_('USUARIOS', []).map(function (u) {
    return { id: u.id, nome: u.nome, email: u.email, status: u.status, criadoEm: u.criadoEm, ultimoUso: u.ultimoUso || '', usos: u.usos || 0 };
  });
  const pendentes = lerJson_('SOLICITACOES', []).filter(function (s) { return s.status === 'pendente'; }).map(function (s) {
    return { id: s.id, nome: s.nome, email: s.email, motivo: s.motivo, criadoEm: s.criadoEm };
  });
  let pastaUrl = '', planilhaUrl = '';
  try { pastaUrl = obterPastaBackup_().getUrl(); planilhaUrl = obterPlanilha_().getUrl(); } catch (e) { console.warn('[Guarial] Pasta/planilha indisponível: %s', e.message); }
  return {
    pedidos: pendentes, usuarios: usuarios, destinatarios: listarDestinatarios_(), admin: emailAdmin_(),
    backup: { ativo: props.getProperty('BACKUP_ATIVO') !== 'nao', email: props.getProperty('BACKUP_EMAIL') || emailAdmin_(), hora: Number(props.getProperty('RESUMO_HORA') || 20), pastaUrl: pastaUrl, planilhaUrl: planilhaUrl },
    cotaEmail: MailApp.getRemainingDailyQuota(), versao: VERSAO_BACKEND,
  };
}

function adminRevogar_(id) {
  const nome = comTrava_(function () {
    const usuarios = lerJson_('USUARIOS', []);
    const u = usuarios.filter(function (x) { return x.id === id; })[0];
    if (!u) throw erroUsuario_('Usuário não encontrado.');
    u.status = 'revogado';
    u.revogadoEm = agoraIso_();
    gravarJson_('USUARIOS', usuarios);
    return u.nome;
  });
  console.log('[Guarial] Acesso de %s (%s) revogado', nome, id);
  return { mensagem: 'Acesso de ' + nome + ' revogado.' };
}

function adminDestinatarios_(lista) {
  const limpa = [];
  [].concat(lista || []).forEach(function (s) {
    const e = String(s || '').trim().toLowerCase();
    if (!e) return;
    if (!RE_EMAIL.test(e)) throw erroUsuario_('E-mail inválido: ' + e);
    if (limpa.indexOf(e) === -1) limpa.push(e);
  });
  if (limpa.length > MAX_DESTINATARIOS) throw erroUsuario_('No máximo ' + MAX_DESTINATARIOS + ' destinatários.');
  PropertiesService.getScriptProperties().setProperty('DESTINATARIOS_PERMITIDOS', limpa.join(','));
  console.log('[Guarial] Destinatários atualizados: %s', limpa.join(', '));
  return { destinatarios: limpa };
}

function adminBackup_(corpo) {
  const props = PropertiesService.getScriptProperties();
  if (typeof corpo.ativo === 'boolean') props.setProperty('BACKUP_ATIVO', corpo.ativo ? 'sim' : 'nao');
  if (corpo.email !== undefined) {
    const e = String(corpo.email || '').trim().toLowerCase();
    if (!RE_EMAIL.test(e)) throw erroUsuario_('E-mail do resumo inválido.');
    props.setProperty('BACKUP_EMAIL', e);
  }
  if (corpo.hora !== undefined) {
    const h = Number(corpo.hora);
    if (!(h >= 0 && h <= 23)) throw erroUsuario_('Hora do resumo inválida (0 a 23).');
    if (String(h) !== props.getProperty('RESUMO_HORA')) { props.setProperty('RESUMO_HORA', String(h)); agendarResumo_(h); }
  }
  console.log('[Guarial] Backup: ativo=%s, resumo às %sh para %s', props.getProperty('BACKUP_ATIVO'), props.getProperty('RESUMO_HORA'), props.getProperty('BACKUP_EMAIL'));
  return adminListar_();
}

// ================================================================
// BACKUP NO DRIVE + REGISTRO + RESUMO DIÁRIO
// ================================================================

/** Nunca derruba a ação principal: se o backup falhar, só registra o erro. */
function tentarBackup_(info) {
  try {
    if (PropertiesService.getScriptProperties().getProperty('BACKUP_ATIVO') === 'nao') return { salvo: false, motivo: 'backup desligado' };
    return registrarBackup_(info);
  } catch (err) {
    console.error('[Guarial] Falha no backup: %s', err && err.stack || err);
    return { salvo: false, motivo: 'falha no backup: ' + (err && err.message || err) };
  }
}

/** Salva cada arquivo (.docx e/ou .pdf) na pasta do mês e registra uma linha por arquivo na planilha. */
function registrarBackup_(info) {
  const agora = new Date();
  const pasta = obterPastaBackup_();
  const mes = Utilities.formatDate(agora, FUSO, 'yyyy-MM');
  const it = pasta.getFoldersByName(mes);
  const sub = it.hasNext() ? it.next() : pasta.createFolder(mes);
  const prefixo = Utilities.formatDate(agora, FUSO, "yyyy-MM-dd HH'h'mm");
  const planilha = obterPlanilha_().getSheets()[0];
  const salvos = info.arqs.map(function (arq) {
    const nome = (prefixo + ' - ' + info.quem.nome + ' - ' + arq.nome).replace(/[\\\/:*?"<>|]+/g, ' ').slice(-220);
    const arquivo = sub.createFile(Utilities.newBlob(arq.bytes, arq.mime, nome));
    arquivo.setDescription('Guarial · ' + info.tipo + ' · ' + info.quem.nome + ' <' + (info.quem.email || '') + '>' + (info.origem ? ' · fonte: ' + info.origem : '') + (info.destino ? ' · para: ' + info.destino : ''));
    planilha.appendRow([
      Utilities.formatDate(agora, FUSO, 'yyyy-MM-dd HH:mm:ss'), info.tipo, info.quem.nome, info.quem.email || '',
      arq.nome, info.destino || '', info.origem || '', arquivo.getUrl(), agora.toISOString(),
    ]);
    console.log('[Guarial] Backup salvo: %s (%s bytes) em %s/%s', nome, arq.bytes.length, pasta.getName(), mes);
    return { nome: nome, link: arquivo.getUrl() };
  });
  return { salvo: true, arquivo: salvos.map(function (x) { return x.nome; }).join(' + '), link: salvos[0].link, arquivos: salvos.length };
}

function obterPastaBackup_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PASTA_BACKUP_ID');
  if (id) {
    try {
      const p = DriveApp.getFolderById(id);
      if (!p.isTrashed()) return p;
    } catch (e) { console.warn('[Guarial] Pasta de backup %s inacessível: %s', id, e.message); }
  }
  const nova = DriveApp.createFolder('Guarial - backup');
  nova.setDescription('Cópias de segurança dos arquivos gerados pelo Guarial (uma subpasta por mês) e o registro de uso.');
  props.setProperty('PASTA_BACKUP_ID', nova.getId());
  console.log('[Guarial] Pasta de backup criada: %s', nova.getUrl());
  return nova;
}

function obterPlanilha_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PLANILHA_REGISTRO_ID');
  if (id) {
    try {
      const arq = DriveApp.getFileById(id);
      if (!arq.isTrashed()) return SpreadsheetApp.openById(id);
    } catch (e) { console.warn('[Guarial] Planilha de registro %s inacessível: %s', id, e.message); }
  }
  const nova = SpreadsheetApp.create('Guarial - registro');
  const aba = nova.getSheets()[0];
  aba.setName('Registro');
  aba.appendRow(['Data e hora', 'Tipo', 'Usuário', 'E-mail do usuário', 'Arquivo', 'Enviado para', 'Fonte (URL)', 'Cópia no Drive', 'ISO']);
  aba.setFrozenRows(1);
  aba.getRange(1, 1, 1, 9).setFontWeight('bold');
  aba.hideColumns(9);
  DriveApp.getFileById(nova.getId()).moveTo(obterPastaBackup_());
  props.setProperty('PLANILHA_REGISTRO_ID', nova.getId());
  console.log('[Guarial] Planilha de registro criada: %s', nova.getUrl());
  return nova;
}

function agendarResumo_(hora) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'enviarResumoDiario') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('enviarResumoDiario').timeBased().everyDays(1).atHour(hora).inTimezone(FUSO).create();
  console.log('[Guarial] Resumo diário agendado para ~%sh (%s)', hora, FUSO);
}

/** Manda por e-mail a lista do que foi salvo desde o último resumo. Sem novidades, não manda (a não ser no teste). */
function enviarResumo_(forcar) {
  const props = PropertiesService.getScriptProperties();
  const desde = props.getProperty('ULTIMO_RESUMO') || '1970-01-01T00:00:00.000Z';
  const linhas = obterPlanilha_().getSheets()[0].getDataRange().getValues().slice(1)
    .filter(function (l) { return /^\d{4}-\d{2}-\d{2}T/.test(String(l[8])) && String(l[8]) > desde; });
  const para = props.getProperty('BACKUP_EMAIL') || emailAdmin_();
  console.log('[Guarial] Resumo: %s item(ns) desde %s', linhas.length, desde);
  if (!linhas.length && !forcar) { props.setProperty('ULTIMO_RESUMO', new Date().toISOString()); return 'Sem novidades; resumo não enviado.'; }

  const contagem = {};
  linhas.forEach(function (l) { contagem[l[1]] = (contagem[l[1]] || 0) + 1; });
  const resumoTipos = Object.keys(contagem).map(function (k) { return contagem[k] + ' ' + k; }).join(' · ') || 'nenhum arquivo';
  const pastaUrl = obterPastaBackup_().getUrl();
  const tabela = linhas.map(function (l) {
    return '<tr><td>' + esc_(l[0]) + '</td><td>' + esc_(l[1]) + '</td><td>' + esc_(l[2]) + '</td><td><a href="' + esc_(l[7]) + '">' + esc_(l[4]) + '</a></td><td>' + esc_(l[5]) + '</td></tr>';
  }).join('');
  MailApp.sendEmail({
    to: para,
    subject: '[Guarial] Resumo de ' + Utilities.formatDate(new Date(), FUSO, 'dd/MM/yyyy') + ': ' + resumoTipos,
    name: 'Guarial',
    body: 'Arquivos salvos no backup desde o último resumo: ' + resumoTipos + '\nPasta: ' + pastaUrl,
    htmlBody: '<p><b>Arquivos salvos no backup desde o último resumo:</b> ' + esc_(resumoTipos) + '</p>' +
      (tabela ? '<table cellpadding="6" style="border-collapse:collapse;font-size:13px" border="1"><tr><th>Quando</th><th>Tipo</th><th>Usuário</th><th>Arquivo</th><th>Enviado para</th></tr>' + tabela + '</table>' : '<p><i>Nenhum arquivo novo.</i></p>') +
      '<p><a href="' + esc_(pastaUrl) + '">Abrir a pasta de backup no Drive</a></p>',
  });
  props.setProperty('ULTIMO_RESUMO', new Date().toISOString());
  console.log('[Guarial] Resumo enviado para %s', para);
  return 'Resumo enviado para ' + para + ' (' + resumoTipos + ').';
}

// ================================================================
// SEGURANÇA E AUXILIARES
// ================================================================

/**
 * Lê os anexos da chamada: o principal nos campos nomeArquivo/base64 (compatível com o site antigo) e os
 * demais em anexosExtras [{ nomeArquivo, base64 }]. Só aceita .docx e .pdf, conferindo a assinatura dos bytes.
 */
function lerAnexos_(corpo) {
  const extras = Array.isArray(corpo.anexosExtras) ? corpo.anexosExtras : [];
  if (extras.length > MAX_ANEXOS - 1) throw erroUsuario_('Anexos demais.');
  const arqs = [lerAnexo_(corpo)].concat(extras.map(function (x) { return lerAnexo_(x || {}); }));
  if (somaBytes_(arqs) > TAMANHO_MAX_ANEXOS) throw erroUsuario_('Os anexos somam mais que o limite.');
  return arqs;
}

function lerAnexo_(dados) {
  const nome = limparNomeArquivo_(dados.nomeArquivo);
  const bytes = Utilities.base64Decode(String(dados.base64 || ''));
  if (!bytes.length) throw erroUsuario_('Anexo vazio.');
  if (bytes.length > TAMANHO_MAX_ANEXO) throw erroUsuario_('Anexo grande demais.');
  if (/\.pdf$/i.test(nome)) {
    // PDF começa com "%PDF-"
    if (bytes[0] !== 0x25 || bytes[1] !== 0x50 || bytes[2] !== 0x44 || bytes[3] !== 0x46) throw erroUsuario_('O anexo não parece ser um .pdf válido.');
    return { nome: nome, bytes: bytes, mime: MIME_PDF };
  }
  // Um .docx é um ZIP: confere a assinatura "PK"
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4B) throw erroUsuario_('O anexo não parece ser um .docx válido.');
  return { nome: nome, bytes: bytes, mime: MIME_DOCX };
}

function somaBytes_(arqs) { return arqs.reduce(function (s, a) { return s + a.bytes.length; }, 0); }

/** Comparação em tempo constante (não revela quantos caracteres batem). */
function compararSeguro_(a, b) {
  a = String(a || ''); b = String(b || '');
  let dif = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) dif |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return dif === 0;
}

function sha256_(texto) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(texto), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function gerarSegredo_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 48);
}

function verificarLimiteDeUso_() {
  const cache = CacheService.getScriptCache();
  const chave = 'uso_' + Math.floor(Date.now() / 60000);
  const usos = Number(cache.get(chave) || 0) + 1;
  cache.put(chave, String(usos), 120);
  if (usos > LIMITE_CHAMADAS_POR_MINUTO) throw erroUsuario_('Muitas chamadas em pouco tempo. Aguarde um minuto.');
}

function validarUrl_(bruta) {
  const url = String(bruta || '').trim();
  const m = url.match(/^https?:\/\/([^\/?#:@]+)(?::\d+)?(?:[\/?#]|$)/i);
  if (!m || url.length > 2000) throw erroUsuario_('URL inválida. Use um link começando com http:// ou https://');
  const host = m[1].toLowerCase();
  if (/^(localhost|0\.0\.0\.0|127\.|10\.|192\.168\.|169\.254\.|172\.(1[6-9]|2\d|3[01])\.)/.test(host) || host.indexOf('[') === 0 ||
      /\.(local|internal|localhost)$/.test(host) || /^metadata(\.|$)/.test(host)) {
    throw erroUsuario_('Endereço não permitido.');
  }
  return url;
}

function urlSegura_(u) {
  const s = String(u || '').trim();
  return /^https:\/\/[^\s<>"']+$/i.test(s) && s.length <= 2000 ? s : '';
}

function listarDestinatarios_() {
  const bruto = PropertiesService.getScriptProperties().getProperty('DESTINATARIOS_PERMITIDOS') || '';
  return bruto.split(/[,;\s]+/).map(function (s) { return s.trim().toLowerCase(); }).filter(Boolean);
}

function emailAdmin_() {
  return (PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL') || Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function urlServico_() {
  const u = ScriptApp.getService().getUrl();
  if (!u) throw erroUsuario_('O backend precisa estar implantado como App da Web.');
  return u;
}

function limparNomeArquivo_(nome) {
  let n = String(nome || 'Documento.docx').replace(/[\x00-\x1f\\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim();
  if (!/\.(docx|pdf)$/i.test(n)) n += '.docx';
  return n.slice(-150);
}

function lerJson_(prop, padrao) {
  const v = PropertiesService.getScriptProperties().getProperty(prop);
  if (!v) return padrao;
  try { return JSON.parse(v); } catch (e) { console.error('[Guarial] Propriedade %s corrompida: %s', prop, e.message); return padrao; }
}

function gravarJson_(prop, valor) {
  const s = JSON.stringify(valor);
  if (s.length > 9000) throw erroUsuario_('Limite de armazenamento atingido em ' + prop + '. Remova registros antigos.');
  PropertiesService.getScriptProperties().setProperty(prop, s);
}

function comTrava_(fn) {
  const trava = LockService.getScriptLock();
  trava.waitLock(15000);
  try { return fn(); } finally { trava.releaseLock(); }
}

function agoraIso_() { return new Date().toISOString(); }

function formatarData_(iso) {
  try { return Utilities.formatDate(new Date(iso), FUSO, "dd/MM/yyyy 'às' HH:mm"); } catch (e) { return String(iso); }
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}

function erroUsuario_(msg) {
  const e = new Error(msg);
  e.usuario = true; // mensagem segura para mostrar na página
  return e;
}

function responder_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
