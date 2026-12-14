/* ============================================================================
 * SOLICITAÇÕES DE ATENDIMENTO – formulário do cidadão (link na mensagem automática do WhatsApp)
 * Defesa Civil de Santa Cruz do Sul
 *
 * Projeto Apps Script PRÓPRIO (separado do M19 e do FGTS). Instalação:
 *   1. script.google.com > Novo projeto "Solicitações Defesa Civil" > cole este arquivo.
 *   2. Execute configurarSolicitacoes() uma vez e autorize. Ele cria no Meu Drive a pasta
 *      SOLICITACOES_DEFESA_CIVIL e a planilha "Solicitações de Atendimento – Defesa Civil".
 *   3. Implantar > Nova implantação > App da Web > Executar como: Eu;
 *      Quem pode acessar: Qualquer pessoa. Copie a URL /exec para solicitacao/index.html.
 * Para trocar o evento que aparece nos registros: altere SO.EVENTO e salve (não precisa reimplantar
 * se usar "Gerenciar implantações > Nova versão").
 * ========================================================================== */
const SO = {
  RAIZ: 'SOLICITACOES_DEFESA_CIVIL',
  PLANILHA: 'Solicitações de Atendimento – Defesa Civil',
  EVENTO: 'Tempestade severa – 13 e 14/12/2026',
  EMAIL_AVISO: 'defesacivil@santacruz.rs.gov.br, defesacivil.santacruzdosul@gmail.com',
  MAX_ARQ: 15,
  SITUACOES: ['Nova', 'Em análise', 'Encaminhada para vistoria', 'Atendida (ver M19)', 'Duplicada', 'Sem necessidade de atendimento', 'Cancelada'],
  CABEC: ['Protocolo', 'Recebido em', 'Evento', 'Situação', 'Prioridade', 'Nome', 'Telefone / WhatsApp', 'CPF', 'Endereço', 'Bairro / localidade',
    'Ponto de referência', 'Localização (mapa)', 'Problemas informados', 'Feridos', 'Desalojados / desabrigados', 'Relato',
    'Fotos', 'Vídeos', 'Pasta dos arquivos', 'Protocolo M19', 'Atendido por', 'Observações da equipe'],
  PROBLEMAS: ['Destelhamento ou telhado danificado', 'Queda de árvore', 'Fios ou poste caídos', 'Água entrou na casa / alagamento',
    'Rachadura, parede ou muro com risco', 'Deslizamento de terra', 'Granizo', 'Outro']
};
const SOCOL = {}; SO.CABEC.forEach(function (c, i) { SOCOL[c] = i + 1; });
/* Registros de danos de EVENTOS PASSADOS (base para o S2ID e para pedir reparos a outros órgãos). */
const RG = {
  ABA: 'Registros – eventos passados',
  EVENTOS: ['Enxurrada – 09/12/2026', 'Vendaval – 06/12/2026', 'Evento climático – 21/09/2026', 'Enchente de abril/maio de 2024', 'Outro evento (informar a data)', 'Problema antigo ou que se repete a cada chuva'],
  SITUACOES: ['Novo', 'Em análise', 'Vistoria necessária', 'Validado – usar no S2ID', 'Encaminhado a outro órgão', 'Resolvido', 'Duplicado', 'Não procede'],
  DANOS: {
    'Imóvel': ['Água entrou no imóvel', 'Destelhamento ou telhado danificado', 'Rachadura, parede ou muro danificado', 'Perda de móveis ou eletrodomésticos', 'Família ficou desalojada ou desabrigada'],
    'Via pública e drenagem': ['Bueiro ou boca de lobo entupido ou quebrado', 'Córrego ou arroio assoreado, com lixo ou erosão nas margens', 'Rua ou estrada danificada (buraco, erosão, cratera)', 'Ponte, pontilhão ou passagem danificada', 'Muro de contenção, barranco ou talude com risco', 'Árvore caída ainda não removida', 'Rede elétrica ou iluminação pública danificada'],
    'Área rural': ['Perda de lavoura', 'Perda de animais', 'Estrada vicinal danificada', 'Galpão, estufa ou benfeitoria danificada']
  },
  CABEC: ['Protocolo', 'Recebido em', 'Evento', 'Data informada do evento', 'Situação', 'Categorias', 'Nome', 'Telefone / WhatsApp', 'CPF', 'Endereço', 'Bairro / localidade',
    'Ponto de referência', 'Localização (mapa)', 'Danos informados', 'Situação do reparo', 'Ainda há risco', 'Famílias afetadas', 'Prejuízo estimado (R$)', 'Relato',
    'Fotos', 'Vídeos', 'Pasta dos arquivos', 'Encaminhado para', 'Documento de encaminhamento', 'Usado no S2ID (registro nº)', 'Protocolo M19', 'Observações da equipe']
};
const RGCOL = {}; RG.CABEC.forEach(function (c, i) { RGCOL[c] = i + 1; });

function configurarSolicitacoes() {
  const p = PropertiesService.getScriptProperties();
  let raiz;
  try { raiz = DriveApp.getFolderById(p.getProperty('SO_RAIZ')); } catch (e) { raiz = null; }
  if (!raiz) { const it = DriveApp.getFoldersByName(SO.RAIZ); raiz = it.hasNext() ? it.next() : DriveApp.createFolder(SO.RAIZ); }
  const sub = function (nome) { const it = raiz.getFoldersByName(nome); return it.hasNext() ? it.next() : raiz.createFolder(nome); };
  const arq = sub('01_Arquivos'), temp = sub('99_Envios_em_andamento');
  let ss;
  try { ss = SpreadsheetApp.openById(p.getProperty('SO_PLANILHA')); } catch (e) { ss = null; }
  if (!ss) { ss = SpreadsheetApp.create(SO.PLANILHA); DriveApp.getFileById(ss.getId()).moveTo(raiz); }
  let sh = ss.getSheetByName('Solicitações');
  if (!sh) { sh = ss.getSheets()[0]; sh.setName('Solicitações'); }
  sh.getRange(1, 1, 1, SO.CABEC.length).setValues([SO.CABEC]).setFontWeight('bold').setBackground('#1f2f6b').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  sh.getRange(2, SOCOL['Situação'], 2000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(SO.SITUACOES, true).build());
  sh.getRange(2, SOCOL['Recebido em'], 2000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  [['Protocolo', 120], ['Nome', 200], ['Endereço', 240], ['Problemas informados', 240], ['Relato', 320], ['Observações da equipe', 240]]
    .forEach(function (c) { sh.setColumnWidth(SOCOL[c[0]], c[1]); });
  const regras = [['Nova', '#fdecea', '#a4161a'], ['Em análise', '#fff4e5', '#8a4b00'], ['Encaminhada para vistoria', '#e0f2f1', '#00695c'],
    ['Atendida (ver M19)', '#e6f4ea', '#14652f'], ['Duplicada', '#f5f5f5', '#555555'], ['Sem necessidade de atendimento', '#f5f5f5', '#555555'], ['Cancelada', '#f5f5f5', '#555555']]
    .map(function (r) { return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(r[0]).setBackground(r[1]).setFontColor(r[2]).setRanges([sh.getRange(2, SOCOL['Situação'], 2000, 1)]).build(); });
  sh.setConditionalFormatRules(regras);
  p.setProperties({ SO_RAIZ: raiz.getId(), SO_ARQ: arq.getId(), SO_TEMP: temp.getId(), SO_PLANILHA: ss.getId() });
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'limparEnviosAbandonadosSO') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('limparEnviosAbandonadosSO').timeBased().everyDays(1).atHour(3).create();
  console.log('Pronto. Planilha: ' + ss.getUrl() + ' | Pasta: ' + raiz.getUrl());
}

function soCfg_() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SO_PLANILHA')) throw Error('Sistema não configurado: execute configurarSolicitacoes().');
  const ss = SpreadsheetApp.openById(p.getProperty('SO_PLANILHA'));
  return { p: p, ss: ss, sh: ss.getSheetByName('Solicitações'), arq: DriveApp.getFolderById(p.getProperty('SO_ARQ')), temp: DriveApp.getFolderById(p.getProperty('SO_TEMP')) };
}
/* Aba e pasta dos registros de eventos passados: criadas na primeira vez que alguém usa. */
function rgCfg_(cfg) {
  let sh = cfg.ss.getSheetByName(RG.ABA);
  if (!sh) {
    sh = cfg.ss.insertSheet(RG.ABA);
    sh.getRange(1, 1, 1, RG.CABEC.length).setValues([RG.CABEC]).setFontWeight('bold').setBackground('#1f2f6b').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1); sh.setFrozenColumns(1);
    sh.getRange(2, RGCOL['Situação'], 3000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(RG.SITUACOES, true).build());
    sh.getRange(2, RGCOL['Recebido em'], 3000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    [['Protocolo', 120], ['Evento', 200], ['Nome', 200], ['Endereço', 240], ['Danos informados', 300], ['Relato', 320], ['Observações da equipe', 240]]
      .forEach(function (c) { sh.setColumnWidth(RGCOL[c[0]], c[1]); });
    const cores = [['Novo', '#fdecea', '#a4161a'], ['Em análise', '#fff4e5', '#8a4b00'], ['Vistoria necessária', '#e0f2f1', '#00695c'], ['Validado – usar no S2ID', '#e6f4ea', '#14652f'],
      ['Encaminhado a outro órgão', '#ede7f6', '#4527a0'], ['Resolvido', '#f5f5f5', '#555555'], ['Duplicado', '#f5f5f5', '#555555'], ['Não procede', '#f5f5f5', '#555555']];
    sh.setConditionalFormatRules(cores.map(function (r) { return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(r[0]).setBackground(r[1]).setFontColor(r[2]).setRanges([sh.getRange(2, RGCOL['Situação'], 3000, 1)]).build(); }));
  }
  let pasta;
  try { pasta = DriveApp.getFolderById(cfg.p.getProperty('RG_ARQ')); } catch (e) { pasta = null; }
  if (!pasta) {
    const raiz = DriveApp.getFolderById(cfg.p.getProperty('SO_RAIZ')), it = raiz.getFoldersByName('02_Registros_eventos_passados');
    pasta = it.hasNext() ? it.next() : raiz.createFolder('02_Registros_eventos_passados');
    cfg.p.setProperty('RG_ARQ', pasta.getId());
  }
  return { sh: sh, pasta: pasta };
}

function doGet() { return soJson_({ ok: true, servico: 'Solicitações – Defesa Civil SCS', evento: SO.EVENTO }); }
function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    const acoes = { textos: soTextos_, enviar: soEnviar_, registrar: rgRegistrar_, upIni: soUpIni_, upParte: soUpParte_, consulta: soConsulta_ };
    if (!acoes[q.acao]) throw Error('Ação desconhecida.');
    return soJson_(Object.assign({ ok: true }, acoes[q.acao](q, q.acao === 'textos' ? null : soCfg_())));
  } catch (err) {
    console.error(err);
    return soJson_({ ok: false, erro: String(err && err.message || err) });
  }
}
function soJson_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function soTextos_() { return { evento: SO.EVENTO, problemas: SO.PROBLEMAS, maxArquivos: SO.MAX_ARQ, eventosPassados: RG.EVENTOS, danosPassados: RG.DANOS }; }

/* 1º passo: grava a solicitação e devolve o protocolo. Os arquivos vêm depois, um a um. */
function soEnviar_(q, cfg) {
  const t = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); };
  const r = {
    nome: t(q.nome, 120), telefone: t(q.telefone, 30), cpf: String(q.cpf || '').replace(/\D/g, '').slice(0, 14),
    endereco: t(q.endereco, 200), numero: t(q.numero, 20), bairro: t(q.bairro, 120), referencia: t(q.referencia, 200),
    problemas: (Array.isArray(q.problemas) ? q.problemas : []).map(function (x) { return t(x, 80); }).filter(function (x) { return SO.PROBLEMAS.indexOf(x) >= 0; }),
    outro: t(q.outro, 150), feridos: q.feridos === 'sim' ? 'Sim' : 'Não', desalojados: q.desalojados === 'sim' ? 'Sim' : 'Não',
    relato: String(q.relato || '').trim().slice(0, 3000), lat: Number(q.lat), lon: Number(q.lon), linkLocal: t(q.linkLocal, 600)
  };
  if (!r.nome || r.nome.length < 3) throw Error('Informe o nome completo.');
  if (r.telefone.replace(/\D/g, '').length < 10) throw Error('Informe o telefone com DDD.');
  if (!r.endereco || !r.bairro) throw Error('Informe o endereço e o bairro.');
  if (!r.problemas.length) throw Error('Marque pelo menos um problema.');
  if (!q.aceite) throw Error('É preciso confirmar a declaração no fim do formulário.');
  const temGps = isFinite(r.lat) && isFinite(r.lon) && Math.abs(r.lat) <= 90 && Math.abs(r.lon) <= 180 && (r.lat || r.lon);
  if (r.linkLocal && !/^https?:\/\//i.test(r.linkLocal)) r.linkLocal = '';
  const mapa = r.linkLocal || (temGps ? 'https://maps.google.com/?q=' + r.lat + ',' + r.lon : '');
  // Evita envio repetido do mesmo telefone em 2 minutos.
  const cache = CacheService.getScriptCache(), kTel = 'SO_TEL_' + r.telefone.replace(/\D/g, '');
  const ant = cache.get(kTel); if (ant) return JSON.parse(ant);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let prot, pasta, segredo;
  try {
    prot = soProximo_(cfg.p);
    pasta = cfg.arq.createFolder(prot + ' – ' + r.endereco + (r.numero ? ', ' + r.numero : '') + ' – ' + r.bairro);
    const prio = (r.feridos === 'Sim' || r.problemas.indexOf('Fios ou poste caídos') >= 0 || r.problemas.indexOf('Rachadura, parede ou muro com risco') >= 0 || r.problemas.indexOf('Deslizamento de terra') >= 0) ? 'ALTA' :
      (r.desalojados === 'Sim' || r.problemas.indexOf('Destelhamento ou telhado danificado') >= 0) ? 'Média' : 'Normal';
    const linha = [prot, new Date(), SO.EVENTO, 'Nova', prio, r.nome, r.telefone, r.cpf ? soCpfFmt_(r.cpf) : '',
      r.endereco + (r.numero ? ', ' + r.numero : ''), r.bairro, r.referencia, mapa,
      r.problemas.map(function (x) { return x === 'Outro' && r.outro ? 'Outro: ' + r.outro : x; }).join('; '), r.feridos, r.desalojados, r.relato,
      0, 0, pasta.getUrl(), '', '', ''];
    cfg.sh.appendRow(linha);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  segredo = Utilities.getUuid();
  cache.put('SO_PROT_' + segredo, JSON.stringify({ prot: prot, pasta: pasta.getId(), n: 0, aba: 'SO' }), 21600);
  const resp = { protocolo: prot, segredo: segredo };
  cache.put(kTel, JSON.stringify(resp), 120);
  soEmailCopia_('Nova solicitação ' + prot + ' – ' + r.bairro + (r.feridos === 'Sim' ? ' – COM FERIDOS' : ''), 'Pedido de atendimento ' + prot, [
    ['Protocolo', prot], ['Evento', SO.EVENTO], ['Nome', r.nome], ['Telefone / WhatsApp', r.telefone], ['CPF', r.cpf ? soCpfFmt_(r.cpf) : ''],
    ['Endereço', r.endereco + (r.numero ? ', ' + r.numero : '')], ['Bairro / localidade', r.bairro], ['Ponto de referência', r.referencia],
    ['Problemas informados', r.problemas.map(function (x) { return x === 'Outro' && r.outro ? 'Outro: ' + r.outro : x; }).join('; ')],
    ['Feridos', r.feridos], ['Desalojados / desabrigados', r.desalojados], ['Relato', r.relato]], mapa, pasta.getUrl(), cfg.ss.getUrl());
  return resp;
}

/* Registro de dano de evento passado. Mesma lógica: grava e devolve o protocolo; os arquivos vêm depois. */
function rgRegistrar_(q, cfg) {
  const t = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); };
  const todos = [].concat.apply([], Object.keys(RG.DANOS).map(function (k) { return RG.DANOS[k]; }));
  const r = {
    evento: t(q.evento, 120), dataEvento: t(q.dataEvento, 40), nome: t(q.nome, 120), telefone: t(q.telefone, 30), cpf: String(q.cpf || '').replace(/\D/g, '').slice(0, 14),
    endereco: t(q.endereco, 200), numero: t(q.numero, 20), bairro: t(q.bairro, 120), referencia: t(q.referencia, 200),
    danos: (Array.isArray(q.danos) ? q.danos : []).map(function (x) { return t(x, 120); }).filter(function (x) { return todos.indexOf(x) >= 0; }),
    outro: t(q.outro, 150), reparo: t(q.reparo, 40), risco: q.risco === 'sim' ? 'Sim' : 'Não', familias: Math.max(0, Math.min(9999, parseInt(q.familias, 10) || 0)),
    prejuizo: t(q.prejuizo, 30), relato: String(q.relato || '').trim().slice(0, 3000), lat: Number(q.lat), lon: Number(q.lon)
  };
  if (RG.EVENTOS.indexOf(r.evento) < 0) throw Error('Escolha o evento.');
  if (!r.dataEvento) throw Error('Informe a data do evento.');
  if (!r.nome || r.nome.length < 3) throw Error('Informe o nome completo.');
  if (r.telefone.replace(/\D/g, '').length < 10) throw Error('Informe o telefone com DDD.');
  if (!r.endereco || !r.bairro) throw Error('Informe o endereço e o bairro.');
  if (!r.danos.length && !r.outro) throw Error('Marque pelo menos um dano.');
  if (!q.aceite) throw Error('É preciso confirmar a declaração no fim do formulário.');
  const temGps = isFinite(r.lat) && isFinite(r.lon) && Math.abs(r.lat) <= 90 && Math.abs(r.lon) <= 180 && (r.lat || r.lon);
  const mapa = temGps ? 'https://maps.google.com/?q=' + r.lat + ',' + r.lon : '';
  const cats = Object.keys(RG.DANOS).filter(function (k) { return RG.DANOS[k].some(function (d) { return r.danos.indexOf(d) >= 0; }); });
  const cache = CacheService.getScriptCache(), kTel = 'RG_TEL_' + r.telefone.replace(/\D/g, '') + '_' + fgHash_(r.endereco + r.evento);
  const ant = cache.get(kTel); if (ant) return JSON.parse(ant);
  const rg = rgCfg_(cfg);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let prot, pasta;
  try {
    const ano = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy'), k = 'RG_SEQ_' + ano, n = Number(cfg.p.getProperty(k) || 0) + 1;
    cfg.p.setProperty(k, String(n)); prot = 'REG-' + ano + '-' + ('0000' + n).slice(-4);
    pasta = rg.pasta.createFolder(prot + ' – ' + r.endereco + (r.numero ? ', ' + r.numero : '') + ' – ' + r.bairro);
    rg.sh.appendRow([prot, new Date(), r.evento, r.dataEvento, 'Novo', cats.join('; ') || 'Outro', r.nome, r.telefone, r.cpf ? soCpfFmt_(r.cpf) : '',
      r.endereco + (r.numero ? ', ' + r.numero : ''), r.bairro, r.referencia, mapa, r.danos.concat(r.outro ? ['Outro: ' + r.outro] : []).join('; '),
      r.reparo, r.risco, r.familias || '', r.prejuizo, r.relato, 0, 0, pasta.getUrl(), '', '', '', '', '']);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  const segredo = Utilities.getUuid();
  cache.put('SO_PROT_' + segredo, JSON.stringify({ prot: prot, pasta: pasta.getId(), n: 0, aba: 'RG' }), 21600);
  const resp = { protocolo: prot, segredo: segredo };
  cache.put(kTel, JSON.stringify(resp), 120);
  soEmailCopia_('Novo registro ' + prot + ' – ' + r.evento + ' – ' + r.bairro, 'Registro de dano de evento passado ' + prot, [
    ['Protocolo', prot], ['Evento', r.evento], ['Data informada do evento', r.dataEvento], ['Nome', r.nome], ['Telefone / WhatsApp', r.telefone],
    ['CPF', r.cpf ? soCpfFmt_(r.cpf) : ''], ['Endereço', r.endereco + (r.numero ? ', ' + r.numero : '')], ['Bairro / localidade', r.bairro],
    ['Ponto de referência', r.referencia], ['Danos informados', r.danos.concat(r.outro ? ['Outro: ' + r.outro] : []).join('; ')],
    ['Situação do reparo', r.reparo], ['Ainda há risco', r.risco], ['Famílias afetadas', r.familias || ''], ['Prejuízo estimado (R$)', r.prejuizo],
    ['Relato', r.relato]], mapa, pasta.getUrl(), cfg.ss.getUrl());
  return resp;
}
/* Cópia de tudo o que o cidadão preencheu, por e-mail para a Defesa Civil. Fotos e vídeos ficam na pasta (chegam logo depois). */
function soEmailCopia_(assunto, titulo, campos, mapa, pastaUrl, planilhaUrl) {
  try {
    const linhas = campos.filter(function (c) { return c[1] !== '' && c[1] != null; }).map(function (c) {
      return '<tr><td style="padding:6px 10px;border:1px solid #ccd;background:#eef2fb;font-weight:bold;vertical-align:top;white-space:nowrap">' + soEsc_(c[0]) +
        '</td><td style="padding:6px 10px;border:1px solid #ccd;white-space:pre-wrap">' + soEsc_(c[1]) + '</td></tr>';
    }).join('');
    const quando = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
    MailApp.sendEmail({
      to: SO.EMAIL_AVISO, subject: assunto, name: 'Defesa Civil de Santa Cruz do Sul – Formulário do cidadão',
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#17283b"><h2 style="color:#1f2f6b;margin:0 0 4px">' + soEsc_(titulo) + '</h2>' +
        '<p style="margin:0 0 12px">Recebido em ' + quando + ' pelo formulário https://defesacivil-scs.github.io/atendimento/</p>' +
        '<table style="border-collapse:collapse">' + linhas + '</table>' +
        '<p>' + (mapa ? '<a href="' + soEsc_(mapa) + '">Localização no mapa</a> · ' : '') + '<a href="' + pastaUrl + '">Pasta com as fotos e vídeos</a> · <a href="' + planilhaUrl + '">Planilha de controle</a></p>' +
        '<p style="color:#4a5b70;font-size:12px">As fotos e os vídeos são enviados logo após o formulário e ficam na pasta acima.</p></div>'
    });
  } catch (e) { console.warn('E-mail não enviado: ' + e); }
}
function fgHash_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s))).slice(0, 10); }

/* 2º passo: arquivos em partes de 4 MB, direto para a pasta do protocolo. */
const SO_TIPOS = /^(image\/(jpeg|png|heic|heif|webp)|video\/(mp4|quicktime|3gpp|webm|x-matroska|x-msvideo))$/;
function soUpIni_(q, cfg) {
  const cache = CacheService.getScriptCache(), kP = 'SO_PROT_' + String(q.segredo || '');
  const pr = JSON.parse(cache.get(kP) || 'null'); if (!pr) throw Error('Prazo para anexar expirou. Envie os arquivos pelo WhatsApp informando o protocolo.');
  if (pr.n >= SO.MAX_ARQ) throw Error('Limite de ' + SO.MAX_ARQ + ' arquivos atingido.');
  const tipo = String(q.tipo || '').toLowerCase(), tam = Number(q.tamanho) || 0, video = /^video\//.test(tipo);
  if (!SO_TIPOS.test(tipo)) throw Error('Formato não aceito: envie fotos ou vídeos.');
  const max = video ? 200 * 1048576 : 25 * 1048576;
  if (!tam || tam > max) throw Error('Arquivo muito grande (máximo ' + (max / 1048576) + ' MB).');
  pr.n++; cache.put(kP, JSON.stringify(pr), 21600);
  const ext = (String(q.nome || '').match(/\.[A-Za-z0-9]{2,5}$/) || [video ? '.mp4' : '.jpg'])[0].toLowerCase();
  const nome = pr.prot + '_' + ('0' + pr.n).slice(-2) + (video ? '_video' : '_foto') + ext;
  const resp = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': tipo, 'X-Upload-Content-Length': String(tam) },
    payload: JSON.stringify({ name: nome, parents: [pr.pasta] })
  });
  const sess = resp.getHeaders()['Location'] || resp.getHeaders()['location'];
  if (resp.getResponseCode() !== 200 || !sess) throw Error('O Drive recusou o envio. Tente novamente.');
  const token = Utilities.getUuid();
  cache.put('SO_UP_' + token, JSON.stringify({ s: sess, t: tam, tipo: tipo, prot: pr.prot, aba: pr.aba || 'SO' }), 21600);
  return { token: token };
}
function soUpParte_(q, cfg) {
  const cache = CacheService.getScriptCache(), k = 'SO_UP_' + String(q.token || '');
  const u = JSON.parse(cache.get(k) || 'null'); if (!u) throw Error('Envio expirado. Selecione o arquivo novamente.');
  const bytes = Utilities.base64Decode(String(q.b64 || '')), ini = Number(q.inicio) || 0, fim = ini + bytes.length - 1;
  if (!bytes.length || fim >= u.t) throw Error('Parte inválida do arquivo.');
  const resp = UrlFetchApp.fetch(u.s, { method: 'put', payload: bytes, contentType: u.tipo, muteHttpExceptions: true,
    headers: { 'Content-Range': 'bytes ' + ini + '-' + fim + '/' + u.t } });
  const c = resp.getResponseCode();
  if (c === 308) return { recebido: fim + 1 };
  if (c === 200 || c === 201) {
    cache.remove(k);
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const rg = u.aba === 'RG', sh = rg ? rgCfg_(cfg).sh : cfg.sh, COL = rg ? RGCOL : SOCOL;
      const row = soLinha_(sh, u.prot);
      if (row) { const col = /^video/.test(u.tipo) ? COL['Vídeos'] : COL['Fotos'], cel = sh.getRange(row, col); cel.setValue((Number(cel.getValue()) || 0) + 1); }
    } finally { lock.releaseLock(); }
    return { recebido: u.t, pronto: true };
  }
  throw Error('Falha ao gravar parte do arquivo (' + c + '). Tente novamente.');
}

/* Consulta pelo cidadão: protocolo + telefone. */
function soConsulta_(q, cfg) {
  const prot = (String(q.protocolo || '').toUpperCase().match(/SOL-\d{4}-\d{4}/) || [''])[0];
  const tel = String(q.telefone || '').replace(/\D/g, '');
  const row = soLinha_(cfg.sh, prot);
  if (!row || tel.length < 8) throw Error('Solicitação não encontrada. Confira o protocolo e o telefone.');
  const v = cfg.sh.getRange(row, 1, 1, SO.CABEC.length).getValues()[0];
  if (String(v[SOCOL['Telefone / WhatsApp'] - 1]).replace(/\D/g, '').slice(-8) !== tel.slice(-8)) throw Error('Solicitação não encontrada. Confira o protocolo e o telefone.');
  return { protocolo: prot, situacao: v[SOCOL['Situação'] - 1], recebidoEm: Utilities.formatDate(v[1], 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') };
}

function limparEnviosAbandonadosSO() {
  const it = soCfg_().temp.getFiles(), lim = Date.now() - 2 * 864e5;
  while (it.hasNext()) { const f = it.next(); if (f.getDateCreated().getTime() < lim) f.setTrashed(true); }
}
function soProximo_(p) {
  const ano = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy'), k = 'SO_SEQ_' + ano;
  const n = Number(p.getProperty(k) || 0) + 1; p.setProperty(k, String(n));
  return 'SOL-' + ano + '-' + ('0000' + n).slice(-4);
}
function soLinha_(sh, prot) {
  if (!prot || sh.getLastRow() < 2) return 0;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]).toUpperCase() === prot) return i + 2;
  return 0;
}
function soCpfFmt_(c) { return c.length === 11 ? c.replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4') : c; }
function soEsc_(v) { return String(v == null ? '' : v).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
