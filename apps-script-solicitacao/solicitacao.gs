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
/* Moradores (base para informações ao Estado e laudos sociais). Colunas novas sempre no FIM das abas. */
const MO = {
  FAIXAS: ['0 a 6 anos', '7 a 11 anos', '12 a 17 anos', '18 a 59 anos', '60 a 79 anos', '80 anos ou mais']
};
MO.CABEC = ['Pessoas na casa'].concat(MO.FAIXAS, ['Pessoas fora de casa', 'Onde estão', 'Moradores informados em']);
MO.ONDE = ['Casa de parentes ou amigos', 'Abrigo', 'Outro lugar', 'Já voltaram para casa'];
/* Cria as colunas que faltam no fim da aba. Se já houver outra coisa escrita ali, para sem apagar nada. */
function moColunas_(sh, cabec) {
  if (sh.getMaxColumns() < cabec.length) sh.insertColumnsAfter(sh.getMaxColumns(), cabec.length - sh.getMaxColumns());
  const ini = cabec.length - MO.CABEC.length + 1, r = sh.getRange(1, ini, 1, MO.CABEC.length), at = r.getValues()[0];
  at.forEach(function (x, i) { if (x !== '' && x !== MO.CABEC[i]) throw Error('A coluna "' + x + '" da aba "' + sh.getName() + '" ocupa o lugar de "' + MO.CABEC[i] + '". Mova antes de continuar.'); });
  if (at.join('') === MO.CABEC.join('')) return;
  r.setNumberFormat('@').setValues([MO.CABEC]).setFontWeight('bold').setBackground('#1f2f6b').setFontColor('#ffffff').setWrap(true);
}
/* Execute uma vez antes de publicar a nova versão. */
function configurarMoradores() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SO_PLANILHA'));
  moColunas_(ss.getSheetByName('Solicitações'), SO.CABEC);
  const rg = ss.getSheetByName(RG.ABA); if (rg) moColunas_(rg, RG.CABEC);
  console.log('Colunas de moradores prontas.');
}
/* Lê e confere o que veio da página. Página antiga (sem estes campos) continua funcionando. */
function moLer_(q) {
  const vazio = { total: '', linha: MO.CABEC.map(function () { return ''; }), texto: '' };
  if (q.moradores === undefined || q.moradores === null || q.moradores === '') return vazio;
  const num = function (x) { const n = Number(x); if (!(n >= 0 && n <= 99 && n % 1 === 0)) throw Error('Confira a quantidade de pessoas na casa.'); return n; };
  const total = num(q.moradores), id = MO.FAIXAS.map(function (f, i) { return num((Array.isArray(q.idades) ? q.idades : [])[i] || 0); });
  if (id.reduce(function (a, b) { return a + b; }, 0) !== total) throw Error('A soma das idades precisa dar o total de pessoas na casa.');
  return { total: total, linha: [total].concat(id, ['', '', moAgora_()]),
    texto: MO.FAIXAS.map(function (f, i) { return id[i] ? f + ': ' + id[i] : ''; }).filter(Boolean).join('; ') };
}
function moAgora_() { return Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'); }
/* Código do link de cada família: sem ele ninguém altera o pedido de outra casa. */
function moCodigo_(prot, p) {
  let s = p.getProperty('MO_SEGREDO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('MO_SEGREDO', s); }
  return Utilities.computeHmacSha256Signature(prot, s).slice(0, 8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
/* Resposta da página curta /moradores/. Vale a última. Não devolve nenhum dado do pedido. */
function moFamilia_(q, cfg) {
  const prot = ligProt_(q.protocolo);
  if (String(q.codigo || '') !== moCodigo_(prot, cfg.p)) throw Error('Link inválido.');
  const m = moLer_(q); if (!m.total) throw Error('Informe quantas pessoas moram na casa.');
  const fora = Number(q.fora) || 0;
  if (fora < 0 || fora > m.total || fora % 1) throw Error('Confira quantas pessoas saíram de casa.');
  if (fora && MO.ONDE.indexOf(q.onde) < 0) throw Error('Informe onde estão as pessoas que saíram.');
  const a = ligAbas_(cfg).filter(function (x) { return x.tipo === prot.slice(0, 3); })[0];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const row = a ? soLinha_(a.sh, prot) : 0; if (!row) throw Error('Pedido não encontrado.');
    const l = m.linha.slice(); l[7] = fora; l[8] = fora ? q.onde : '';
    a.sh.getRange(row, a.COL['Pessoas na casa'], 1, l.length).setValues([l]);
    if (fora && a.COL['Desalojados / desabrigados']) a.sh.getRange(row, a.COL['Desalojados / desabrigados']).setValue('Sim');
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { recebido: true };
}
function moEmail_(m) { return [['Pessoas na casa', m.total], ['Idades', m.texto]]; }
/* Resumo para o painel e para a busca do M19. */
function moResumo_(g) {
  return { moradores: String(g('Pessoas na casa')), fora: String(g('Pessoas fora de casa')), onde: String(g('Onde estão')), idades: MO.FAIXAS.map(function (f) { return Number(g(f)) ? f + ': ' + g(f) : ''; }).filter(Boolean).join('; ') };
}
const SO = {
  RAIZ: 'SOLICITACOES_DEFESA_CIVIL',
  PLANILHA: 'Solicitações de Atendimento – Defesa Civil',
  EVENTO: 'Sem evento em andamento',
  EMAIL_AVISO: 'defesacivil@santacruz.rs.gov.br, defesacivil.santacruzdosul@gmail.com',
  MAX_ARQ: 15,
  SITUACOES: ['Nova', 'Em análise', 'Encaminhada para vistoria', 'Em atendimento (ver M19)', 'Atendida (ver M19)', 'Duplicada', 'Sem necessidade de atendimento', 'Não encontrada (arquivada)', 'Cancelada'],
  CABEC: ['Protocolo', 'Recebido em', 'Evento', 'Situação', 'Prioridade', 'Nome', 'Telefone / WhatsApp', 'CPF', 'Endereço', 'Bairro / localidade',
    'Ponto de referência', 'Localização (mapa)', 'Problemas informados', 'Feridos', 'Desalojados / desabrigados', 'Relato',
    'Fotos', 'Vídeos', 'Pasta dos arquivos', 'Protocolo M19', 'Atendido por', 'Observações da equipe'].concat(MO.CABEC),
  PROBLEMAS: ['Destelhamento ou telhado danificado', 'Queda de árvore', 'Fios ou poste caídos', 'Água entrou na casa / alagamento',
    'Rachadura, parede ou muro com risco', 'Deslizamento de terra', 'Granizo', 'Outro']
};
const SOCOL = {}; SO.CABEC.forEach(function (c, i) { SOCOL[c] = i + 1; });
/* Registros de danos de EVENTOS PASSADOS (base para o S2ID e para pedir reparos a outros órgãos). */
const RG = {
  ABA: 'Registros – eventos passados',
  EVENTOS: ['Tempestade severa – 13 e 14/12/2026', 'Enxurrada – 09/12/2026', 'Vendaval – 06/12/2026', 'Evento climático – 21/09/2026', 'Enchente de abril/maio de 2024', 'Outro evento (informar a data)', 'Problema antigo ou que se repete a cada chuva'],
  SITUACOES: ['Novo', 'Em análise', 'Vistoria necessária', 'Validado – usar no S2ID', 'Encaminhado a outro órgão', 'Resolvido', 'Duplicado', 'Não procede'],
  DANOS: {
    'Imóvel': ['Água entrou no imóvel', 'Destelhamento ou telhado danificado', 'Rachadura, parede ou muro danificado', 'Perda de móveis ou eletrodomésticos', 'Família ficou desalojada ou desabrigada'],
    'Via pública e drenagem': ['Bueiro ou boca de lobo entupido ou quebrado', 'Córrego ou arroio assoreado, com lixo ou erosão nas margens', 'Rua ou estrada danificada (buraco, erosão, cratera)', 'Ponte, pontilhão ou passagem danificada', 'Muro de contenção, barranco ou talude com risco', 'Árvore caída ainda não removida', 'Rede elétrica ou iluminação pública danificada'],
    'Área rural': ['Perda de lavoura', 'Perda de animais', 'Estrada vicinal danificada', 'Galpão, estufa ou benfeitoria danificada']
  },
  CABEC: ['Protocolo', 'Recebido em', 'Evento', 'Data informada do evento', 'Situação', 'Categorias', 'Nome', 'Telefone / WhatsApp', 'CPF', 'Endereço', 'Bairro / localidade',
    'Ponto de referência', 'Localização (mapa)', 'Danos informados', 'Situação do reparo', 'Ainda há risco', 'Famílias afetadas', 'Prejuízo estimado (R$)', 'Relato',
    'Fotos', 'Vídeos', 'Pasta dos arquivos', 'Encaminhado para', 'Documento de encaminhamento', 'Usado no S2ID (registro nº)', 'Protocolo M19', 'Observações da equipe'].concat(MO.CABEC)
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
  if (sh.getMaxColumns() < SO.CABEC.length) sh.insertColumnsAfter(sh.getMaxColumns(), SO.CABEC.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, SO.CABEC.length).setValues([SO.CABEC]).setFontWeight('bold').setBackground('#1f2f6b').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  sh.getRange(2, SOCOL['Situação'], 2000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(SO.SITUACOES, true).build());
  sh.getRange(2, SOCOL['Recebido em'], 2000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  [['Protocolo', 120], ['Nome', 200], ['Endereço', 240], ['Problemas informados', 240], ['Relato', 320], ['Observações da equipe', 240]]
    .forEach(function (c) { sh.setColumnWidth(SOCOL[c[0]], c[1]); });
  const regras = [['Nova', '#fdecea', '#a4161a'], ['Em análise', '#fff4e5', '#8a4b00'], ['Encaminhada para vistoria', '#e0f2f1', '#00695c'],
    ['Em atendimento (ver M19)', '#e8f0fe', '#1a3d8f'], ['Atendida (ver M19)', '#e6f4ea', '#14652f'], ['Duplicada', '#f5f5f5', '#555555'], ['Sem necessidade de atendimento', '#f5f5f5', '#555555'], ['Cancelada', '#f5f5f5', '#555555']]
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
    if (sh.getMaxColumns() < RG.CABEC.length) sh.insertColumnsAfter(sh.getMaxColumns(), RG.CABEC.length - sh.getMaxColumns());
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
    const acoes = { textos: soTextos_, enviar: soEnviar_, registrar: rgRegistrar_, upIni: soUpIni_, upParte: soUpParte_, consulta: soConsulta_, familia: moFamilia_, ligBuscar: ligBuscar_, ligVincular: ligVincular_, ligPainel: ligPainel_, ligFotos: ligFotos_, ligEditar: ligEditar_, ligIncluir: ligIncluir_ };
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
  const mo = moLer_(q);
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
      0, 0, pasta.getUrl(), '', '', ''].concat(mo.linha);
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
    ['Feridos', r.feridos], ['Desalojados / desabrigados', r.desalojados], ['Relato', r.relato]].concat(moEmail_(mo)), mapa, pasta.getUrl(), cfg.ss.getUrl());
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
  const mo = moLer_(q);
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
      r.reparo, r.risco, r.familias || '', r.prejuizo, r.relato, 0, 0, pasta.getUrl(), '', '', '', '', ''].concat(mo.linha));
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
    ['Relato', r.relato]].concat(moEmail_(mo)), mapa, pasta.getUrl(), cfg.ss.getUrl());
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

/* ============================================================================
 * LIGAÇÃO COM O M19 (equipes na rua)
 * O servidor do M19 consulta o pedido (SOL ou REG) e devolve o que a equipe fez.
 * Sem senha guardada: a cada chamada o M19 cria um código de uso único, e este servidor pergunta
 * ao próprio M19 (endereço fixo abaixo) se o código é dele. Só então responde.
 * ========================================================================== */
const LIG_M19 = 'https://script.google.com/macros/s/AKfycbyUd9BlMSmUNPRoKvhOuEdh3syJH3di1RUwz_2jOgl0FGdfEzvmQlt0KKI5pdUT7eMhJg/exec';
function ligAutoriza_(q) {
  let ok = false;
  if (/^[0-9a-f-]{72}$/.test(String(q.ligCodigo || ''))) {
    try {
      const r = UrlFetchApp.fetch(LIG_M19, { method: 'post', contentType: 'text/plain;charset=utf-8', muteHttpExceptions: true,
        payload: JSON.stringify({ acao: 'ligConfirma', codigo: q.ligCodigo }) });
      ok = JSON.parse(r.getContentText()).confirmado === true;
    } catch (e) { console.error('Confirmação M19', e); }
  }
  if (!ok) throw Error('Ligação não autorizada.');
}
/* Acrescenta "Em atendimento (ver M19)" na lista de situações da planilha, uma única vez. */
function ligLista_(cfg) {
  if (cfg.p.getProperty('LIG_LISTA') === '2') return;
  const col = cfg.sh.getRange(2, SOCOL['Situação'], 2000, 1);
  col.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(SO.SITUACOES, true).build());
  const regras = cfg.sh.getConditionalFormatRules();
  regras.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Em atendimento (ver M19)').setBackground('#e8f0fe').setFontColor('#1a3d8f').setRanges([col]).build());
  regras.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Não encontrada (arquivada)').setBackground('#f5f5f5').setFontColor('#555555').setRanges([col]).build());
  cfg.sh.setConditionalFormatRules(regras);
  cfg.p.setProperty('LIG_LISTA', '2');
}
function ligProt_(p) {
  const m = String(p || '').toUpperCase().replace(/\s+/g, '').match(/^(SOL|REG)-(\d{4})-(\d{1,4})$/);
  if (!m) throw Error('Protocolo inválido. Use o formato SOL-2026-0001 ou REG-2026-0001.');
  return m[1] + '-' + m[2] + '-' + ('0000' + m[3]).slice(-4);
}
/* Abas sem criar nada: a de registros só existe depois do primeiro envio. */
function ligAbas_(cfg) {
  return [{ tipo: 'SOL', sh: cfg.sh, COL: SOCOL, CABEC: SO.CABEC }, { tipo: 'REG', sh: cfg.ss.getSheetByName(RG.ABA), COL: RGCOL, CABEC: RG.CABEC }].filter(function (a) { return a.sh; });
}
function ligBuscar_(q, cfg) {
  ligAutoriza_(q);
  const prot = ligProt_(q.protocolo), a = ligAbas_(cfg).filter(function (x) { return x.tipo === prot.slice(0, 3); })[0];
  const row = a ? soLinha_(a.sh, prot) : 0;
  if (!row) throw Error('Pedido ' + prot + ' não encontrado na planilha do cidadão.');
  const v = a.sh.getRange(row, 1, 1, a.CABEC.length).getValues()[0];
  const g = function (c) { return a.COL[c] ? v[a.COL[c] - 1] : ''; };
  const rec = g('Recebido em');
  return { dados: { protocolo: prot, situacao: g('Situação'), evento: g('Evento'), nome: g('Nome'), telefone: String(g('Telefone / WhatsApp')), cpf: String(g('CPF')),
    endereco: g('Endereço'), bairro: g('Bairro / localidade'), referencia: g('Ponto de referência'), mapa: g('Localização (mapa)'),
    problemas: g('Problemas informados') || g('Danos informados'), feridos: g('Feridos'), desalojados: g('Desalojados / desabrigados'), relato: g('Relato'),
    prioridade: g('Prioridade'), fotos: Number(g('Fotos')) || 0, videos: Number(g('Vídeos')) || 0, protocoloM19: String(g('Protocolo M19') || '').trim(),
    recebidoEm: rec instanceof Date ? Utilities.formatDate(rec, 'America/Sao_Paulo', "yyyy-MM-dd'T'HH:mm") : '' } };
}
/* Grava na planilha do cidadão o que a equipe registrou no M19.
 * Com protocolo SOL/REG: usa a linha dele. Sem: atualiza as linhas que já têm aquele protocolo M19 (complementos). */
function ligVincular_(q, cfg) {
  ligAutoriza_(q);
  const t = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').slice(0, n); };
  const m19 = String(q.protocoloM19 || '').toUpperCase();
  if (!/^M19-\d{4}-\d{4}$/.test(m19)) throw Error('Protocolo M19 inválido.');
  const prot = q.protocolo ? ligProt_(q.protocolo) : '';
  const cache = CacheService.getScriptCache(), kEnv = 'LIG_' + t(q.envio, 60);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (q.envio && cache.get(kEnv)) return { vinculados: JSON.parse(cache.get(kEnv)) };
    ligLista_(cfg);
    const feitos = [];
    ligAbas_(cfg).forEach(function (a) {
      let rows = [];
      if (prot) { if (prot.slice(0, 3) === a.tipo) { const l = soLinha_(a.sh, prot); if (l) rows = [l]; } }
      else if (a.sh.getLastRow() > 1) {
        a.sh.getRange(2, a.COL['Protocolo M19'], a.sh.getLastRow() - 1, 1).getValues().forEach(function (x, i) {
          if (String(x[0]).toUpperCase().split(/[;,\s]+/).indexOf(m19) >= 0) rows.push(i + 2); });
      }
      rows.forEach(function (row) {
        const cel = function (c) { return a.sh.getRange(row, a.COL[c]); };
        const lista = String(cel('Protocolo M19').getValue() || '').split(/[;,\s]+/).filter(Boolean);
        if (lista.map(function (x) { return x.toUpperCase(); }).indexOf(m19) < 0) { lista.push(m19); cel('Protocolo M19').setValue(lista.join('; ')); }
        const sit = String(cel('Situação').getValue()), falta = t(q.pendencias, 500);
        if (a.tipo === 'SOL') {
          if (['Duplicada', 'Cancelada'].indexOf(sit) < 0) cel('Situação').setValue(q.concluido && !falta ? 'Atendida (ver M19)' : 'Em atendimento (ver M19)');
          const quem = t(q.responsavel, 120), ja = String(cel('Atendido por').getValue() || '');
          if (quem && ja.toLowerCase().split('; ').indexOf(quem.toLowerCase()) < 0) cel('Atendido por').setValue(ja ? ja + '; ' + quem : quem);
        } else if (sit === 'Novo' || sit === 'Vistoria necessária') cel('Situação').setValue('Em análise');
        const nota = [Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') + ' – ' + m19 + (q.responsavel ? ' (' + t(q.responsavel, 120) + ')' : ''),
          q.material ? 'Material: ' + t(q.material, 600) + (q.entrega ? ' – ' + t(q.entrega, 60) : '') : '', falta ? 'Falta: ' + falta : ''].filter(Boolean).join('. ');
        const obs = String(cel('Observações da equipe').getValue() || '');
        cel('Observações da equipe').setValue(obs ? obs + '\n' + nota : nota);
        feitos.push(String(cel('Protocolo').getValue()));
      });
    });
    SpreadsheetApp.flush();
    if (prot && !feitos.length) throw Error('Pedido ' + prot + ' não encontrado.');
    if (q.envio) cache.put(kEnv, JSON.stringify(feitos), 21600);
    return { vinculados: feitos };
  } finally { lock.releaseLock(); }
}

/* ---------- Painel de acompanhamento (consultado pelo servidor do M19). Sem CPF. ---------- */
function ligPainel_(q, cfg) {
  ligAutoriza_(q);
  const itens = [];
  ligAbas_(cfg).forEach(function (a) {
    if (a.sh.getLastRow() < 2) return;
    a.sh.getRange(2, 1, a.sh.getLastRow() - 1, a.CABEC.length).getValues().forEach(function (v) {
      if (!v[0]) return;
      const g = function (c) { const x = a.COL[c] ? v[a.COL[c] - 1] : ''; return x == null ? '' : x; };
      const rec = g('Recebido em');
      itens.push(Object.assign(moResumo_(g), { codFamilia: moCodigo_(String(v[0]), cfg.p), tipo: a.tipo, protocolo: String(v[0]), em: rec instanceof Date ? rec.getTime() : 0, evento: String(g('Evento')), situacao: String(g('Situação')), prioridade: String(g('Prioridade')),
        nome: String(g('Nome')), telefone: String(g('Telefone / WhatsApp')), endereco: String(g('Endereço')), bairro: String(g('Bairro / localidade')), referencia: String(g('Ponto de referência')),
        mapa: String(g('Localização (mapa)')), problemas: String(g('Problemas informados') || g('Danos informados')), feridos: String(g('Feridos')), desalojados: String(g('Desalojados / desabrigados')),
        relato: String(g('Relato')), fotos: Number(g('Fotos')) || 0, videos: Number(g('Vídeos')) || 0, m19: String(g('Protocolo M19')), atendido: String(g('Atendido por')), obs: String(g('Observações da equipe')) }));
    });
  });
  return { itens: itens };
}
function ligFotos_(q, cfg) {
  ligAutoriza_(q);
  const prot = ligProt_(q.protocolo), a = ligAbas_(cfg).filter(function (x) { return x.tipo === prot.slice(0, 3); })[0];
  const row = a ? soLinha_(a.sh, prot) : 0;
  if (!row) throw Error('Pedido ' + prot + ' não encontrado.');
  const id = (String(a.sh.getRange(row, a.COL['Pasta dos arquivos']).getValue()).match(/[-\w]{25,}/) || [''])[0];
  if (!id) return { fotos: [] };
  const it = DriveApp.getFolderById(id).getFiles(), ped = [], token = ScriptApp.getOAuthToken();
  while (it.hasNext() && ped.length < 10) {
    const f = it.next(); if (!/^image\//.test(f.getMimeType())) continue;
    ped.push({ url: 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(f.getId()) + '&sz=w900', headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  }
  const fotos = (ped.length ? UrlFetchApp.fetchAll(ped) : []).filter(function (x) { return x.getResponseCode() === 200 && /^image\//.test(x.getHeaders()['Content-Type'] || ''); })
    .map(function (x) { return 'data:' + x.getHeaders()['Content-Type'] + ';base64,' + Utilities.base64Encode(x.getContent()); });
  return { fotos: fotos };
}

/* ---------- Edição pelo painel: corrige o cadastro e acrescenta complemento. ----------
 * Nada se perde: o valor antigo de cada campo alterado fica escrito em "Observações da equipe".
 * Se outra pessoa mudou o mesmo campo depois que a tela foi aberta, recusa e pede para atualizar. */
const LIG_EDITA = { nome: ['Nome', 120], telefone: ['Telefone / WhatsApp', 30], endereco: ['Endereço', 220], bairro: ['Bairro / localidade', 120], referencia: ['Ponto de referência', 200],
  problemas: ['Problemas informados', 400], feridos: ['Feridos', 5], desalojados: ['Desalojados / desabrigados', 5], prioridade: ['Prioridade', 10], situacao: ['Situação', 60] };
/* O painel chama este servidor direto com a chave do link. Quem confere a chave é o M19 (endereço fixo):
 * ele só devolve o pedido se a chave estiver ativa. A chave não fica guardada aqui. */
function ligChavePainel_(q, prot) {
  let ok = false;
  if (/^[0-9a-f]{48}$/.test(String(q.chave || ''))) {
    try {
      const r = UrlFetchApp.fetch(LIG_M19, { method: 'post', contentType: 'text/plain;charset=utf-8', muteHttpExceptions: true,
        payload: JSON.stringify({ acao: 'buscarSolicitacao', chave: q.chave, protocolo: prot }) });
      const j = JSON.parse(r.getContentText()); ok = j.ok === true && !!j.dados && j.dados.protocolo === prot;
    } catch (e) { console.error('Chave do painel', e); }
  }
  if (!ok) throw Error('Não foi possível conferir a chave do painel. Tente salvar de novo.');
}
function ligEditar_(q, cfg) {
  ligChavePainel_(q, ligProt_(q.protocolo));
  const t = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').slice(0, n); };
  const prot = ligProt_(q.protocolo), a = ligAbas_(cfg).filter(function (x) { return x.tipo === prot.slice(0, 3); })[0];
  const quem = t(q.quem, 80), compl = t(q.complemento, 2000), falta = t(q.falta, 500), novo = q.novo || {}, antes = q.antes || {};
  if (quem.length < 3) throw Error('Informe quem está fazendo a alteração.');
  const cache = CacheService.getScriptCache(), kEnv = 'LIGED_' + t(q.envio, 60);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (q.envio && cache.get(kEnv)) return { alterados: JSON.parse(cache.get(kEnv)) };
    const row = a ? soLinha_(a.sh, prot) : 0;
    if (!row) throw Error('Pedido ' + prot + ' não encontrado.');
    const linha = a.sh.getRange(row, 1, 1, a.CABEC.length).getValues()[0], mud = [];
    Object.keys(LIG_EDITA).forEach(function (k) {
      if (!Object.prototype.hasOwnProperty.call(novo, k)) return;
      let col = LIG_EDITA[k][0]; if (k === 'problemas' && a.tipo === 'REG') col = 'Danos informados';
      if (!a.COL[col]) return;
      const v = t(novo[k], LIG_EDITA[k][1]), atual = String(linha[a.COL[col] - 1] == null ? '' : linha[a.COL[col] - 1]);
      if (v === t(atual, 5000)) return;
      if (t(antes[k], 5000) !== t(atual, 5000)) throw Error('Outra pessoa já mudou "' + col + '" neste pedido. Feche, toque em Atualizar e confira antes de salvar.');
      if (['nome', 'telefone', 'endereco', 'bairro', 'problemas'].indexOf(k) >= 0 && !v) throw Error('O campo "' + col + '" não pode ficar vazio.');
      if (k === 'telefone' && v.replace(/\D/g, '').length < 10) throw Error('Informe o telefone com DDD.');
      if (k === 'situacao' && (a.tipo === 'SOL' ? SO.SITUACOES : RG.SITUACOES).indexOf(v) < 0) throw Error('Situação inválida.');
      if ((k === 'feridos' || k === 'desalojados') && ['Sim', 'Não'].indexOf(v) < 0) throw Error('Use Sim ou Não em "' + col + '".');
      if (k === 'prioridade' && ['ALTA', 'Média', 'Normal'].indexOf(v) < 0) throw Error('Prioridade inválida.');
      mud.push({ col: col, de: atual, para: v });
    });
    if (!mud.length && !compl && !falta) throw Error('Nada foi alterado.');
    if (a.tipo === 'SOL') ligLista_(cfg);
    // Primeiro a anotação (com os valores antigos), depois os campos.
    const cObs = a.sh.getRange(row, a.COL['Observações da equipe']), obs = String(cObs.getValue() || '');
    const nota = [Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') + ' – Painel (' + quem + ')', compl.replace(/[.\s]+$/, ''),
      mud.map(function (m) { return m.col + ': de "' + (t(m.de, 300) || 'vazio') + '" para "' + (m.para || 'vazio') + '"'; }).join('; '), falta ? 'Falta: ' + falta : ''].filter(Boolean).join('. ');
    cObs.setValue(obs ? obs + '\n' + nota : nota);
    mud.forEach(function (m) { a.sh.getRange(row, a.COL[m.col]).setValue(m.para); });
    SpreadsheetApp.flush();
    const cols = mud.map(function (m) { return m.col; });
    if (q.envio) cache.put(kEnv, JSON.stringify(cols), 21600);
    return { alterados: cols };
  } finally { lock.releaseLock(); }
}

/* ---------- Inclusão pela equipe: atendimentos anotados em papel, por telefone ou WhatsApp. ----------
 * Aceita cadastro incompleto (sem telefone ou sem número da casa). Não manda e-mail.
 * Cada item traz um código próprio (ex.: R063), gravado em "Observações da equipe":
 * se o mesmo código vier de novo, devolve o protocolo que já existe em vez de duplicar. */
function ligIncluir_(q, cfg) {
  const itens = Array.isArray(q.itens) ? q.itens : [];
  if (!itens.length || itens.length > 60) throw Error('Envie de 1 a 60 atendimentos por vez.');
  if (cfg.sh.getLastRow() < 2) throw Error('Planilha sem pedidos para conferir a chave.');
  ligChavePainel_(q, String(cfg.sh.getRange(2, 1, 1, 1).getValues()[0][0]));
  const t = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').slice(0, n); };
  const quem = t(q.quem, 80); if (quem.length < 3) throw Error('Informe quem está incluindo.');
  itens.forEach(function (x) {
    if (!/^[A-Z]\d{3}$/.test(String(x.codigo || ''))) throw Error('Código inválido: ' + t(x.codigo, 20));
    if (!t(x.nome, 120) || !t(x.endereco, 220) || !t(x.problemas, 400)) throw Error('Faltam nome, endereço ou problema em ' + x.codigo + '.');
    if (SO.SITUACOES.indexOf(x.situacao) < 0) throw Error('Situação inválida em ' + x.codigo + '.');
    if (['ALTA', 'Média', 'Normal'].indexOf(x.prioridade) < 0) throw Error('Prioridade inválida em ' + x.codigo + '.');
  });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    ligLista_(cfg);
    const ja = {};
    cfg.sh.getRange(2, 1, cfg.sh.getLastRow() - 1, SO.CABEC.length).getValues().forEach(function (v) {
      const m = String(v[SOCOL['Observações da equipe'] - 1]).match(/Código da relação: ([A-Z]\d{3})/); if (m) ja[m[1]] = String(v[0]); });
    const agora = new Date(), hora = Utilities.formatDate(agora, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'), linhas = [], saida = {};
    itens.forEach(function (x) {
      if (ja[x.codigo]) { saida[x.codigo] = ja[x.codigo]; return; }
      const prot = soProximo_(cfg.p); ja[x.codigo] = saida[x.codigo] = prot;
      const nota = [hora + ' – Painel (' + quem + '). Código da relação: ' + x.codigo, t(x.nota, 1500).replace(/[.\s]+$/, ''), t(x.falta, 500) ? 'Falta: ' + t(x.falta, 500) : ''].filter(Boolean).join('. ');
      const o = { 'Protocolo': prot, 'Recebido em': agora, 'Evento': t(x.evento, 120), 'Situação': x.situacao, 'Prioridade': x.prioridade, 'Nome': t(x.nome, 120), 'Telefone / WhatsApp': t(x.telefone, 60),
        'Endereço': t(x.endereco, 220), 'Bairro / localidade': t(x.bairro, 120) || 'Bairro a informar', 'Ponto de referência': t(x.referencia, 200), 'Problemas informados': t(x.problemas, 400),
        'Feridos': 'Não', 'Desalojados / desabrigados': x.desalojados === 'Sim' ? 'Sim' : 'Não', 'Relato': t(x.relato, 2000), 'Fotos': 0, 'Vídeos': 0, 'Atendido por': t(x.atendido, 120), 'Observações da equipe': nota };
      linhas.push(SO.CABEC.map(function (c) { return o[c] == null ? '' : o[c]; }));
    });
    if (linhas.length) cfg.sh.getRange(cfg.sh.getLastRow() + 1, 1, linhas.length, SO.CABEC.length).setValues(linhas);
    SpreadsheetApp.flush();
    return { incluidos: saida, novos: linhas.length };
  } finally { lock.releaseLock(); }
}
