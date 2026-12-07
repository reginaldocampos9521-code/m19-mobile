
/* ============================================================================
 * M19 – AUTO DE VISTORIA, PROTOCOLO SEQUENCIAL, VISITAS E REVISÃO TÉCNICA
 * Configuração: execute configurarM19() (cria/atualiza pastas, modelo, planilha e gatilho).
 * Um protocolo = um atendimento, que pode receber várias visitas (de vistoriadores diferentes).
 * ========================================================================== */
const M19 = {
  STATUS: ['Em atendimento', 'Pendente de revisão', 'Concluído', 'Aprovado', 'Complementar', 'Refazer', 'Arquivado', 'Cancelado', 'Duplicado', 'Excluir (teste)'],
  CABEC: ['Protocolo', 'Recebido em', 'Data da vistoria', 'Vistoriador', 'Tipo', 'Endereço', 'Bairro/localidade',
    'Solicitante', 'Situação', 'Observações da revisão', 'Revisor', 'Data da revisão',
    'Auto (Doc)', 'Auto (PDF)', 'Fotos', 'Registro (JSON)', 'ID interno', 'Material', 'Situação da entrega', 'Visitas',
    'Protocolo principal', 'Assinado'],
  ENTREGAS: ['Protocolo', 'Visita', 'Data', 'Responsável', 'Item', 'Quantidade', 'Unidade', 'Detalhe', 'Situação da entrega', 'Bairro/localidade', 'Evento'],
  EXCLUIDOS: ['Protocolo', 'Excluído em', 'Excluído por', 'Endereço', 'Solicitante', 'Recebido em', 'Visitas', 'Material'],
  TIPOS: { primeiro: 'Primeiro atendimento', complemento: 'Complemento de atendimento', vistoria: 'Vistoria técnica' },
  LOCAL: ['Endereço', 'Bairro/localidade', 'Solicitante'],
  FECHADOS: ['Aprovado', 'Arquivado', 'Cancelado', 'Duplicado', 'Excluir (teste)'],
  LOGOS: 'https://reginaldocampos9521-code.github.io/m19-mobile/',
  AZUL: '#1f2f6b', CINZA: '#eef2f7', BORDA: '#b9c4d2', W: 493
};
const M19COL = {}; M19.CABEC.forEach(function (c, i) { M19COL[c] = i + 1; });
const M19SIT = {
  'Em atendimento': { bg: '#e8f0fe', fg: '#1a3d8f', t: 'ATENDIMENTO EM ANDAMENTO',
    x: 'Há etapas de atendimento em aberto (por exemplo, entrega de materiais). O auto será encaminhado à revisão técnica quando o atendimento for concluído.' },
  'Pendente de revisão': { bg: '#fff4e5', fg: '#8a4b00', t: 'MINUTA – PENDENTE DE REVISÃO TÉCNICA',
    x: 'Registro de campo gerado automaticamente pelo M19 Mobile. Não constitui interdição, liberação de uso ou certificação de estabilidade até a revisão e assinatura pelos responsáveis.' },
  'Concluído': { bg: '#e6f4ea', fg: '#14652f', t: 'AUTO EMITIDO POR RESPONSÁVEL TÉCNICO',
    x: 'Vistoria realizada por responsável técnico (técnico em construção civil ou engenheiro); dispensada a revisão técnica.' },
  'Aprovado': { bg: '#e6f4ea', fg: '#14652f', t: 'AUTO APROVADO NA REVISÃO TÉCNICA', x: '' },
  'Complementar': { bg: '#fff8d6', fg: '#7a5d00', t: 'COMPLEMENTAÇÃO SOLICITADA',
    x: 'A equipe deve registrar uma visita de complemento neste mesmo protocolo, atendendo às observações da revisão.' },
  'Refazer': { bg: '#fdecea', fg: '#a4161a', t: 'VISTORIA A REFAZER – SEM VALIDADE',
    x: 'A vistoria deve ser refeita (nova visita neste protocolo) conforme as observações da revisão. Este auto não tem validade.' },
  'Arquivado': { bg: '#eceff1', fg: '#37474f', t: 'AUTO ARQUIVADO', x: '' },
  'Cancelado': { bg: '#f5f5f5', fg: '#555555', t: 'AUTO CANCELADO – SEM VALIDADE', x: '' },
  'Duplicado': { bg: '#f3e8fd', fg: '#5b2a86', t: 'REGISTRO DUPLICADO – SEM VALIDADE',
    x: 'Este atendimento foi registrado em duplicidade. As visitas e os materiais foram anexados ao protocolo principal indicado nas observações.' },
  'Excluir (teste)': { bg: '#f5f5f5', fg: '#555555', t: 'REGISTRO DE TESTE – SERÁ EXCLUÍDO', x: '' }
};

/* ---------- Protocolo sequencial (chamar sempre dentro da trava do script) ---------- */
function proximoProtocolo_() {
  const props = PropertiesService.getScriptProperties();
  const ano = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy');
  const chave = 'M19_SEQ_' + ano;
  const n = Number(props.getProperty(chave) || 0) + 1;
  props.setProperty(chave, String(n));
  return 'M19-' + ano + '-' + ('0000' + n).slice(-4);
}

/* ---------- Configuração (pode ser executada novamente sem perder dados) ---------- */
function configurarM19() {
  const props = PropertiesService.getScriptProperties();
  const raiz = DriveApp.getFolderById(PASTA);
  const sub = function (nome) { const it = raiz.getFoldersByName(nome); return it.hasNext() ? it.next() : raiz.createFolder(nome); };
  const autos = sub('Autos de Vistoria'), fotos = sub('Fotos das Vistorias');
  props.setProperty('M19_AUTOS', autos.getId());
  props.setProperty('M19_FOTOS', fotos.getId());
  if (!props.getProperty('M19_MODELO')) props.setProperty('M19_MODELO', criarModelo_(autos));
  let ss;
  if (props.getProperty('M19_PLANILHA')) ss = SpreadsheetApp.openById(props.getProperty('M19_PLANILHA'));
  else {
    ss = SpreadsheetApp.create('M19 – Controle de Vistorias');
    DriveApp.getFileById(ss.getId()).moveTo(raiz);
    ss.getSheets()[0].setName('Controle');
    props.setProperty('M19_PLANILHA', ss.getId());
  }
  const sh = ss.getSheetByName('Controle');
  sh.getRange(1, 1, 1, M19.CABEC.length).setValues([M19.CABEC]).setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  const col = sh.getRange(2, M19COL['Situação'], 2000, 1);
  col.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(M19.STATUS, true).setAllowInvalid(false).build());
  sh.setConditionalFormatRules(M19.STATUS.map(function (s) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(s).setBackground(M19SIT[s].bg).setFontColor(M19SIT[s].fg).setRanges([col]).build();
  }));
  sh.setColumnWidths(1, M19.CABEC.length, 140); sh.setColumnWidth(M19COL['Observações da revisão'], 260);
  sh.getRange(2, M19COL['Recebido em'], 2000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(2, M19COL['Data da revisão'], 2000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  let rv = ss.getSheetByName('Revisores');
  if (!rv) {
    rv = ss.insertSheet('Revisores');
    rv.getRange(1, 1, 1, 4).setValues([['Nome', 'Cargo', 'Registro profissional / matrícula', 'E-mail']])
      .setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff');
    rv.setFrozenRows(1); rv.setColumnWidths(1, 4, 240);
  }
  sh.getRange(2, M19COL['Revisor'], 2000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(rv.getRange('A2:A200'), true).setAllowInvalid(false).build());
  let en = ss.getSheetByName('Entregas');
  if (!en) {
    en = ss.insertSheet('Entregas');
    en.getRange(1, 1, 1, M19.ENTREGAS.length).setValues([M19.ENTREGAS]).setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff');
    en.setFrozenRows(1); en.setColumnWidths(1, M19.ENTREGAS.length, 140);
    en.getRange(2, 3, 5000, 1).setNumberFormat('dd/MM/yyyy');
  }
  let ex = ss.getSheetByName('Excluídos');
  if (!ex) {
    ex = ss.insertSheet('Excluídos');
    ex.getRange(1, 1, 1, M19.EXCLUIDOS.length).setValues([M19.EXCLUIDOS]).setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff');
    ex.setFrozenRows(1); ex.setColumnWidths(1, M19.EXCLUIDOS.length, 160);
  }
  sh.getRange(1, M19COL['Protocolo principal']).setNote('Para anexar um registro duplicado: escreva aqui o protocolo principal (ex.: M19-2026-0013) e mude a "Situação" para "Duplicado".');
  sh.getRange(1, M19COL['Situação']).setNote('"Duplicado": anexa este registro ao protocolo da coluna "Protocolo principal".\n"Excluir (teste)": apaga a linha, envia Auto, PDF, registro e fotos para a lixeira do Drive e anota na aba "Excluídos".');
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'aoEditarControle'; }))
    ScriptApp.newTrigger('aoEditarControle').forSpreadsheet(ss).onEdit().create();
  Logger.log('Planilha: ' + ss.getUrl());
  Logger.log('Modelo: ' + DocumentApp.openById(props.getProperty('M19_MODELO')).getUrl());
}

function criarModelo_(pasta) {
  const doc = DocumentApp.create('M19 – Modelo do Auto de Vistoria (não apagar)');
  DriveApp.getFileById(doc.getId()).moveTo(pasta);
  const body = doc.getBody();
  body.setPageWidth(595.28).setPageHeight(841.89).setMarginLeft(51).setMarginRight(51).setMarginTop(30).setMarginBottom(36);
  const h = doc.addHeader();
  const t = h.appendTable([['', '', '']]);
  t.setBorderWidth(0); t.setColumnWidth(0, 72); t.setColumnWidth(1, M19.W - 144); t.setColumnWidth(2, 72);
  const logo = function (cell, arq, alin) {
    const blob = UrlFetchApp.fetch(M19.LOGOS + arq).getBlob();
    const p = cell.getChild(0).asParagraph(); p.setAlignment(alin);
    const im = p.appendInlineImage(blob); const k = 57 / im.getHeight();
    im.setHeight(57).setWidth(Math.round(im.getWidth() * k));
  };
  logo(t.getCell(0, 0), 'Brasao_Santa_Cruz_do_Sul.png', DocumentApp.HorizontalAlignment.LEFT);
  logo(t.getCell(0, 2), 'Logo_Defesa_Civil_Santa_Cruz_do_Sul.png', DocumentApp.HorizontalAlignment.RIGHT);
  const c = t.getCell(0, 1); c.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
  const l1 = c.getChild(0).asParagraph(); l1.setText('PREFEITURA MUNICIPAL DE SANTA CRUZ DO SUL');
  const l2 = c.appendParagraph('Secretaria Municipal de Segurança e Trânsito – SEST');
  const l3 = c.appendParagraph('Coordenadoria Municipal de Proteção e Defesa Civil – COMPDEC');
  [l1, l2, l3].forEach(function (p, i) { p.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setSpacingAfter(0).setSpacingBefore(0); m19Estilo_(p, i ? 9 : 10.5, !i); });
  h.getChild(0).asParagraph().editAsText().setFontSize(1);
  const f = doc.addFooter();
  const fp = f.getChild(0).asParagraph();
  fp.setText('SEST – Parque da Oktoberfest, Rua Galvão Costa, 755 – Centro, Santa Cruz do Sul/RS · {{PROTOCOLO}} · ');
  m19Estilo_(fp, 7.5, false, '#444444');
  body.getChild(0).asParagraph().setText('Modelo do M19. Não edite este documento.');
  doc.saveAndClose();
  return doc.getId();
}

function m19Cfg_() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('M19_PLANILHA')) throw Error('M19 não configurado: execute configurarM19().');
  const ss = SpreadsheetApp.openById(p.getProperty('M19_PLANILHA'));
  return { autos: DriveApp.getFolderById(p.getProperty('M19_AUTOS')), fotos: DriveApp.getFolderById(p.getProperty('M19_FOTOS')),
    modelo: p.getProperty('M19_MODELO'), ss: ss, sh: ss.getSheetByName('Controle'), en: ss.getSheetByName('Entregas') };
}

/* ---------- Recebimento de uma visita (novo atendimento ou complemento) ---------- */
function m19Receber_(reg, dados) {
  dados = dados || {};
  const tipo = M19.TIPOS[dados.recordType] ? dados.recordType : 'vistoria';
  const semFotos = dados.semFotos === 'sim';
  const motivo = String(dados.motivoSemFotos || '').replace(/\s+/g, ' ').trim().slice(0, 200);
  if (!reg.photos.length && !semFotos) throw Error('Anexe as fotos ou marque "Sem fotos" e informe o motivo.');
  if (!reg.photos.length && !motivo) throw Error('Informe o motivo de não haver fotos.');
  const concluido = tipo === 'vistoria' || dados.concluido === 'sim';
  const cache = CacheService.getScriptCache();
  const ja = cache.get('M19_SUB_' + reg.id); if (ja) return ja;
  const cfg = m19Cfg_();
  const agora = new Date().toISOString();
  const visita = { n: 0, tipo: tipo, recebidoEm: agora, technician: reg.technician, inspectorRole: reg.inspectorRole,
    inspectorRegistration: reg.inspectorRegistration, date: reg.date, findings: reg.findings, technicalOpinion: reg.technicalOpinion,
    materials: reg.materials || [], deliveryStatus: reg.deliveryStatus || 'Não se aplica', lat: reg.lat, lon: reg.lon,
    locationLink: reg.locationLink, semFotos: !reg.photos.length, motivoSemFotos: reg.photos.length ? '' : motivo, fotos: [],
    assinaturaRecusa: dados.assinaturaRecusa === 'sim' };
  const assDados = /^data:image\/png;base64,[A-Za-z0-9+/]+=*$/.test(String(dados.assinatura || '')) ? String(dados.assinatura) : '';
  if (assDados.length > 1500000) throw Error('Assinatura muito grande. Limpe e assine novamente.');
  const assNome = String(dados.assinaturaNome || '').replace(/\s+/g, ' ').trim().slice(0, 120);
  if (assDados && !assNome) throw Error('Informe o nome de quem assinou.');
  let r, arqJson, row = 0, novo = false, situacao;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (tipo === 'complemento') {
      const prot = m19Prot_(dados.refProtocol);
      row = m19Linha_(cfg.sh, prot);
      if (!row) throw Error('Protocolo ' + prot + ' não encontrado. Confira o número.');
      const v = cfg.sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
      const sitAtual = v[M19COL['Situação'] - 1];
      const principal = String(v[M19COL['Protocolo principal'] - 1] || '').trim();
      if (sitAtual === 'Duplicado' && principal) throw Error('O protocolo ' + prot + ' é um registro duplicado e foi anexado ao ' + principal + '. Use o protocolo ' + principal + '.');
      if (M19.FECHADOS.indexOf(sitAtual) >= 0) throw Error('O atendimento ' + prot + ' já está encerrado (' + sitAtual + '). Abra um novo atendimento.');
      arqJson = DriveApp.getFileById(m19Id_(v[M19COL['Registro (JSON)'] - 1]));
      r = m19Normaliza_(JSON.parse(arqJson.getBlob().getDataAsString()));
    } else {
      novo = true;
      r = { id: reg.id, protocolo: proximoProtocolo_(), receivedAt: agora, event: reg.event, kind: reg.kind, address: reg.address,
        district: reg.district, requestDate: reg.requestDate, requester: reg.requester, taxId: reg.taxId, requestPhone: reg.requestPhone,
        requestNarrative: reg.requestNarrative, lat: reg.lat, lon: reg.lon, locationLink: reg.locationLink, visitas: [] };
    }
    if (r.lat == null && reg.lat != null) { r.lat = reg.lat; r.lon = reg.lon; }
    visita.n = r.visitas.length + 1;
    r.visitas.push(visita);
    situacao = concluido ? (m19DispensaRevisao_(r) ? 'Concluído' : 'Pendente de revisão') : 'Em atendimento';
    r.reviewStatus = situacao; r.updatedAt = agora;
    if (novo) arqJson = DriveApp.getFolderById(PASTA).createFile('M19_' + r.protocolo + '.json', JSON.stringify(r), MimeType.PLAIN_TEXT);
    else arqJson.setContent(JSON.stringify(r));
    cache.put('M19_SUB_' + reg.id, r.protocolo, 21600);
  } finally { lock.releaseLock(); }

  // Fotos em arquivos (o registro guarda só os identificadores)
  const pastaFotos = m19PastaFotos_(cfg, r.protocolo);
  const ids = reg.photos.map(function (p, i) {
    const nome = r.protocolo + '_v' + visita.n + '_foto' + ('0' + (i + 1)).slice(-2) + '.jpg';
    return pastaFotos.createFile(Utilities.newBlob(Utilities.base64Decode(p.data.split(',')[1]), 'image/jpeg', nome)).getId();
  });
  // Assinatura do solicitante (desenhada com o dedo no formulário)
  let ass = null;
  if (assDados) {
    const arqAss = pastaFotos.createFile(Utilities.newBlob(Utilities.base64Decode(assDados.split(',')[1]), 'image/png',
      r.protocolo + '_v' + visita.n + '_assinatura_solicitante.png'));
    ass = { id: arqAss.getId(), nome: assNome, em: agora };
  }
  const lock2 = LockService.getScriptLock(); lock2.waitLock(30000);
  try {
    r = m19Normaliza_(JSON.parse(arqJson.getBlob().getDataAsString()));
    const vv = r.visitas.filter(function (x) { return x.n === visita.n && x.recebidoEm === agora; })[0];
    if (vv) { vv.fotos = ids; if (ass) { vv.assinatura = ass; vv.assinaturaRecusa = false; } }
    arqJson.setContent(JSON.stringify(r));
  } finally { lock2.releaseLock(); }

  // Entregas (uma linha por item)
  (visita.materials || []).forEach(function (m) {
    cfg.en.appendRow([r.protocolo, visita.n, m19DataObj_(visita.date), visita.technician, m.item, m.qty, m.unit || '', m.detail || '',
      visita.deliveryStatus, r.district || '', r.event || '']);
  });

  // Documento, PDF e planilha
  let auto = null;
  try {
    let doc, pdf;
    if (novo) {
      doc = m19NovoDoc_(r, cfg);
      m19Render_(doc, r, { situacao: situacao }); doc.saveAndClose();
      pdf = m19Pdf_(doc.getId(), r, situacao, cfg);
      cfg.sh.appendRow(m19ValoresLinha_(r, situacao, doc.getUrl(), pdf.getUrl(), pastaFotos.getUrl(), arqJson.getUrl()));
    } else {
      const v = cfg.sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
      const docId = m19Id_(v[M19COL['Auto (Doc)'] - 1]);
      doc = DocumentApp.openById(docId);
      m19Render_(doc, r, m19RevDaLinha_(cfg, v, situacao)); doc.saveAndClose();
      pdf = m19Pdf_(docId, r, situacao, cfg, v[M19COL['Auto (PDF)'] - 1]);
      const nv = m19ValoresLinha_(r, situacao, v[M19COL['Auto (Doc)'] - 1], pdf.getUrl(), pastaFotos.getUrl(), arqJson.getUrl());
      ['Data da vistoria', 'Vistoriador', 'Situação', 'Auto (PDF)', 'Material', 'Situação da entrega', 'Visitas'].forEach(function (c) {
        cfg.sh.getRange(row, M19COL[c]).setValue(nv[M19COL[c] - 1]);
      });
    }
    auto = { doc: doc.getUrl(), pdf: pdf, planilha: cfg.ss.getUrl() };
  } catch (e) { console.error('Auto de Vistoria', e); }
  try { avisar_(m19Achata_(r, visita), arqJson, auto); } catch (e) { console.error('E-mail', e); }
  return r.protocolo + ' · ' + (situacao === 'Em atendimento' ? 'atendimento em andamento (visita ' + visita.n + ')' : (situacao === 'Concluído' ? 'atendimento concluído' : 'enviado para revisão técnica'));
}

/* Consulta de protocolo para o formulário de complemento */
function m19Consultar_(protocolo) {
  const cfg = m19Cfg_(); const prot = m19Prot_(protocolo);
  const row = m19Linha_(cfg.sh, prot);
  if (!row) throw Error('Protocolo ' + prot + ' não encontrado.');
  const v = cfg.sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const r = m19Normaliza_(JSON.parse(DriveApp.getFileById(m19Id_(v[M19COL['Registro (JSON)'] - 1])).getBlob().getDataAsString()));
  const sit = v[M19COL['Situação'] - 1];
  return { protocolo: prot, event: r.event, kind: r.kind, address: r.address, district: r.district, situacao: sit,
    visitas: r.visitas.length, encerrado: M19.FECHADOS.indexOf(sit) >= 0, material: m19MatTexto_(r),
    anexadoA: sit === 'Duplicado' ? String(v[M19COL['Protocolo principal'] - 1] || r.anexadoA || '').trim() : '' };
}

/* ---------- Ficha completa para consulta na página (dados, visitas e miniaturas das fotos) ---------- */
function m19Detalhe_(protocolo) {
  const cfg = m19Cfg_(); const prot = m19Prot_(protocolo);
  const row = m19Linha_(cfg.sh, prot);
  if (!row) throw Error('Protocolo ' + prot + ' não encontrado.');
  const v = cfg.sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const r = m19Normaliza_(JSON.parse(DriveApp.getFileById(m19Id_(v[M19COL['Registro (JSON)'] - 1])).getBlob().getDataAsString()));
  // Miniaturas: busca todas de uma vez no serviço de miniaturas do Drive
  const pedidos = [], destino = [];
  const token = ScriptApp.getOAuthToken();
  r.visitas.forEach(function (vi, k) { (vi.fotos || []).slice(0, 20).forEach(function (id) {
    pedidos.push({ url: 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w480', headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    destino.push(k); }); });
  const mini = r.visitas.map(function () { return []; });
  if (pedidos.length) {
    let resp = [];
    try { resp = UrlFetchApp.fetchAll(pedidos); } catch (e) { console.error('Miniaturas', e); }
    resp.forEach(function (x, i) {
      if (x.getResponseCode() === 200 && /^image\//.test(x.getHeaders()['Content-Type'] || '')) {
        mini[destino[i]].push('data:' + x.getHeaders()['Content-Type'] + ';base64,' + Utilities.base64Encode(x.getContent()));
      }
    });
  }
  r.visitas.forEach(function (vi, k) { if (!mini[k].length && (vi.fotosDados || []).length) mini[k] = vi.fotosDados.slice(0, 20); });
  const dh = function (s) { return s ? Utilities.formatDate(new Date(s), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : ''; };
  return { protocolo: prot, situacao: v[M19COL['Situação'] - 1], event: r.event, kind: r.kind, address: r.address, district: r.district,
    abertoEm: dh(r.receivedAt), requester: r.requester || '', taxId: r.taxId || '', requestPhone: r.requestPhone || '',
    requestDate: m19DataHora_(r.requestDate), requestNarrative: r.requestNarrative || '',
    mapa: (r.lat != null && r.lon != null) ? 'https://maps.google.com/?q=' + r.lat + ',' + r.lon : (/^https:\/\//i.test(r.locationLink || '') ? r.locationLink : ''),
    anexados: r.anexados || [], material: m19MatTexto_(r),
    visitas: r.visitas.map(function (vi, k) { return { n: vi.n, tipo: M19.TIPOS[vi.tipo] || vi.tipo || '', data: m19Data_(vi.date), registradaEm: dh(vi.recebidoEm),
      anexadoDe: vi.anexadoDe || '', technician: vi.technician || '', inspectorRole: vi.inspectorRole || '', inspectorRegistration: vi.inspectorRegistration || '',
      findings: vi.findings || '', technicalOpinion: vi.technicalOpinion || '', deliveryStatus: vi.deliveryStatus || '',
      materials: (vi.materials || []).map(function (m) { return { item: m.item, qty: m.qty, unit: m.unit || '', detail: m.detail || '' }; }),
      semFotos: !!vi.semFotos, motivoSemFotos: vi.motivoSemFotos || '', nFotos: (vi.fotos || []).length || (vi.fotosDados || []).length,
      assinatura: vi.assinatura ? vi.assinatura.nome : '', assinaturaRecusa: !!vi.assinaturaRecusa,
      mapa: (vi.lat != null && vi.lon != null) ? 'https://maps.google.com/?q=' + vi.lat + ',' + vi.lon : '', fotos: mini[k] }; }) };
}

/* ---------- Revisão: ao mudar a "Situação" na planilha, o Auto é regerado ---------- */
function aoEditarControle(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Controle') return;
  const c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
  const naSituacao = c1 <= M19COL['Situação'] && c2 >= M19COL['Situação'];
  const noPrincipal = c1 <= M19COL['Protocolo principal'] && c2 >= M19COL['Protocolo principal'];
  const noLocal = M19.LOCAL.some(function (c) { return c1 <= M19COL[c] && c2 >= M19COL[c]; });
  if (noLocal && !naSituacao) {
    for (let row = Math.max(2, e.range.getRow()); row <= e.range.getLastRow(); row++) {
      try { sincronizarLinha_(sh, row); }
      catch (err) { sh.getRange(row, M19COL['Endereço']).setNote('Falha ao atualizar o Auto: ' + err.message); }
    }
  }
  if (!naSituacao && !noPrincipal) return;
  // De baixo para cima: uma exclusão apaga a linha e desloca as de baixo
  for (let row = e.range.getLastRow(); row >= Math.max(2, e.range.getRow()); row--) {
    const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
    const sit = v[M19COL['Situação'] - 1];
    if (!v[0] || M19.STATUS.indexOf(sit) < 0) continue;
    if (sit === 'Excluir (teste)') {
      if (!naSituacao) continue;
      try { m19ExcluirLinha_(sh, row, m19Usuario_(e)); }
      catch (err) { sh.getRange(row, M19COL['Situação']).setNote('Falha ao excluir: ' + err.message); }
      continue;
    }
    if (sit === 'Duplicado') {
      try { m19AnexarLinha_(sh, row, v[M19COL['Protocolo principal'] - 1], m19Usuario_(e)); }
      catch (err) { sh.getRange(row, M19COL['Protocolo principal']).setNote('Não foi possível anexar: ' + err.message); }
      continue;
    }
    if (!naSituacao) continue;
    if (sit !== 'Concluído' && !v[M19COL['Revisor'] - 1]) {
      const u = m19Usuario_(e);
      const p = u ? m19Revisor_(sh.getParent(), '', u) : null;
      if (p) sh.getRange(row, M19COL['Revisor']).setValue(p.nome);
    }
    if (sit !== 'Concluído') sh.getRange(row, M19COL['Data da revisão']).setValue(new Date());
    try { atualizarAuto_(sh, row, sit === 'Concluído'); } catch (err) { sh.getRange(row, M19COL['Observações da revisão']).setNote('Falha ao regerar o Auto: ' + err.message); }
  }
}

function m19Revisor_(ss, nome, email) {
  const rv = ss.getSheetByName('Revisores'); if (!rv || rv.getLastRow() < 2) return null;
  const v = rv.getRange(2, 1, rv.getLastRow() - 1, 4).getValues();
  const n = String(nome || '').trim().toLowerCase(), e = String(email || '').trim().toLowerCase();
  const l = v.find(function (x) { return (n && String(x[0]).trim().toLowerCase() === n) || (e && String(x[3]).trim().toLowerCase() === e); });
  return l ? { nome: String(l[0]).trim(), cargo: String(l[1]).trim(), registro: String(l[2]).trim() } : null;
}

function m19RevDaLinha_(cfg, v, situacao) {
  const g = function (c) { return v[M19COL[c] - 1]; };
  const dr = g('Data da revisão');
  const rev = { situacao: situacao || g('Situação'), obs: String(g('Observações da revisão') || ''), revisor: String(g('Revisor') || ''),
    data: dr instanceof Date ? Utilities.formatDate(dr, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : String(dr || '') };
  const pr = m19Revisor_(cfg.ss, rev.revisor, '');
  if (pr) { rev.revisor = pr.nome; rev.cargo = pr.cargo; rev.registro = pr.registro; }
  return rev;
}

function atualizarAuto_(sh, row, semAviso) {
  const cfg = m19Cfg_();
  const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const g = function (c) { return v[M19COL[c] - 1]; };
  const jsonArq = DriveApp.getFileById(m19Id_(g('Registro (JSON)')));
  const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
  const rev = m19RevDaLinha_(cfg, v);
  const docId = m19Id_(g('Auto (Doc)'));
  const doc = DocumentApp.openById(docId);
  m19Render_(doc, r, rev); doc.saveAndClose();
  const pdf = m19Pdf_(docId, r, rev.situacao, cfg, g('Auto (PDF)'));
  sh.getRange(row, M19COL['Auto (PDF)']).setValue(pdf.getUrl());
  r.reviewStatus = rev.situacao; r.review = rev; r.updatedAt = new Date().toISOString();
  jsonArq.setContent(JSON.stringify(r));
  if (semAviso) return pdf;
  try {
    MailApp.sendEmail(EMAIL_AVISO, 'Auto ' + r.protocolo + ' – ' + rev.situacao + ' – ' + (r.district || r.address),
      'O Auto de Vistoria ' + r.protocolo + ' foi revisado.\nSituação: ' + rev.situacao + (rev.obs ? '\nObservações: ' + rev.obs : '') +
      (rev.revisor ? '\nRevisor: ' + rev.revisor : '') + '\nDocumento: ' + g('Auto (Doc)') + '\nPDF: ' + pdf.getUrl(),
      { name: 'M19 Mobile – Defesa Civil SCS', attachments: [pdf.getBlob()] });
  } catch (e) { console.error(e); }
}

/* ---------- Correção de endereço, bairro ou solicitante pela planilha ----------
 * Ao corrigir "Endereço", "Bairro/localidade" ou "Solicitante" na aba "Controle", o registro do atendimento
 * (JSON), a ficha consultada no formulário, a aba "Entregas", o nome do Auto e o PDF passam a usar o valor novo.
 * Sem e-mail de aviso. O valor antigo fica anotado na célula.
 * Para uma linha corrigida antes desta versão: sincronizarProtocoloM19('M19-2026-0027') no editor do Apps Script.
 */
function sincronizarLinha_(sh, row) {
  const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const g = function (c) { return v[M19COL[c] - 1]; };
  if (!v[0] || !g('Registro (JSON)')) return '';
  const prot = m19Prot_(v[0]);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const jsonArq = DriveApp.getFileById(m19Id_(g('Registro (JSON)')));
    const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
    const novo = { address: String(g('Endereço') || '').trim(), district: String(g('Bairro/localidade') || '').trim(),
      requester: String(g('Solicitante') || '').trim() };
    const nomes = { address: 'Endereço', district: 'Bairro/localidade', requester: 'Solicitante' };
    const mudou = Object.keys(novo).filter(function (k) { return novo[k] !== String(r[k] || '').trim(); });
    if (!mudou.length) return prot + ': nada a atualizar';
    const quando = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
    r.correcoes = r.correcoes || [];
    mudou.forEach(function (k) {
      r.correcoes.push({ campo: k, de: r[k] || '', para: novo[k], em: new Date().toISOString() });
      const cel = sh.getRange(row, M19COL[nomes[k]]);
      cel.setNote(((cel.getNote() || '') + '\n' + 'Corrigido em ' + quando + '. Antes: ' + (r[k] || '(vazio)')).trim());
      r[k] = novo[k];
    });
    r.updatedAt = new Date().toISOString();
    jsonArq.setContent(JSON.stringify(r));
    // Aba Entregas: bairro do protocolo
    const en = sh.getParent().getSheetByName('Entregas');
    if (en && en.getLastRow() > 1 && mudou.indexOf('district') >= 0) {
      const pe = en.getRange(2, 1, en.getLastRow() - 1, 1).getValues();
      const cb = M19.ENTREGAS.indexOf('Bairro/localidade') + 1;
      pe.forEach(function (x, i) { if (String(x[0]).trim().toUpperCase() === prot) en.getRange(i + 2, cb).setValue(r.district); });
    }
  } finally { lock.releaseLock(); }
  // Auto (Doc) com o nome novo e PDF regerado, sem e-mail
  if (g('Auto (Doc)')) {
    const arq = DriveApp.getFileById(m19Id_(g('Auto (Doc)')));
    arq.setName('Auto de Vistoria ' + prot + ' – ' + String(g('Endereço')).trim());
    atualizarAuto_(sh, row, true);
  }
  return prot + ': atualizado';
}
function sincronizarProtocoloM19(protocolo) {
  const cfg = m19Cfg_(), prot = m19Prot_(protocolo);
  const row = m19Linha_(cfg.sh, prot); if (!row) throw Error('Protocolo ' + prot + ' não encontrado.');
  Logger.log(sincronizarLinha_(cfg.sh, row));
}
/* Vendaval de 06/12/2026: endereço do 0027 corrigido na planilha em 07/12 */
function corrigirEndereco0027() { sincronizarProtocoloM19('M19-2026-0027'); }

/* ---------- Registros duplicados e de teste ----------
 * Na planilha "Controle":
 *  - Duplicado: escreva o protocolo principal na coluna "Protocolo principal" e mude a "Situação" para "Duplicado".
 *    As visitas, fotos e materiais do duplicado passam para o principal; o duplicado fica encerrado e aponta para o principal.
 *  - Teste: mude a "Situação" para "Excluir (teste)". A linha é apagada, os arquivos vão para a lixeira do Drive
 *    (recuperáveis por 30 dias) e a exclusão fica anotada na aba "Excluídos". A numeração não é reaproveitada.
 * Pelo editor do Apps Script: anexarDuplicadoM19('M19-2026-0014', 'M19-2026-0013') e excluirTesteM19('M19-2026-0001').
 */
function m19Usuario_(e) {
  try { return (e && e.user && e.user.getEmail && e.user.getEmail()) || Session.getActiveUser().getEmail() || ''; } catch (x) { return ''; }
}

function m19ExcluirLinha_(sh, row, quem) {
  const cfg = m19Cfg_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
    const g = function (c) { return v[M19COL[c] - 1]; };
    const prot = m19Prot_(v[0]);
    if (g('Situação') !== 'Excluir (teste)') throw Error('A situação do ' + prot + ' não é "Excluir (teste)".');
    ['Auto (Doc)', 'Auto (PDF)', 'Registro (JSON)'].forEach(function (c) {
      try { if (g(c)) DriveApp.getFileById(m19Id_(g(c))).setTrashed(true); } catch (x) { console.error('Lixeira ' + c, x); }
    });
    try { if (g('Fotos')) DriveApp.getFolderById(m19Id_(g('Fotos'))).setTrashed(true); } catch (x) { console.error('Lixeira fotos', x); }
    if (cfg.en && cfg.en.getLastRow() > 1) {
      const pe = cfg.en.getRange(2, 1, cfg.en.getLastRow() - 1, 1).getValues();
      for (let i = pe.length - 1; i >= 0; i--) if (String(pe[i][0]).trim().toUpperCase() === prot) cfg.en.deleteRow(i + 2);
    }
    let ex = cfg.ss.getSheetByName('Excluídos');
    if (!ex) { ex = cfg.ss.insertSheet('Excluídos'); ex.appendRow(M19.EXCLUIDOS); }
    ex.appendRow([prot, new Date(), quem || '', g('Endereço'), g('Solicitante'), g('Recebido em'), g('Visitas'), g('Material')]);
    const atual = m19Linha_(sh, prot);
    if (atual) sh.deleteRow(atual);
    return prot;
  } finally { lock.releaseLock(); }
}

function m19AnexarLinha_(sh, row, principalBruto, quem) {
  const cfg = m19Cfg_();
  const v0 = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const dup = m19Prot_(v0[0]);
  if (!String(principalBruto || '').trim()) throw Error('Escreva o protocolo principal na coluna "Protocolo principal".');
  const prin = m19Prot_(principalBruto);
  if (prin === dup) throw Error('O protocolo principal não pode ser o próprio registro.');
  let rP, pSit;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const pRow = m19Linha_(sh, prin);
    if (!pRow) throw Error('Protocolo principal ' + prin + ' não encontrado.');
    const pv = sh.getRange(pRow, 1, 1, M19.CABEC.length).getValues()[0];
    pSit = pv[M19COL['Situação'] - 1];
    if (pSit === 'Duplicado' || pSit === 'Excluir (teste)') throw Error('O protocolo principal ' + prin + ' está como "' + pSit + '".');
    const arqD = DriveApp.getFileById(m19Id_(v0[M19COL['Registro (JSON)'] - 1]));
    const rD = m19Normaliza_(JSON.parse(arqD.getBlob().getDataAsString()));
    if (rD.anexadoA) {
      if (rD.anexadoA === prin) return prin; // já anexado
      throw Error('Este registro já foi anexado ao ' + rD.anexadoA + '.');
    }
    const arqP = DriveApp.getFileById(m19Id_(pv[M19COL['Registro (JSON)'] - 1]));
    rP = m19Normaliza_(JSON.parse(arqP.getBlob().getDataAsString()));
    const agora = new Date().toISOString();
    const mapa = {};
    let pastaP = null;
    try { pastaP = DriveApp.getFolderById(m19Id_(pv[M19COL['Fotos'] - 1])); } catch (x) { pastaP = m19PastaFotos_(cfg, prin); }
    rD.visitas.forEach(function (vis) {
      const c = JSON.parse(JSON.stringify(vis));
      c.n = rP.visitas.length + 1; c.nOriginal = vis.n; c.anexadoDe = dup; c.anexadoEm = agora;
      (c.fotos || []).forEach(function (id) { try { DriveApp.getFileById(id).moveTo(pastaP); } catch (x) { console.error('Mover foto', x); } });
      mapa[vis.n] = c.n;
      rP.visitas.push(c);
    });
    ['requester', 'taxId', 'requestPhone', 'district', 'requestDate', 'event', 'locationLink'].forEach(function (k) {
      if (!String(rP[k] || '').trim() && String(rD[k] || '').trim()) rP[k] = rD[k];
    });
    if (rP.lat == null && rD.lat != null) { rP.lat = rD.lat; rP.lon = rD.lon; }
    if (String(rD.requestNarrative || '').trim() && rD.requestNarrative !== rP.requestNarrative)
      rP.requestNarrative = (String(rP.requestNarrative || '').trim() ? rP.requestNarrative + '\n\n' : '') + '[Registro anexado de ' + dup + '] ' + rD.requestNarrative;
    rP.anexados = (rP.anexados || []).concat([dup]); rP.updatedAt = agora;
    rD.anexadoA = prin; rD.reviewStatus = 'Duplicado'; rD.updatedAt = agora;
    arqP.setContent(JSON.stringify(rP));
    arqD.setContent(JSON.stringify(rD));
    if (cfg.en && cfg.en.getLastRow() > 1) {
      const n = cfg.en.getLastRow() - 1, ev = cfg.en.getRange(2, 1, n, 2).getValues();
      for (let i = 0; i < n; i++) if (String(ev[i][0]).trim().toUpperCase() === dup)
        cfg.en.getRange(i + 2, 1, 1, 2).setValues([[prin, mapa[ev[i][1]] || ev[i][1]]]);
    }
    const dRow = m19Linha_(sh, dup);
    const obs = String(sh.getRange(dRow, M19COL['Observações da revisão']).getValue() || '');
    const nota = 'Registro duplicado, anexado ao protocolo ' + prin + ' em ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') + '.';
    sh.getRange(dRow, M19COL['Observações da revisão']).setValue(obs.indexOf(nota.slice(0, 60)) >= 0 ? obs : (obs ? obs + ' ' : '') + nota);
    sh.getRange(dRow, M19COL['Protocolo principal']).setValue(prin).clearNote();
    sh.getRange(dRow, M19COL['Data da revisão']).setValue(new Date());
    if (!sh.getRange(dRow, M19COL['Revisor']).getValue() && quem) {
      const p = m19Revisor_(cfg.ss, '', quem); if (p) sh.getRange(dRow, M19COL['Revisor']).setValue(p.nome);
    }
  } finally { lock.releaseLock(); }

  // Auto do principal regerado com as visitas anexadas
  const pRow = m19Linha_(sh, prin);
  const pv = sh.getRange(pRow, 1, 1, M19.CABEC.length).getValues()[0];
  const docId = m19Id_(pv[M19COL['Auto (Doc)'] - 1]);
  const doc = DocumentApp.openById(docId);
  m19Render_(doc, rP, m19RevDaLinha_(cfg, pv, pSit)); doc.saveAndClose();
  const pdf = m19Pdf_(docId, rP, pSit, cfg, pv[M19COL['Auto (PDF)'] - 1]);
  const nv = m19ValoresLinha_(rP, pSit, pv[M19COL['Auto (Doc)'] - 1], pdf.getUrl(), pv[M19COL['Fotos'] - 1], pv[M19COL['Registro (JSON)'] - 1]);
  ['Data da vistoria', 'Vistoriador', 'Auto (PDF)', 'Material', 'Situação da entrega', 'Visitas'].forEach(function (c) {
    sh.getRange(pRow, M19COL[c]).setValue(nv[M19COL[c] - 1]);
  });
  if (!pv[M19COL['Solicitante'] - 1] && rP.requester) sh.getRange(pRow, M19COL['Solicitante']).setValue(rP.requester);
  // Auto do duplicado regerado como "Duplicado" (avisa por e-mail)
  atualizarAuto_(sh, m19Linha_(sh, dup));
  return prin;
}

/* Para executar pelo editor do Apps Script */
function anexarDuplicadoM19(duplicado, principal) {
  const cfg = m19Cfg_(), dup = m19Prot_(duplicado), prin = m19Prot_(principal);
  const row = m19Linha_(cfg.sh, dup); if (!row) throw Error('Protocolo ' + dup + ' não encontrado.');
  cfg.sh.getRange(row, M19COL['Protocolo principal']).setValue(prin);
  cfg.sh.getRange(row, M19COL['Situação']).setValue('Duplicado');
  Logger.log(dup + ' anexado ao ' + m19AnexarLinha_(cfg.sh, row, prin, m19Usuario_()));
}
function excluirTesteM19(protocolo) {
  const cfg = m19Cfg_(), prot = m19Prot_(protocolo);
  const row = m19Linha_(cfg.sh, prot); if (!row) throw Error('Protocolo ' + prot + ' não encontrado.');
  cfg.sh.getRange(row, M19COL['Situação']).setValue('Excluir (teste)');
  Logger.log(m19ExcluirLinha_(cfg.sh, row, m19Usuario_()) + ' excluído.');
}
/* Correção do vendaval de 06/12/2026: testes 0001/0002 e duplicados 0006 (→ 0012) e 0014 (→ 0013) */
function corrigirRegistros06Dez2026() {
  excluirTesteM19('M19-2026-0001');
  excluirTesteM19('M19-2026-0002');
  anexarDuplicadoM19('M19-2026-0006', 'M19-2026-0012');
  anexarDuplicadoM19('M19-2026-0014', 'M19-2026-0013');
}

/* ---------- Apoio ---------- */
function m19Prot_(p) {
  const s = String(p || '').toUpperCase().replace(/\s+/g, '');
  const m = s.match(/^M19-?(\d{4})-?(\d{1,4})$/); if (!m) throw Error('Protocolo inválido. Use o formato M19-2026-0001.');
  return 'M19-' + m[1] + '-' + ('0000' + m[2]).slice(-4);
}
function m19Linha_(sh, prot) {
  const n = sh.getLastRow(); if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim().toUpperCase() === prot) return i + 2;
  return 0;
}
function m19PastaFotos_(cfg, prot) { const it = cfg.fotos.getFoldersByName(prot); return it.hasNext() ? it.next() : cfg.fotos.createFolder(prot); }
function m19NovoDoc_(r, cfg) {
  const arq = DriveApp.getFileById(cfg.modelo).makeCopy('Auto de Vistoria ' + r.protocolo + ' – ' + r.address, cfg.autos);
  const doc = DocumentApp.openById(arq.getId());
  const f = doc.getFooter(); if (f) f.replaceText('\\{\\{PROTOCOLO\\}\\}', 'Auto de Vistoria ' + r.protocolo);
  return doc;
}
function m19Pdf_(docId, r, sit, cfg, antigoUrl) {
  if (antigoUrl) { try { DriveApp.getFileById(m19Id_(antigoUrl)).setTrashed(true); } catch (e) { } }
  const blob = DriveApp.getFileById(docId).getAs('application/pdf').setName('Auto de Vistoria ' + r.protocolo + ' – ' + sit + '.pdf');
  return cfg.autos.createFile(blob);
}
/* Converte registros antigos (uma visita, fotos dentro do arquivo) para o formato de visitas */
function m19Normaliza_(r) {
  if (Array.isArray(r.visitas)) return r;
  r.visitas = [{ n: 1, tipo: 'vistoria', recebidoEm: r.receivedAt || r.updatedAt, technician: r.technician, inspectorRole: r.inspectorRole,
    inspectorRegistration: r.inspectorRegistration, date: r.date, findings: r.findings, technicalOpinion: r.technicalOpinion,
    materials: r.materials || [], deliveryStatus: r.deliveryStatus || 'Não se aplica', lat: r.lat, lon: r.lon, locationLink: r.locationLink,
    semFotos: !(r.photos || []).length, motivoSemFotos: '', fotos: [], fotosDados: (r.photos || []).map(function (p) { return p.data; }) }];
  delete r.photos;
  return r;
}
function m19FotosVisita_(v, prot) {
  if (v.fotosDados && v.fotosDados.length) return v.fotosDados.map(function (d, i) {
    return Utilities.newBlob(Utilities.base64Decode(d.split(',')[1]), 'image/jpeg', prot + '_v' + v.n + '_' + (i + 1) + '.jpg'); });
  return (v.fotos || []).map(function (id) { try { return DriveApp.getFileById(id).getBlob(); } catch (e) { return null; } }).filter(Boolean);
}
function m19Responsaveis_(r) {
  const vistos = {}, out = [];
  r.visitas.forEach(function (v) { const k = String(v.technician || '').trim().toLowerCase(); if (k && !vistos[k]) { vistos[k] = 1; out.push(v); } });
  return out;
}
function m19MatTotal_(r) {
  const tot = {}, ordem = [];
  r.visitas.forEach(function (v) { (v.materials || []).forEach(function (m) {
    const k = m.item + '|' + (m.unit || ''); if (!tot[k]) { tot[k] = { item: m.item, unit: m.unit || '', qty: 0 }; ordem.push(k); } tot[k].qty += Number(m.qty) || 0; }); });
  return ordem.map(function (k) { return tot[k]; });
}
function m19MatTexto_(r) {
  if (r.visitas) return m19MatTotal_(r).map(function (m) { return m.item + ': ' + String(m.qty).replace('.', ',') + ' ' + m.unit; }).join('; ');
  return (r.materials || []).map(function (m) { return m.item + ': ' + String(m.qty).replace('.', ',') + ' ' + (m.unit || ''); }).join('; ');
}
function m19ValoresLinha_(r, sit, doc, pdf, fotos, json) {
  const ult = r.visitas[r.visitas.length - 1];
  return [r.protocolo, new Date(r.receivedAt), m19Data_(ult.date), m19Responsaveis_(r).map(function (v) { return v.technician; }).join(', '),
    r.kind, r.address, r.district, r.requester, sit, '', '', '', doc, pdf, fotos, json, r.id, m19MatTexto_(r), ult.deliveryStatus || 'Não se aplica', r.visitas.length];
}
/* Visão "achatada" da visita para o e-mail */
function m19Achata_(r, v) {
  return { protocolo: r.protocolo, id: r.id, technician: v.technician, inspectorRole: v.inspectorRole, inspectorRegistration: v.inspectorRegistration,
    date: v.date, event: r.event, kind: (M19.TIPOS[v.tipo] || '') + ' – ' + r.kind + ' (visita ' + v.n + ')', address: r.address, district: r.district,
    requester: r.requester, requestPhone: r.requestPhone, findings: v.findings, technicalOpinion: v.technicalOpinion,
    lat: v.lat != null ? v.lat : r.lat, lon: v.lon != null ? v.lon : r.lon, locationLink: v.locationLink || r.locationLink,
    materials: v.materials, deliveryStatus: v.deliveryStatus, photos: (v.fotos || []).map(function () { return 1; }) };
}

/* ---------- Montagem do documento ---------- */
function m19Render_(doc, r, rev) {
  r = m19Normaliza_(r);
  rev = rev || { situacao: 'Pendente de revisão' };
  rev.obs = rev.obs || ''; rev.revisor = rev.revisor || ''; rev.data = rev.data || '';
  const H = DocumentApp.HorizontalAlignment, W = M19.W, b = doc.getBody();
  const vs = r.visitas, ult = vs[vs.length - 1];
  b.clear();
  const t0 = b.getChild(0).asParagraph(); t0.setText('AUTO DE VISTORIA – M19');
  m19Estilo_(t0, 15, true).setAlignment(H.CENTER).setSpacingAfter(0);
  m19Estilo_(b.appendParagraph('Protocolo ' + r.protocolo + '  ·  ' + vs.length + (vs.length === 1 ? ' visita' : ' visitas') + '  ·  Última em ' + m19Data_(ult.date)), 9.5, false)
    .setAlignment(H.CENTER).setSpacingAfter(6);
  const s = M19SIT[rev.situacao] || M19SIT['Pendente de revisão'];
  const linhas = [s.t];
  if (['Em atendimento', 'Pendente de revisão', 'Concluído'].indexOf(rev.situacao) < 0) linhas.push('Revisão em ' + (rev.data || '—') + (rev.revisor ? ' por ' + rev.revisor : '') + '.');
  if (rev.obs) linhas.push('Observações da revisão: ' + rev.obs);
  if (s.x) linhas.push(s.x);
  m19Caixa_(b, linhas, s.bg, s.fg, true);

  m19Secao_(b, '1. Identificação do atendimento');
  m19Kv_(b, [['Protocolo', r.protocolo], ['Evento ou referência', r.event], ['Tipo de ocorrência', r.kind], ['Situação', rev.situacao],
    ['Aberto em', r.receivedAt ? Utilities.formatDate(new Date(r.receivedAt), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : ''],
    ['Visitas registradas', String(vs.length)]].concat(
    (r.anexados || []).length ? [['Registros duplicados anexados', r.anexados.join(', ')]] : []).concat(
    r.anexadoA ? [['Anexado ao protocolo', r.anexadoA]] : []));
  let coord = '', mapa = '';
  if (r.lat != null && r.lon != null) {
    coord = String(r.lat).replace('.', ',') + '; ' + String(r.lon).replace('.', ',') + '  ·  ' + m19Gms_(r.lat, 'N', 'S') + ' ' + m19Gms_(r.lon, 'L', 'O');
    mapa = 'https://maps.google.com/?q=' + r.lat + ',' + r.lon;
  } else if (/^https:\/\//i.test(r.locationLink || '')) mapa = r.locationLink;
  m19Secao_(b, '2. Local');
  const tl = m19Kv_(b, [['Endereço', r.address], ['Bairro ou localidade', r.district], ['Município', 'Santa Cruz do Sul/RS'], ['Coordenadas', coord], ['Mapa', mapa]]);
  if (mapa) tl.getCell(4, 1).editAsText().setLinkUrl(mapa);
  m19Secao_(b, '3. Solicitação');
  m19Kv_(b, [['Solicitante', r.requester], ['CPF/CNPJ', r.taxId], ['Telefone', r.requestPhone], ['Data da solicitação', m19DataHora_(r.requestDate)]]);
  m19Rotulo_(b, 'Relato do solicitante'); m19Caixa_(b, [r.requestNarrative || ''], null, null, false);

  m19Secao_(b, '4. Histórico de visitas');
  m19Grade_(b, [['Visita', 'Data', 'Tipo', 'Responsável', 'Material', 'Fotos']].concat(vs.map(function (v) {
    return [String(v.n), m19Data_(v.date), (M19.TIPOS[v.tipo] || '') + (v.anexadoDe ? ' (anexada de ' + v.anexadoDe + ')' : ''), v.technician,
      (v.materials || []).map(function (m) { return m.item + ' ' + String(m.qty).replace('.', ',') + ' ' + (m.unit || ''); }).join('; ') || '—',
      v.semFotos ? 'Sem fotos' : String((v.fotos || []).length || (v.fotosDados || []).length)];
  })), [0.09, 0.14, 0.2, 0.2, 0.27, 0.1]);

  m19Secao_(b, '5. Detalhamento das visitas');
  vs.forEach(function (v) {
    m19Rotulo_(b, 'Visita ' + v.n + ' – ' + (M19.TIPOS[v.tipo] || '') + ' – ' + m19Data_(v.date) + (v.anexadoDe ? ' – anexada do registro duplicado ' + v.anexadoDe : ''));
    const cv = (v.lat != null && v.lon != null) ? String(v.lat).replace('.', ',') + '; ' + String(v.lon).replace('.', ',') : '';
    m19Kv_(b, [['Responsável', v.technician + ' – ' + v.inspectorRole + ' (matrícula ' + v.inspectorRegistration + ')'],
      ['Registrada no sistema', v.recebidoEm ? Utilities.formatDate(new Date(v.recebidoEm), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : ''],
      ['Coordenadas da visita', cv], ['Situação da entrega', v.deliveryStatus],
      ['Fotos', v.semFotos ? 'Sem fotos – ' + (v.motivoSemFotos || 'motivo não informado') : String((v.fotos || []).length || (v.fotosDados || []).length)],
      ['Assinatura do solicitante', v.assinatura ? 'Colhida – ' + v.assinatura.nome : (v.assinaturaRecusa ? 'Não colhida (ausente ou recusou)' : 'Não colhida nesta visita')]]);
    m19Rotulo_(b, 'Situação constatada'); m19Caixa_(b, [v.findings || ''], null, null, false);
    m19Rotulo_(b, 'Parecer preliminar'); m19Caixa_(b, [v.technicalOpinion || ''], null, null, false);
    if ((v.materials || []).length) {
      m19Rotulo_(b, 'Material entregue nesta visita');
      m19Grade_(b, [['Item', 'Quantidade', 'Unidade', 'Detalhe']].concat(v.materials.map(function (m) {
        return [m.item, String(m.qty).replace('.', ','), m.unit || '', m.detail || '']; })), [0.38, 0.16, 0.14, 0.32]);
    }
    m19Esp_(b, 6);
  });

  m19Secao_(b, '6. Material de ajuda humanitária – total do atendimento');
  const tot = m19MatTotal_(r);
  if (tot.length) m19Grade_(b, [['Item', 'Quantidade total', 'Unidade']].concat(tot.map(function (m) { return [m.item, String(m.qty).replace('.', ','), m.unit]; })), [0.56, 0.24, 0.2]);
  else m19Caixa_(b, ['Nenhum material registrado.'], null, null, false);

  m19Secao_(b, '7. Revisão técnica');
  if (rev.situacao === 'Concluído') m19Kv_(b, [['Situação', 'Concluído'], ['Revisão técnica', 'Dispensada: vistoria realizada por responsável técnico']]);
  else m19Kv_(b, [['Situação', rev.situacao], ['Observações da revisão', rev.obs], ['Responsável pela revisão', rev.revisor],
    ['Cargo', rev.cargo], ['Registro profissional / matrícula', rev.registro], ['Data da revisão', rev.data]]);

  // Assinatura do solicitante: a última colhida em campo; sem assinatura, linha em branco para coleta
  m19Secao_(b, 'Ciência do solicitante');
  m19Estilo_(b.appendParagraph('Declaro que acompanhei o atendimento registrado neste Auto e que as informações sobre o imóvel conferem.'), 9.5, false).setSpacingAfter(4);
  const comAss = vs.filter(function (v) { return v.assinatura && v.assinatura.id; });
  const ultAss = comAss[comAss.length - 1];
  let blobAss = null;
  if (ultAss) { try { blobAss = DriveApp.getFileById(ultAss.assinatura.id).getBlob(); } catch (e) { console.error('Assinatura', e); } }
  if (blobAss) {
    const pa = b.appendParagraph(''); pa.setAlignment(H.CENTER).setSpacingBefore(4).setSpacingAfter(0);
    const ia = pa.appendInlineImage(blobAss); const ka = Math.min(220 / ia.getWidth(), 70 / ia.getHeight());
    ia.setWidth(Math.round(ia.getWidth() * ka)).setHeight(Math.round(ia.getHeight() * ka));
    const ta = b.appendTable([['______________________________\n' + ultAss.assinatura.nome + '\nSolicitante / responsável pelo imóvel\nAssinado na tela do celular em ' +
      Utilities.formatDate(new Date(ultAss.assinatura.em), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') + ' (visita ' + ultAss.n + ')']]);
    ta.setBorderWidth(0); ta.setColumnWidth(0, W); m19Centra_(ta);
  } else {
    const rec = vs.filter(function (v) { return v.assinaturaRecusa; }).pop();
    m19Esp_(b, 22);
    const ta = b.appendTable([['______________________________\n' + (r.requester || 'Nome:') + '\nSolicitante / responsável pelo imóvel' +
      (rec ? '\nNão assinado: solicitante ausente ou não quis assinar (visita ' + rec.n + ')' : '')]]);
    ta.setBorderWidth(0); ta.setColumnWidth(0, W); m19Centra_(ta);
  }

  // Assinaturas: cada responsável por visita, o revisor e o Coordenador
  const ass = m19Responsaveis_(r).map(function (v) {
    return '______________________________\n' + v.technician + '\n' + v.inspectorRole + '\nMatrícula ' + v.inspectorRegistration + '\nResponsável por visita';
  });
  if (rev.situacao !== 'Concluído') ass.push(rev.revisor
    ? '______________________________\n' + rev.revisor + (rev.cargo ? '\n' + rev.cargo : '') + (rev.registro ? '\n' + rev.registro : '') + '\nResponsável pela revisão técnica'
    : '______________________________\nResponsável pela revisão técnica');
  for (let i = 0; i < ass.length; i += 2) {
    m19Esp_(b, 22);
    const ta = b.appendTable([[ass[i], ass[i + 1] || '']]); ta.setBorderWidth(0); ta.setColumnWidth(0, W / 2); ta.setColumnWidth(1, W / 2);
    m19Centra_(ta);
  }
  m19Esp_(b, 22);
  const tb = b.appendTable([['______________________________\nReginaldo Martins Brito de Campos\nCoordenador Municipal de Proteção e Defesa Civil\nSecretário Municipal de Segurança e Trânsito']]);
  tb.setBorderWidth(0); tb.setColumnWidth(0, W); m19Centra_(tb);

  const fotos = [];
  vs.forEach(function (v) { m19FotosVisita_(v, r.protocolo).forEach(function (bl) { fotos.push({ blob: bl, v: v }); }); });
  if (fotos.length) {
    b.appendPageBreak();
    m19Secao_(b, '8. Registro fotográfico (' + fotos.length + (fotos.length === 1 ? ' foto)' : ' fotos)'));
    const tf = b.appendTable(); tf.setBorderWidth(0);
    for (let i = 0; i < fotos.length; i += 2) {
      const row = tf.appendTableRow();
      for (let j = i; j < i + 2; j++) {
        const cell = row.appendTableCell(); cell.setWidth(W / 2);
        if (j >= fotos.length) continue;
        const p = cell.getChild(0).asParagraph(); p.setAlignment(H.CENTER);
        const im = p.appendInlineImage(fotos[j].blob);
        const k = Math.min((W / 2 - 14) / im.getWidth(), 300 / im.getHeight());
        im.setWidth(Math.round(im.getWidth() * k)).setHeight(Math.round(im.getHeight() * k));
        const rot = 'Foto ' + ('0' + (j + 1)).slice(-2) + '.';
        const cap = cell.appendParagraph(rot + ' Visita ' + fotos[j].v.n + ' – ' + m19Data_(fotos[j].v.date) + ' – ' + fotos[j].v.technician + '.');
        m19Estilo_(cap, 8.5, false).setSpacingAfter(8);
        cap.editAsText().setBold(0, rot.length - 1, true);
      }
    }
  }
}

function m19Centra_(t) {
  for (let c = 0; c < t.getRow(0).getNumCells(); c++) {
    const cell = t.getCell(0, c);
    for (let i = 0; i < cell.getNumChildren(); i++) { const p = cell.getChild(i).asParagraph(); p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); m19Estilo_(p, 9.5, false); }
  }
}
function m19Estilo_(p, size, bold, cor) {
  const t = p.editAsText(); t.setFontFamily('Arial').setFontSize(size).setBold(bold).setItalic(false).setForegroundColor(cor || '#111111');
  return p;
}
function m19Esp_(b, size) { const p = b.appendParagraph(''); p.editAsText().setFontSize(size || 4); p.setSpacingAfter(0).setSpacingBefore(0); return p; }
function m19Rotulo_(b, txt) { m19Estilo_(b.appendParagraph(txt), 9.5, true).setSpacingBefore(6).setSpacingAfter(2); }
function m19Secao_(b, titulo) {
  m19Esp_(b, 4);
  const t = b.appendTable([[titulo]]); t.setBorderWidth(0); t.setColumnWidth(0, M19.W);
  const c = t.getCell(0, 0); c.setBackgroundColor(M19.AZUL).setPaddingTop(3).setPaddingBottom(3).setPaddingLeft(6);
  m19Estilo_(c.getChild(0).asParagraph(), 10.5, true, '#ffffff');
  m19Esp_(b, 3);
}
function m19Kv_(b, rows) {
  const vazio = function (x) { return x == null || String(x).trim() === ''; };
  const t = b.appendTable(rows.map(function (r) { return [r[0], vazio(r[1]) ? 'Não informado' : String(r[1])]; }));
  t.setBorderColor(M19.BORDA).setBorderWidth(0.75); t.setColumnWidth(0, M19.W * 0.32); t.setColumnWidth(1, M19.W * 0.68);
  for (let i = 0; i < rows.length; i++) {
    const a = t.getCell(i, 0), v = t.getCell(i, 1);
    a.setBackgroundColor(M19.CINZA);
    [a, v].forEach(function (c) { c.setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(5); });
    a.editAsText().setFontFamily('Arial').setFontSize(9.5).setBold(true).setForegroundColor('#111111');
    v.editAsText().setFontFamily('Arial').setFontSize(9.5).setBold(false).setItalic(vazio(rows[i][1])).setForegroundColor(vazio(rows[i][1]) ? '#777777' : '#111111');
  }
  return t;
}
function m19Grade_(b, rows, fr) {
  const t = b.appendTable(rows.map(function (r) { return r.map(function (x) { return String(x == null ? '' : x); }); }));
  t.setBorderColor(M19.BORDA).setBorderWidth(0.75);
  fr.forEach(function (f, i) { t.setColumnWidth(i, M19.W * f); });
  for (let i = 0; i < t.getNumRows(); i++) for (let j = 0; j < fr.length; j++) {
    const c = t.getCell(i, j); c.setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(4);
    c.editAsText().setFontFamily('Arial').setFontSize(8.5).setBold(i === 0).setItalic(false).setForegroundColor('#111111');
    if (i === 0) c.setBackgroundColor(M19.CINZA);
  }
  return t;
}
function m19Caixa_(b, linhas, bg, fg, negritoPrimeira) {
  const vazio = linhas.length === 1 && !String(linhas[0]).trim();
  const txt = vazio ? 'Não informado' : linhas.join('\n');
  const t = b.appendTable([[txt]]); t.setBorderColor(fg || M19.BORDA).setBorderWidth(0.75); t.setColumnWidth(0, M19.W);
  const c = t.getCell(0, 0); if (bg) c.setBackgroundColor(bg);
  c.setPaddingTop(5).setPaddingBottom(5).setPaddingLeft(7).setPaddingRight(7);
  const tx = c.editAsText(); tx.setFontFamily('Arial').setFontSize(9.5).setBold(false).setItalic(vazio).setForegroundColor(vazio ? '#777777' : (fg || '#111111'));
  if (negritoPrimeira && !vazio) tx.setBold(0, String(linhas[0]).length - 1, true);
  return t;
}
function m19Data_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[3] + '/' + m[2] + '/' + m[1] : String(s || ''); }
function m19DataObj_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : ''; }
function m19DataHora_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/); return m ? m[3] + '/' + m[2] + '/' + m[1] + ' ' + m[4] + ':' + m[5] : String(s || ''); }
function m19Gms_(v, pos, neg) {
  const a = Math.abs(v), g = Math.floor(a), m = Math.floor((a - g) * 60), s = ((a - g) * 60 - m) * 60;
  return (g + '°' + ('0' + m).slice(-2) + "'" + s.toFixed(1) + '"' + (v >= 0 ? pos : neg)).replace('.', ',');
}
function m19Id_(url) { const m = String(url || '').match(/[-\w]{25,}/); if (!m) throw Error('Link inválido: ' + url); return m[0]; }

/* ---------- Teste: Auto com duas visitas, sem usar a numeração nem a planilha ---------- */
function testeAutoM19() {
  const cfg = m19Cfg_();
  const it = DriveApp.getFolderById(PASTA).getFilesByName('M19_aa97e6fc-0ca7-4e28-a7c9-9cabec4af86c.json');
  if (!it.hasNext()) throw Error('Registro de teste não encontrado.');
  const r = m19Normaliza_(JSON.parse(it.next().getBlob().getDataAsString()));
  r.protocolo = 'M19-2026-TESTE'; r.receivedAt = r.visitas[0].recebidoEm;
  const v1 = r.visitas[0]; v1.tipo = 'primeiro'; v1.deliveryStatus = 'Entregue no ato';
  v1.materials = [{ item: 'Lona plástica', qty: 24, unit: 'm²', detail: '4 x 6 m' }];
  v1.findings = 'TESTE – Destelhamento parcial após vendaval. Atendimento noturno; lona instalada provisoriamente.';
  r.visitas.push({ n: 2, tipo: 'complemento', recebidoEm: new Date().toISOString(), technician: 'Vistoriador de Teste', inspectorRole: 'Agente de Defesa Civil',
    inspectorRegistration: '12345', date: '2026-12-02', findings: 'TESTE – Entrega de telhas e cesta básica.', technicalOpinion: 'TESTE – Telhado recomposto pela família.',
    materials: [{ item: 'Telha de fibrocimento', qty: 20, unit: 'un', detail: '2,44 x 1,10 m' }, { item: 'Cesta básica', qty: 1, unit: 'un', detail: '' }],
    deliveryStatus: 'Entregue no ato', semFotos: true, motivoSemFotos: 'Período noturno', fotos: [] });
  const doc = m19NovoDoc_(r, cfg);
  doc.setName('TESTE – Auto de Vistoria M19-2026-TESTE (2 visitas)');
  m19Render_(doc, r, { situacao: 'Em atendimento' }); doc.saveAndClose();
  const pdf = m19Pdf_(doc.getId(), r, 'TESTE 2 visitas', cfg);
  Logger.log('Doc: ' + doc.getUrl()); Logger.log('PDF: ' + pdf.getUrl());
}

/* ---------- Autocadastro de revisores (link próprio, com chave separada) ---------- */
function definirChaveRevisor() {
  const k = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  PropertiesService.getScriptProperties().setProperty('M19_CHAVE_REVISOR', k);
  Logger.log('Link de cadastro: ' + M19.LOGOS + 'revisor.html?chave=' + k);
}

function m19CadastrarRevisor_(chave, d) {
  const ok = PropertiesService.getScriptProperties().getProperty('M19_CHAVE_REVISOR');
  if (!ok || typeof chave !== 'string' || chave !== ok) throw Error('Link de cadastro inválido ou desativado.');
  d = d || {};
  const t = function (v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max); };
  const r = { nome: t(d.nome, 120), cargo: t(d.cargo, 120), registro: t(d.registro, 60), email: t(d.email, 120).toLowerCase() };
  if (r.nome.length < 5 || r.nome.indexOf(' ') < 0) throw Error('Informe o nome completo.');
  if (r.cargo.length < 3) throw Error('Informe o cargo.');
  if (r.registro.length < 2) throw Error('Informe o registro profissional ou a matrícula.');
  if (!/^[^@\s]+@[^@\s]+\.[a-z]{2,}$/i.test(r.email)) throw Error('Informe um e-mail válido.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let novo = true;
  try {
    const ss = m19Cfg_().ss, rv = ss.getSheetByName('Revisores');
    const n = Math.max(0, rv.getLastRow() - 1);
    const v = n ? rv.getRange(2, 1, n, 4).getValues() : [];
    const i = v.findIndex(function (x) { return String(x[3]).trim().toLowerCase() === r.email || String(x[0]).trim().toLowerCase() === r.nome.toLowerCase(); });
    if (i >= 0) { novo = false; rv.getRange(i + 2, 1, 1, 4).setValues([[r.nome, r.cargo, r.registro, r.email]]); }
    else rv.appendRow([r.nome, r.cargo, r.registro, r.email]);
    try { ss.addEditor(r.email); } catch (e) { console.error('addEditor', e); }
  } finally { lock.releaseLock(); }
  try {
    MailApp.sendEmail(EMAIL_AVISO, 'M19 – Revisor ' + (novo ? 'cadastrado' : 'atualizado') + ': ' + r.nome,
      'Nome: ' + r.nome + '\nCargo: ' + r.cargo + '\nRegistro/matrícula: ' + r.registro + '\nE-mail: ' + r.email +
      '\n\nO acesso de edição à planilha "M19 – Controle de Vistorias" foi liberado para este e-mail.', { name: 'M19 Mobile – Defesa Civil SCS' });
  } catch (e) { console.error(e); }
  return novo ? 'Cadastro concluído.' : 'Cadastro atualizado.';
}

/* ---------- Roteamento dos envios feitos pela página externa ---------- */
function m19Rota_(req) {
  if (req.acao === 'revisor') return { ok: true, mensagem: m19CadastrarRevisor_(req.chave, req.dados) };
  if (req.acao === 'consultar') {
    if (!valida_(req.chave)) throw Error('Link de envio inválido ou desativado.');
    return { ok: true, dados: m19Consultar_(req.protocolo) };
  }
  if (req.acao === 'detalhe') {
    if (!valida_(req.chave)) throw Error('Link de envio inválido ou desativado.');
    return { ok: true, dados: m19Detalhe_(req.protocolo) };
  }
  return { ok: true, protocolo: enviarVistoria(req.chave, req.dados) };
}

/* ---------- Vistorias de responsável técnico dispensam revisão ----------
 * Vistoria concluída por técnico em construção civil (Rafael Ribeiro Lubarino) ou por engenheiro
 * vai direto para "Concluído", sem passar por "Pendente de revisão".
 */
function m19DispensaRevisao_(r) {
  return (r.visitas || []).some(function (v) {
    return /lubarino/i.test(v.technician || '') || /engenh/i.test(v.inspectorRole || '') || /engenh/i.test(v.technician || '');
  });
}
/* Passa para "Concluído" os protocolos pendentes de revisão feitos por responsável técnico (rodar uma vez) */
function concluirSemRevisaoM19() {
  const cfg = m19Cfg_(), sh = cfg.sh, n = sh.getLastRow(), log = [];
  if (n < 2) return;
  const v = sh.getRange(2, 1, n - 1, M19.CABEC.length).getValues();
  v.forEach(function (l, i) {
    if (l[M19COL['Situação'] - 1] !== 'Pendente de revisão' || !l[M19COL['Registro (JSON)'] - 1]) return;
    try {
      const r = m19Normaliza_(JSON.parse(DriveApp.getFileById(m19Id_(l[M19COL['Registro (JSON)'] - 1])).getBlob().getDataAsString()));
      if (!m19DispensaRevisao_(r)) return;
      sh.getRange(i + 2, M19COL['Situação']).setValue('Concluído');
      atualizarAuto_(sh, i + 2, true);
      log.push(l[0] + ': Concluído');
    } catch (e) { log.push(l[0] + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n') || 'Nenhum protocolo pendente de responsável técnico.');
}
