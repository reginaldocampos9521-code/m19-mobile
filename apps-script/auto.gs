
/* ============================================================================
 * M19 – AUTO DE VISTORIA, PROTOCOLO SEQUENCIAL E REVISÃO TÉCNICA
 * Configuração: execute configurarM19() uma vez (cria pastas, modelo, planilha e gatilho).
 * ========================================================================== */
const M19 = {
  STATUS: ['Pendente de revisão', 'Aprovado', 'Complementar', 'Refazer', 'Arquivado', 'Cancelado'],
  CABEC: ['Protocolo', 'Recebido em', 'Data da vistoria', 'Vistoriador', 'Tipo', 'Endereço', 'Bairro/localidade',
    'Solicitante', 'Situação', 'Observações da revisão', 'Revisor', 'Data da revisão',
    'Auto (Doc)', 'Auto (PDF)', 'Fotos', 'Registro (JSON)', 'ID interno', 'Material', 'Situação da entrega'],
  LOGOS: 'https://reginaldocampos9521-code.github.io/m19-mobile/',
  AZUL: '#1f2f6b', CINZA: '#eef2f7', BORDA: '#b9c4d2', W: 493
};
const M19COL = {}; M19.CABEC.forEach(function (c, i) { M19COL[c] = i + 1; });
const M19SIT = {
  'Pendente de revisão': { bg: '#fff4e5', fg: '#8a4b00', t: 'MINUTA – PENDENTE DE REVISÃO TÉCNICA',
    x: 'Registro de campo gerado automaticamente pelo M19 Mobile. Não constitui interdição, liberação de uso ou certificação de estabilidade até a revisão e assinatura pelos responsáveis.' },
  'Aprovado': { bg: '#e6f4ea', fg: '#14652f', t: 'AUTO APROVADO NA REVISÃO TÉCNICA', x: '' },
  'Complementar': { bg: '#fff8d6', fg: '#7a5d00', t: 'COMPLEMENTAÇÃO SOLICITADA',
    x: 'O vistoriador deve complementar as informações indicadas nas observações da revisão e enviar nova ficha citando este protocolo.' },
  'Refazer': { bg: '#fdecea', fg: '#a4161a', t: 'VISTORIA A REFAZER – SEM VALIDADE',
    x: 'A vistoria deve ser refeita conforme as observações da revisão. Este auto não tem validade.' },
  'Arquivado': { bg: '#eceff1', fg: '#37474f', t: 'AUTO ARQUIVADO', x: '' },
  'Cancelado': { bg: '#f5f5f5', fg: '#555555', t: 'AUTO CANCELADO – SEM VALIDADE', x: '' }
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

/* ---------- Configuração inicial ---------- */
function configurarM19() {
  const props = PropertiesService.getScriptProperties();
  const raiz = DriveApp.getFolderById(PASTA);
  const sub = function (nome) { const it = raiz.getFoldersByName(nome); return it.hasNext() ? it.next() : raiz.createFolder(nome); };
  const autos = sub('Autos de Vistoria'), fotos = sub('Fotos das Vistorias');
  props.setProperty('M19_AUTOS', autos.getId());
  props.setProperty('M19_FOTOS', fotos.getId());
  if (!props.getProperty('M19_MODELO')) props.setProperty('M19_MODELO', criarModelo_(autos));
  let ss;
  if (props.getProperty('M19_PLANILHA')) {
    ss = SpreadsheetApp.openById(props.getProperty('M19_PLANILHA'));
    ss.getSheetByName('Controle').getRange(1, 1, 1, M19.CABEC.length).setValues([M19.CABEC]).setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff');
  }
  else {
    ss = SpreadsheetApp.create('M19 – Controle de Vistorias');
    DriveApp.getFileById(ss.getId()).moveTo(raiz);
    const sh = ss.getSheets()[0].setName('Controle');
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
    props.setProperty('M19_PLANILHA', ss.getId());
  }
  let rv = ss.getSheetByName('Revisores');
  if (!rv) {
    rv = ss.insertSheet('Revisores');
    rv.getRange(1, 1, 1, 4).setValues([['Nome', 'Cargo', 'Registro profissional / matrícula', 'E-mail']])
      .setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff');
    rv.setFrozenRows(1); rv.setColumnWidths(1, 4, 240);
    ss.getSheetByName('Controle').getRange(2, M19COL['Revisor'], 2000, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInRange(rv.getRange('A2:A200'), true).setAllowInvalid(false).build());
  }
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

/* ---------- Geração do Auto a cada envio ---------- */
function m19Cfg_() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('M19_PLANILHA')) throw Error('M19 não configurado: execute configurarM19().');
  const ss = SpreadsheetApp.openById(p.getProperty('M19_PLANILHA'));
  return { autos: DriveApp.getFolderById(p.getProperty('M19_AUTOS')), fotos: DriveApp.getFolderById(p.getProperty('M19_FOTOS')),
    modelo: p.getProperty('M19_MODELO'), ss: ss, sh: ss.getSheetByName('Controle') };
}

function processarVistoria_(r, arqJson) {
  const cfg = m19Cfg_();
  const pastaFotos = cfg.fotos.createFolder(r.protocolo);
  const blobs = m19Fotos_(r);
  blobs.forEach(function (b) { pastaFotos.createFile(b.copyBlob().setName(b.getName())); });
  const doc = m19NovoDoc_(r, cfg);
  m19Render_(doc, r, null, blobs);
  doc.saveAndClose();
  const pdf = m19Pdf_(doc.getId(), r, 'Pendente de revisão', cfg);
  cfg.sh.appendRow([r.protocolo, new Date(), m19Data_(r.date), r.technician, r.kind, r.address, r.district, r.requester,
    'Pendente de revisão', '', '', '', doc.getUrl(), pdf.getUrl(), pastaFotos.getUrl(), arqJson.getUrl(), r.id,
    m19MatTexto_(r), r.deliveryStatus || 'Não se aplica']);
  return { doc: doc.getUrl(), pdf: pdf, planilha: cfg.ss.getUrl() };
}

function m19NovoDoc_(r, cfg) {
  const arq = DriveApp.getFileById(cfg.modelo).makeCopy('Auto de Vistoria ' + r.protocolo + ' – ' + r.address, cfg.autos);
  const doc = DocumentApp.openById(arq.getId());
  const f = doc.getFooter(); if (f) f.replaceText('\\{\\{PROTOCOLO\\}\\}', 'Auto de Vistoria ' + r.protocolo);
  return doc;
}

function m19Fotos_(r) {
  return (r.photos || []).map(function (p, i) {
    return Utilities.newBlob(Utilities.base64Decode(p.data.split(',')[1]), 'image/jpeg', r.protocolo + '_foto' + ('0' + (i + 1)).slice(-2) + '.jpg');
  });
}

function m19Pdf_(docId, r, sit, cfg, antigoUrl) {
  if (antigoUrl) { try { DriveApp.getFileById(m19Id_(antigoUrl)).setTrashed(true); } catch (e) { } }
  const blob = DriveApp.getFileById(docId).getAs('application/pdf').setName('Auto de Vistoria ' + r.protocolo + ' – ' + sit + '.pdf');
  return cfg.autos.createFile(blob);
}

/* ---------- Revisão: ao mudar a "Situação" na planilha, o Auto é regerado ---------- */
function aoEditarControle(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Controle' || e.range.getColumn() > M19COL['Situação'] || e.range.getLastColumn() < M19COL['Situação']) return;
  for (let row = Math.max(2, e.range.getRow()); row <= e.range.getLastRow(); row++) {
    const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
    if (!v[0] || M19.STATUS.indexOf(v[M19COL['Situação'] - 1]) < 0) continue;
    if (!v[M19COL['Revisor'] - 1]) {
      const u = (e.user && e.user.getEmail && e.user.getEmail()) || '';
      const p = u ? m19Revisor_(sh.getParent(), '', u) : null;
      if (p) sh.getRange(row, M19COL['Revisor']).setValue(p.nome);
    }
    sh.getRange(row, M19COL['Data da revisão']).setValue(new Date());
    try { atualizarAuto_(sh, row); } catch (err) { sh.getRange(row, M19COL['Observações da revisão']).setNote('Falha ao regerar o Auto: ' + err.message); }
  }
}

function m19Revisor_(ss, nome, email) {
  const rv = ss.getSheetByName('Revisores'); if (!rv || rv.getLastRow() < 2) return null;
  const v = rv.getRange(2, 1, rv.getLastRow() - 1, 4).getValues();
  const n = String(nome || '').trim().toLowerCase(), e = String(email || '').trim().toLowerCase();
  const l = v.find(function (x) { return (n && String(x[0]).trim().toLowerCase() === n) || (e && String(x[3]).trim().toLowerCase() === e); });
  return l ? { nome: String(l[0]).trim(), cargo: String(l[1]).trim(), registro: String(l[2]).trim() } : null;
}

function atualizarAuto_(sh, row) {
  const cfg = m19Cfg_();
  const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const g = function (c) { return v[M19COL[c] - 1]; };
  const jsonArq = DriveApp.getFileById(m19Id_(g('Registro (JSON)')));
  const r = JSON.parse(jsonArq.getBlob().getDataAsString());
  const dr = g('Data da revisão');
  const rev = { situacao: g('Situação'), obs: String(g('Observações da revisão') || ''), revisor: String(g('Revisor') || ''),
    data: dr instanceof Date ? Utilities.formatDate(dr, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : String(dr || '') };
  const pr = m19Revisor_(cfg.ss, rev.revisor, '');
  if (pr) { rev.revisor = pr.nome; rev.cargo = pr.cargo; rev.registro = pr.registro; }
  const docId = m19Id_(g('Auto (Doc)'));
  const doc = DocumentApp.openById(docId);
  m19Render_(doc, r, rev, m19Fotos_(r));
  doc.saveAndClose();
  const pdf = m19Pdf_(docId, r, rev.situacao, cfg, g('Auto (PDF)'));
  sh.getRange(row, M19COL['Auto (PDF)']).setValue(pdf.getUrl());
  r.reviewStatus = rev.situacao; r.review = rev; r.updatedAt = new Date().toISOString();
  jsonArq.setContent(JSON.stringify(r));
  try {
    MailApp.sendEmail(EMAIL_AVISO, 'Auto ' + r.protocolo + ' – ' + rev.situacao + ' – ' + (r.district || r.address),
      'O Auto de Vistoria ' + r.protocolo + ' foi revisado.\nSituação: ' + rev.situacao + (rev.obs ? '\nObservações: ' + rev.obs : '') +
      '\nDocumento: ' + g('Auto (Doc)') + '\nPDF: ' + pdf.getUrl(),
      { name: 'M19 Mobile – Defesa Civil SCS', attachments: [pdf.getBlob()] });
  } catch (e) { console.error(e); }
}

/* ---------- Montagem do documento ---------- */
function m19Render_(doc, r, rev, fotos) {
  rev = rev || { situacao: 'Pendente de revisão', obs: '', revisor: '', data: '' };
  const H = DocumentApp.HorizontalAlignment, W = M19.W, b = doc.getBody();
  b.clear();
  const t0 = b.getChild(0).asParagraph(); t0.setText('AUTO DE VISTORIA – M19');
  m19Estilo_(t0, 15, true).setAlignment(H.CENTER).setSpacingAfter(0);
  m19Estilo_(b.appendParagraph('Protocolo ' + r.protocolo + '  ·  Vistoria de ' + m19Data_(r.date)), 9.5, false).setAlignment(H.CENTER).setSpacingAfter(6);
  const s = M19SIT[rev.situacao] || M19SIT['Pendente de revisão'];
  const linhas = [s.t];
  if (rev.situacao !== 'Pendente de revisão') linhas.push('Revisão em ' + (rev.data || '—') + (rev.revisor ? ' por ' + rev.revisor : '') + '.');
  if (rev.obs) linhas.push('Observações da revisão: ' + rev.obs);
  if (s.x) linhas.push(s.x);
  m19Caixa_(b, linhas, s.bg, s.fg, true);

  m19Secao_(b, '1. Identificação');
  m19Kv_(b, [['Protocolo', r.protocolo], ['Data da vistoria', m19Data_(r.date)], ['Evento ou referência', r.event], ['Tipo de ocorrência', r.kind],
    ['Situação do registro', rev.situacao], ['Recebido no sistema', r.receivedAt ? Utilities.formatDate(new Date(r.receivedAt), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : '']]);
  let coord = '', mapa = '';
  if (r.lat != null && r.lon != null) {
    coord = String(r.lat).replace('.', ',') + '; ' + String(r.lon).replace('.', ',') + '  ·  ' + m19Gms_(r.lat, 'N', 'S') + ' ' + m19Gms_(r.lon, 'L', 'O');
    mapa = 'https://maps.google.com/?q=' + r.lat + ',' + r.lon;
  } else if (/^https:\/\//i.test(r.locationLink || '')) mapa = r.locationLink;
  m19Secao_(b, '2. Local vistoriado');
  const tl = m19Kv_(b, [['Endereço', r.address], ['Bairro ou localidade', r.district], ['Município', 'Santa Cruz do Sul/RS'], ['Coordenadas', coord], ['Mapa', mapa]]);
  if (mapa) tl.getCell(4, 1).editAsText().setLinkUrl(mapa);
  m19Secao_(b, '3. Solicitação');
  m19Kv_(b, [['Solicitante', r.requester], ['CPF/CNPJ', r.taxId], ['Telefone', r.requestPhone], ['Data da solicitação', m19DataHora_(r.requestDate)]]);
  m19Rotulo_(b, 'Relato do solicitante'); m19Caixa_(b, [r.requestNarrative || ''], null, null, false);
  m19Secao_(b, '4. Responsável pela vistoria');
  m19Kv_(b, [['Nome', r.technician], ['Cargo', r.inspectorRole], ['Matrícula', r.inspectorRegistration]]);
  m19Secao_(b, '5. Situação constatada'); m19Caixa_(b, [r.findings || ''], null, null, false);
  m19Secao_(b, '6. Parecer preliminar'); m19Caixa_(b, [r.technicalOpinion || ''], null, null, false);
  m19Secao_(b, '7. Material de ajuda humanitária');
  const ms = r.materials || [];
  m19Kv_(b, [['Situação da entrega', r.deliveryStatus || 'Não se aplica']]);
  if (ms.length) {
    m19Esp_(b, 3);
    const tm = b.appendTable([['Item', 'Quantidade', 'Unidade', 'Detalhe']].concat(ms.map(function (m) {
      return [m.item, String(m.qty).replace('.', ','), m.unit || '', m.detail || ''];
    })));
    tm.setBorderColor(M19.BORDA).setBorderWidth(0.75);
    [0.38, 0.16, 0.14, 0.32].forEach(function (f, i) { tm.setColumnWidth(i, M19.W * f); });
    for (let i = 0; i < tm.getNumRows(); i++) for (let j = 0; j < 4; j++) {
      const c = tm.getCell(i, j); c.setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(5);
      c.editAsText().setFontFamily('Arial').setFontSize(9.5).setBold(i === 0).setItalic(false).setForegroundColor('#111111');
      if (i === 0) c.setBackgroundColor(M19.CINZA);
    }
  }
  m19Secao_(b, '8. Revisão técnica');
  m19Kv_(b, [['Situação', rev.situacao], ['Observações da revisão', rev.obs], ['Responsável pela revisão', rev.revisor],
    ['Cargo', rev.cargo], ['Registro profissional / matrícula', rev.registro], ['Data da revisão', rev.data]]);
  const assRev = rev.revisor
    ? '______________________________\n' + rev.revisor + (rev.cargo ? '\n' + rev.cargo : '') + (rev.registro ? '\n' + rev.registro : '') + '\nResponsável pela revisão técnica'
    : '______________________________\nResponsável pela revisão técnica';

  m19Esp_(b, 26);
  const ta = b.appendTable([[
    '______________________________\n' + r.technician + '\n' + r.inspectorRole + '\nMatrícula ' + r.inspectorRegistration + '\nVistoriador',
    assRev]]);
  ta.setBorderWidth(0); ta.setColumnWidth(0, W / 2); ta.setColumnWidth(1, W / 2);
  m19Esp_(b, 26);
  const tb = b.appendTable([['______________________________\nReginaldo Martins Brito de Campos\nCoordenador Municipal de Proteção e Defesa Civil\nSecretário Municipal de Segurança e Trânsito']]);
  tb.setBorderWidth(0); tb.setColumnWidth(0, W);
  [ta, tb].forEach(function (t) {
    for (let c = 0; c < t.getRow(0).getNumCells(); c++) {
      const cell = t.getCell(0, c);
      for (let i = 0; i < cell.getNumChildren(); i++) { const p = cell.getChild(i).asParagraph(); p.setAlignment(H.CENTER); m19Estilo_(p, 9.5, false); }
    }
  });

  if (fotos && fotos.length) {
    b.appendPageBreak();
    m19Secao_(b, '9. Registro fotográfico (' + fotos.length + (fotos.length === 1 ? ' foto)' : ' fotos)'));
    const tf = b.appendTable(); tf.setBorderWidth(0);
    for (let i = 0; i < fotos.length; i += 2) {
      const row = tf.appendTableRow();
      for (let j = i; j < i + 2; j++) {
        const cell = row.appendTableCell(); cell.setWidth(W / 2);
        if (j >= fotos.length) continue;
        const p = cell.getChild(0).asParagraph(); p.setAlignment(H.CENTER);
        const im = p.appendInlineImage(fotos[j]);
        const k = Math.min((W / 2 - 14) / im.getWidth(), 300 / im.getHeight());
        im.setWidth(Math.round(im.getWidth() * k)).setHeight(Math.round(im.getHeight() * k));
        const cap = cell.appendParagraph('Foto ' + ('0' + (j + 1)).slice(-2) + '. Registro de campo enviado pelo vistoriador.');
        m19Estilo_(cap, 8.5, false).setSpacingAfter(8);
        cap.editAsText().setBold(0, 7, true);
      }
    }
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
function m19DataHora_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/); return m ? m[3] + '/' + m[2] + '/' + m[1] + ' ' + m[4] + ':' + m[5] : String(s || ''); }
function m19Gms_(v, pos, neg) {
  const a = Math.abs(v), g = Math.floor(a), m = Math.floor((a - g) * 60), s = ((a - g) * 60 - m) * 60;
  return (g + '°' + ('0' + m).slice(-2) + "'" + s.toFixed(1) + '"' + (v >= 0 ? pos : neg)).replace('.', ',');
}
function m19Id_(url) { const m = String(url || '').match(/[-\w]{25,}/); if (!m) throw Error('Link inválido: ' + url); return m[0]; }

/* ---------- Teste: gera um Auto a partir de um registro existente, sem usar a numeração ---------- */
function testeAutoM19() {
  const cfg = m19Cfg_();
  const it = DriveApp.getFolderById(PASTA).getFilesByName('M19_aa97e6fc-0ca7-4e28-a7c9-9cabec4af86c.json');
  if (!it.hasNext()) throw Error('Registro de teste não encontrado.');
  const r = JSON.parse(it.next().getBlob().getDataAsString());
  r.protocolo = 'M19-2026-TESTE'; r.receivedAt = r.updatedAt;
  const doc = m19NovoDoc_(r, cfg);
  doc.setName('TESTE – Auto de Vistoria M19-2026-TESTE');
  m19Render_(doc, r, null, m19Fotos_(r)); doc.saveAndClose();
  const pdf = m19Pdf_(doc.getId(), r, 'TESTE Pendente de revisão', cfg);
  const docC = DocumentApp.openById(doc.getId());
  m19Render_(docC, r, { situacao: 'Complementar', obs: 'Incluir foto da fachada e medidas da área atingida.', revisor: 'Revisor de Teste', cargo: 'Responsável Técnico em Edificações', registro: 'CFT 00000000000', data: '04/12/2026 17:45' }, m19Fotos_(r));
  docC.saveAndClose();
  const pdf2 = m19Pdf_(doc.getId(), r, 'TESTE Complementar', cfg);
  Logger.log('Doc: ' + doc.getUrl()); Logger.log('PDF pendente: ' + pdf.getUrl()); Logger.log('PDF complementar: ' + pdf2.getUrl());
}

function m19MatTexto_(r) {
  return (r.materials || []).map(function (m) { return m.item + ': ' + String(m.qty).replace('.', ',') + ' ' + (m.unit || '') + (m.detail ? ' (' + m.detail + ')' : ''); }).join('; ');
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
