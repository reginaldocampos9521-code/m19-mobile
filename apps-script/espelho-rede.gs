/* ============================================================================
 * M19 – ESPELHO PARA A PASTA DA REDE (\\srv-dfs-01\SESMob\DefesaCivil\M19_VISTORIAS)
 * Mantém no Meu Drive a pasta "M19_VISTORIAS_REDE", com a mesma estrutura da pasta da rede.
 * O Google Drive para computador sincroniza essa pasta no PC da SEST e uma tarefa agendada
 * do Windows copia o conteúdo para o servidor a cada 15 minutos.
 *   01_Sistema/        M19_Controle_de_Vistorias.xlsx (planilha atualizada)
 *   02_Vistorias/AAAA/MM/<Protocolo – Endereço>.txt     (ficha do atendimento)
 *   03_Fotografias/AAAA/MM/<Protocolo – Endereço>/      (fotos e assinatura do morador)
 *   04_Laudos_PDF/AAAA/MM/<Protocolo – Endereço>.pdf    (Auto de Vistoria)
 *   05_Laudos_Word/AAAA/MM/<Protocolo – Endereço>.docx  (Auto de Vistoria editável)
 * Configuração: rode configurarEspelhoRede() uma vez (cria a pasta e o gatilho de 15 min).
 * ========================================================================== */
const M19REDE = { RAIZ: 'M19_VISTORIAS_REDE', PROP: 'M19_REDE_VERSOES' };

function configurarEspelhoRede() {
  m19RedeRaiz_();
  ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'm19EspelhoRede'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('m19EspelhoRede').timeBased().everyMinutes(15).create();
  m19EspelhoRede();
}

/* Refaz tudo (ignora o controle de versões) */
function espelhoRedeCompleto() { PropertiesService.getScriptProperties().deleteProperty(M19REDE.PROP); m19EspelhoRede(); }

function m19EspelhoRede() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  const inicio = Date.now();
  try {
    const cfg = m19Cfg_(), raiz = m19RedeRaiz_();
    try { m19MarcaAssinados_(cfg, raiz); } catch (e) { console.error('Assinados', e); }
    const props = PropertiesService.getScriptProperties();
    const vers = JSON.parse(props.getProperty(M19REDE.PROP) || '{}');
    const n = cfg.sh.getLastRow(); if (n < 2) return;
    const linhas = cfg.sh.getRange(2, 1, n - 1, M19.CABEC.length).getValues();
    let mudou = false, feitos = 0;
    for (let i = 0; i < linhas.length; i++) {
      if (Date.now() - inicio > 4.5 * 60 * 1000) break;             // continua na próxima execução
      const v = linhas[i], g = function (c) { return v[M19COL[c] - 1]; };
      const prot = String(v[0] || '').trim().toUpperCase();
      const sit = g('Situação');
      if (!prot || sit === 'Excluir (teste)' || sit === 'Duplicado' || !g('Registro (JSON)')) continue;
      let arq, r;
      try { arq = DriveApp.getFileById(m19Id_(g('Registro (JSON)'))); r = m19Normaliza_(JSON.parse(arq.getBlob().getDataAsString())); }
      catch (e) { console.error(prot, e); continue; }
      const versao = [r.updatedAt || '', sit, g('Auto (PDF)'), g('Revisor'), g('Data da revisão')].join('|');
      if (vers[prot] === versao) continue;
      try { m19RedeProtocolo_(raiz, r, v, sit); vers[prot] = versao; mudou = true; feitos++; }
      catch (e) { console.error('Espelho ' + prot, e); }
    }
    if (mudou || !vers.__planilha) { m19RedePlanilha_(raiz, cfg); vers.__planilha = new Date().toISOString(); }
    props.setProperty(M19REDE.PROP, JSON.stringify(vers));
    console.log('Espelho da rede: ' + feitos + ' protocolo(s) atualizado(s)');
  } finally { lock.releaseLock(); }
}

function m19RedeRaiz_() {
  const it = DriveApp.getRootFolder().getFoldersByName(M19REDE.RAIZ);
  const raiz = it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(M19REDE.RAIZ);
  ['01_Sistema', '02_Vistorias', '03_Fotografias', '04_Laudos_PDF', '05_Laudos_Word'].forEach(function (s) { m19RedeSub_(raiz, s); });
  return raiz;
}
function m19RedeSub_(pai, nome) { const it = pai.getFoldersByName(nome); return it.hasNext() ? it.next() : pai.createFolder(nome); }
function m19RedeCaminho_(raiz, sub, data) {
  const d = data instanceof Date && !isNaN(data) ? data : new Date();
  const ano = Utilities.formatDate(d, 'America/Sao_Paulo', 'yyyy'), mes = Utilities.formatDate(d, 'America/Sao_Paulo', 'MM');
  return m19RedeSub_(m19RedeSub_(m19RedeSub_(raiz, sub), ano), mes);
}
function m19RedeNome_(prot, endereco) {
  const e = String(endereco || '').replace(/[\\/:*?"<>|\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
  return prot + (e ? ' – ' + e : '');
}
/* Apaga da pasta o que começa com o protocolo (nome antigo, quando o endereço muda) */
function m19RedeLimpa_(pasta, prot, manterNome) {
  const f = pasta.getFiles(); while (f.hasNext()) { const x = f.next(); if (x.getName().indexOf(prot) === 0 && x.getName() !== manterNome) x.setTrashed(true); }
}
function m19RedePasta_(pai, prot, nome) {
  const it = pai.getFolders(); let achada = null;
  while (it.hasNext()) { const x = it.next(); if (x.getName().indexOf(prot) === 0) { if (!achada) achada = x; else x.setTrashed(true); } }
  if (achada) { if (achada.getName() !== nome) achada.setName(nome); return achada; }
  return pai.createFolder(nome);
}
function m19RedeGrava_(pasta, nome, blob, prot) {
  m19RedeLimpa_(pasta, prot, '');
  return pasta.createFile(blob.setName(nome));
}

function m19RedeProtocolo_(raiz, r, v, sit) {
  const g = function (c) { return v[M19COL[c] - 1]; };
  const prot = r.protocolo, base = m19RedeNome_(prot, r.address);
  const data = r.receivedAt ? new Date(r.receivedAt) : g('Recebido em');
  // 04 – Auto em PDF
  if (g('Auto (PDF)')) {
    const pdf = DriveApp.getFileById(m19Id_(g('Auto (PDF)'))).getBlob();
    m19RedeGrava_(m19RedeCaminho_(raiz, '04_Laudos_PDF', data), base + '.pdf', pdf, prot);
  }
  // 05 – Auto em Word
  if (g('Auto (Doc)')) {
    const id = m19Id_(g('Auto (Doc)'));
    const resp = UrlFetchApp.fetch('https://docs.google.com/document/d/' + id + '/export?format=docx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() === 200) m19RedeGrava_(m19RedeCaminho_(raiz, '05_Laudos_Word', data), base + '.docx', resp.getBlob(), prot);
  }
  // 03 – Fotos e assinatura
  const pf = m19RedePasta_(m19RedeCaminho_(raiz, '03_Fotografias', data), prot, base);
  const ja = {}; const fi = pf.getFiles(); while (fi.hasNext()) ja[fi.next().getName()] = 1;
  const ids = [];
  r.visitas.forEach(function (vi) { (vi.fotos || []).forEach(function (id) { ids.push(id); }); if (vi.assinatura && vi.assinatura.id) ids.push(vi.assinatura.id); });
  ids.forEach(function (id) {
    try { const f = DriveApp.getFileById(id); if (!ja[f.getName()]) { f.makeCopy(f.getName(), pf); ja[f.getName()] = 1; } } catch (e) { console.error('Foto ' + id, e); }
  });
  r.visitas.forEach(function (vi) {
    (vi.fotosDados || []).forEach(function (d, i) {
      const nome = prot + '_v' + vi.n + '_foto' + ('0' + (i + 1)).slice(-2) + '.jpg';
      if (!ja[nome]) { pf.createFile(Utilities.newBlob(Utilities.base64Decode(String(d).split(',')[1]), 'image/jpeg', nome)); ja[nome] = 1; }
    });
  });
  // 02 – Ficha do atendimento
  m19RedeGrava_(m19RedeCaminho_(raiz, '02_Vistorias', data), base + '.txt',
    Utilities.newBlob(m19RedeFicha_(r, v, sit), 'text/plain', base + '.txt'), prot);
}

function m19RedeFicha_(r, v, sit) {
  const g = function (c) { return v[M19COL[c] - 1]; };
  const L = [], dh = function (s) { return s ? Utilities.formatDate(new Date(s), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : ''; };
  L.push('DEFESA CIVIL DE SANTA CRUZ DO SUL – M19 – FICHA DO ATENDIMENTO');
  L.push('Protocolo: ' + r.protocolo, 'Situação: ' + sit, 'Evento: ' + (r.event || ''), 'Tipo: ' + (r.kind || ''), 'Aberto em: ' + dh(r.receivedAt));
  L.push('', 'LOCAL', 'Endereço: ' + (r.address || ''), 'Bairro/localidade: ' + (r.district || ''));
  if (r.lat != null && r.lon != null) L.push('Coordenadas: ' + r.lat + ', ' + r.lon, 'Mapa: https://maps.google.com/?q=' + r.lat + ',' + r.lon);
  if (r.coordOrigem) L.push('Origem das coordenadas: ' + r.coordOrigem);
  L.push('', 'SOLICITANTE', 'Nome: ' + (r.requester || ''), 'CPF/CNPJ: ' + (r.taxId || ''), 'Telefone: ' + (r.requestPhone || ''),
    'Relato: ' + (r.requestNarrative || ''));
  L.push('', 'MATERIAL ENTREGUE (TOTAL): ' + (m19MatTexto_(r) || 'nenhum'));
  r.visitas.forEach(function (vi) {
    L.push('', 'VISITA ' + vi.n + ' – ' + (M19.TIPOS[vi.tipo] || vi.tipo || '') + ' – ' + m19Data_(vi.date),
      'Responsável: ' + (vi.technician || '') + (vi.inspectorRole ? ' – ' + vi.inspectorRole : '') + (vi.inspectorRegistration ? ' (mat. ' + vi.inspectorRegistration + ')' : ''),
      'Situação constatada: ' + (vi.findings || ''), 'Parecer: ' + (vi.technicalOpinion || ''),
      'Material: ' + (vi.materials || []).map(function (m) { return m.item + ' ' + m.qty + ' ' + (m.unit || '') + (m.detail ? ' (' + m.detail + ')' : ''); }).join('; '),
      'Entrega: ' + (vi.deliveryStatus || ''), 'Fotos: ' + ((vi.fotos || []).length || (vi.fotosDados || []).length || 0) + (vi.semFotos ? ' – sem fotos: ' + (vi.motivoSemFotos || '') : ''),
      'Assinatura do morador: ' + (vi.assinatura ? 'colhida – ' + vi.assinatura.nome : (vi.assinaturaRecusa ? 'não colhida' : '')));
  });
  if (g('Revisor')) L.push('', 'REVISÃO', 'Revisor: ' + g('Revisor'), 'Observações: ' + (g('Observações da revisão') || ''));
  L.push('', 'Gerado pelo M19 em ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'));
  return L.join('\r\n');
}

function m19RedePlanilha_(raiz, cfg) {
  const resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + cfg.ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) { console.error('Exportar planilha: ' + resp.getResponseCode()); return; }
  const pasta = m19RedeSub_(raiz, '01_Sistema'), nome = 'M19_Controle_de_Vistorias.xlsx';
  const it = pasta.getFilesByName(nome); while (it.hasNext()) it.next().setTrashed(true);
  pasta.createFile(resp.getBlob().setName(nome));
}

/* ---------- Coluna "Assinado" ----------
 * A cópia do PC (m19_copia_rede.ps1) grava em M19_VISTORIAS_REDE/_assinados_rede.json os protocolos que têm
 * Auto assinado na pasta 06_Laudos_Assinados do servidor. Aqui a coluna "Assinado" da planilha é marcada.
 */
function marcarAssinadosM19() { const cfg = m19Cfg_(); Logger.log(m19MarcaAssinados_(cfg, m19RedeRaiz_()) + ' protocolo(s) marcado(s)'); }
function m19MarcaAssinados_(cfg, raiz) {
  const sh = cfg.sh, col = M19COL['Assinado'];
  if (sh.getRange(1, col).getValue() !== 'Assinado') {
    sh.getRange(1, col).setValue('Assinado').setFontWeight('bold').setBackground(M19.AZUL).setFontColor('#ffffff')
      .setNote('Marcado automaticamente quando o Auto assinado é salvo em M19_VISTORIAS\\06_Laudos_Assinados no servidor.');
  }
  const it = raiz.getFilesByName('_assinados_rede.json'); if (!it.hasNext()) return 0;
  let lista = {};
  try { lista = JSON.parse(it.next().getBlob().getDataAsString().replace(/^\uFEFF/, '')) || {}; } catch (e) { console.error('Ler _assinados_rede.json', e); return 0; }
  const n = sh.getLastRow(); if (n < 2) return 0;
  const prots = sh.getRange(2, 1, n - 1, 1).getValues(), atuais = sh.getRange(2, col, n - 1, 1).getValues();
  let marcados = 0;
  prots.forEach(function (x, i) {
    const p = String(x[0] || '').trim().toUpperCase(), info = lista[p];
    if (!info) return;
    const txt = 'Sim – ' + (info.data || '') + (info.arquivo ? ' – ' + info.arquivo : '');
    if (String(atuais[i][0] || '').indexOf('Sim') === 0) return;
    sh.getRange(i + 2, col).setValue(txt).setBackground('#e6f4ea').setFontColor('#14652f');
    marcados++;
  });
  return marcados;
}
