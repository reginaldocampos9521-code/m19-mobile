/** Aviso por e-mail a cada vistoria recebida (sem CPF/CNPJ, por LGPD). Altere o destinatário aqui. */
const EMAIL_AVISO = 'defesacivil@santacruz.rs.gov.br';
function avisar_(r, arq, auto) {
  const esc = v => String(v == null || v === '' ? '—' : v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  const mapa = r.lat != null ? 'https://maps.google.com/?q=' + r.lat + ',' + r.lon : (/^https:\/\//i.test(r.locationLink || '') ? r.locationLink : '');
  const linhas = [
    ['Protocolo', r.protocolo || r.id],
    ['Vistoriador', r.technician + ' – ' + r.inspectorRole + ' (matrícula ' + r.inspectorRegistration + ')'],
    ['Data da vistoria', r.date], ['Evento', r.event], ['Tipo de ocorrência', r.kind],
    ['Endereço', r.address], ['Bairro/localidade', r.district],
    ['Solicitante', r.requester], ['Telefone', r.requestPhone],
    ['Situação constatada', r.findings], ['Parecer preliminar', r.technicalOpinion],
    ['Material', (typeof m19MatTexto_ === 'function' ? m19MatTexto_(r) : '') || 'Nenhum'],
    ['Situação da entrega', r.deliveryStatus || 'Não se aplica'],
    ['Fotos', (r.photos || []).length]
  ];
  const links = [];
  if (mapa) links.push('<a href="' + esc(mapa) + '">Abrir local no mapa</a>');
  if (auto && auto.doc) links.push('<a href="' + auto.doc + '">Auto de Vistoria (editável)</a>');
  if (auto && auto.planilha) links.push('<a href="' + auto.planilha + '">Planilha de controle e revisão</a>');
  links.push('<a href="' + arq.getUrl() + '">Registro no Drive</a>');
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px">' +
    '<h2 style="color:#1f2f6b;margin:0 0 8px">Nova vistoria recebida – ' + esc(r.protocolo || '') + '</h2>' +
    '<table style="border-collapse:collapse">' + linhas.map(l =>
      '<tr><td style="padding:5px 9px;background:#edf2f6;font-weight:bold;border:1px solid #ccc">' + l[0] +
      '</td><td style="padding:5px 9px;border:1px solid #ccc">' + esc(l[1]) + '</td></tr>').join('') + '</table>' +
    '<p>' + links.join(' · ') + '</p>' +
    '<p style="font-size:12px;color:#666">Situação: pendente de revisão. Para revisar, altere a coluna "Situação" na planilha de controle; o Auto é regerado automaticamente.</p></div>';
  const opc = { htmlBody: html, name: 'M19 Mobile – Defesa Civil SCS' };
  if (auto && auto.pdf) opc.attachments = [auto.pdf.getBlob()];
  MailApp.sendEmail(EMAIL_AVISO, 'Vistoria ' + (r.protocolo || '') + ' – ' + r.kind + ' – ' + (r.district || r.address),
    'Nova vistoria recebida. Protocolo: ' + (r.protocolo || r.id), opc);
}
