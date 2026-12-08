
/* 07/12/2026: atendimento da Paula (Rua Alfazema, 439, Viver Bem) pela ficha de entrega em papel e foto do Lubarino às 21h06 */
function novaPaula07Dez() {
  const cfg = m19Cfg_(), n = cfg.sh.getLastRow();
  const ends = cfg.sh.getRange(2, M19COL['Endereço'], n - 1, 1).getValues().map(function (x) { return f06Norm_(x[0]); });
  if (ends.indexOf(f06Norm_('Rua Alfazema, 439')) >= 0) { Logger.log('já existe'); return; }
  const reg = { id: Utilities.getUuid(), technician: F06.LUB.technician, inspectorRole: F06.LUB.inspectorRole,
    inspectorRegistration: F06.LUB.inspectorRegistration, date: '2026-12-07', event: 'Vendaval – 06/12/2026', kind: 'Vendaval',
    address: 'Rua Alfazema, 439', district: 'Viver Bem', requestDate: '2026-12-07', requester: 'Paula Carolina Linhberger',
    taxId: '', requestPhone: '51 99606-1514', locationLink: '',
    requestNarrative: 'Moradora pediu lona pelo WhatsApp da Defesa Civil para proteger a cobertura danificada pelo vendaval.',
    findings: 'Danos na cobertura causados pelo vendaval de 06/12/2026.',
    technicalOpinion: 'Entregue 1 lona de 5 x 6 m para proteção provisória da cobertura. Ficha de entrega assinada pela moradora.',
    materials: [f06Lona_(1)], deliveryStatus: 'Entregue no ato',
    photos: [{ data: 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById('1TOHT2BK_vNwBv4MAuOoMKnAkVqTUYbtR').getBlob().getBytes()), name: 'fachada_21h06.jpg' }], lat: -29.7596558, lon: -52.4422483 };
  const dados = { recordType: 'primeiro', semFotos: '', motivoSemFotos: '', concluido: '' };
  Logger.log(m19Receber_(reg, dados));
}
