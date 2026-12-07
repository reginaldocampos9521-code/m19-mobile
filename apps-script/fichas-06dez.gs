/* ============================================================================
 * VENDAVAL DE 06/12/2026 – LANÇAMENTO DAS FICHAS DE ENTREGA EM PAPEL (07/12/2026)
 * Ajusta materiais entregues, vistoriador (Rafael Ribeiro Lubarino), localização e dados
 * dos protocolos já abertos e abre os atendimentos que só existiam no papel.
 * Rodar no editor, nesta ordem (cada uma cabe no tempo de execução):
 *   fichas06DezParte1()  ->  fichas06DezParte2()  ->  fichas06DezNovos()
 * Pode rodar de novo sem duplicar: os ajustes são idempotentes e os novos são conferidos pelo endereço.
 * ========================================================================== */
const F06 = {
  LUB: { technician: 'Rafael Ribeiro Lubarino', inspectorRole: 'Técnico em construção civil', inspectorRegistration: '17965' },
  ORIGEM: 'Ficha de entrega de material em papel (vendaval 06/12/2026)',
  GEO: 'Coordenada aproximada pelo endereço (Google Maps/OpenStreetMap), sem GPS de campo'
};
function f06Lona_(n) { return { item: 'Lona plástica', qty: n, unit: 'pedaço', detail: '5 x 6 m' }; }
function f06Telha_(n, esp, det) { return { item: 'Telha de fibrocimento', qty: n, unit: 'un', detail: [esp, det].filter(Boolean).join(' – ') }; }
function f06Cumeeira_(n) { return { item: 'Cumeeira de fibrocimento', qty: n, unit: 'un', detail: '' }; }

/* mat: materiais efetivamente entregues (total do atendimento); geo: [lat, lon] só usado se o protocolo não tiver GPS */
const F06_EXISTENTES = {
  'M19-2026-0003': { mat: [f06Lona_(1), f06Telha_(8, '', '')], geo: [-29.7579091, -52.4502462] },
  'M19-2026-0004': { mat: [f06Lona_(1), f06Cumeeira_(2)], geo: [-29.7571731, -52.4510624] },
  'M19-2026-0005': { geo: [-29.761234, -52.443343] },
  'M19-2026-0007': { mat: [f06Lona_(2), f06Telha_(40, '5 mm', '2,44 m')], geo: [-29.7579695, -52.4502757] },
  'M19-2026-0008': { mat: [f06Lona_(1), f06Telha_(5, '4 mm', '')], geo: [-29.7511953, -52.44325] },
  'M19-2026-0010': { mat: [f06Lona_(1), f06Telha_(10, '5 mm', 'ficha: 05 + 05'), f06Cumeeira_(1)], geo: [-29.7567857, -52.4528633] },
  'M19-2026-0012': { mat: [f06Lona_(1)] },
  'M19-2026-0013': { mat: [f06Lona_(1)] },
  'M19-2026-0015': {},
  'M19-2026-0016': { mat: [f06Lona_(1), f06Telha_(4, '5 mm', ''), f06Cumeeira_(2)], geo: [-29.7574569, -52.4511433] },
  'M19-2026-0017': { mat: [f06Lona_(1)], geo: [-29.7603505, -52.4408566], geoObs: 'ponto médio da Rua Erva-Mate' },
  'M19-2026-0018': { mat: [f06Lona_(1)], geo: [-29.7603505, -52.4408566], geoObs: 'ponto médio da Rua Erva-Mate' },
  'M19-2026-0019': { mat: [f06Lona_(1)], geo: [-29.7603505, -52.4408566], geoObs: 'ponto médio da Rua Erva-Mate' },
  'M19-2026-0020': { mat: [f06Lona_(1)], geo: [-29.7603505, -52.4408566], geoObs: 'ponto médio da Rua Erva-Mate' },
  'M19-2026-0021': { mat: [f06Lona_(2)], geo: [-29.7574262, -52.4401273], requester: 'Fabiana Arruda da Silva' },
  'M19-2026-0022': { mat: [f06Lona_(1)], geo: [-29.7573389, -52.4404475] },
  'M19-2026-0023': { mat: [f06Lona_(1)], geo: [-29.7499212, -52.4464279] },
  'M19-2026-0024': { mat: [f06Lona_(1)], geo: [-29.7658051, -52.4444217], geoObs: 'link enviado pela solicitante',
    obsMat: 'Ficha registra também troca de telha de barro por telha cerâmica, sem quantidade.' },
  'M19-2026-0027': { mat: [f06Lona_(1)] },
  'M19-2026-0028': { mat: [f06Lona_(1)], address: 'Rua Edvino João Haeser, 505', district: 'Harmonia', requester: 'Lucas Gonçalves',
    obsMat: 'Pendente: 2 telhas e 2 cumeeiras (a quantificar após a chuva).' },
  'M19-2026-0029': { mat: [f06Telha_(5, '5 mm', '2,44 m')] }
};

function fichas06DezParte1() { f06Aplicar_(Object.keys(F06_EXISTENTES).slice(0, 10)); }
function fichas06DezParte2() { f06Aplicar_(Object.keys(F06_EXISTENTES).slice(10)); }

function f06Aplicar_(lista) {
  const cfg = m19Cfg_(), sh = cfg.sh, log = [];
  lista.forEach(function (prot) {
    try { log.push(f06Ajustar_(cfg, prot, F06_EXISTENTES[prot])); }
    catch (e) { log.push(prot + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n'));
}

function f06Ajustar_(cfg, prot, a) {
  const sh = cfg.sh;
  const row = m19Linha_(sh, prot); if (!row) return prot + ': não encontrado';
  const v = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const g = function (c) { return v[M19COL[c] - 1]; };
  const jsonArq = DriveApp.getFileById(m19Id_(g('Registro (JSON)')));
  const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
  const agora = new Date().toISOString(), feitos = [];
  r.correcoes = r.correcoes || [];
  // Vistoriador
  r.visitas.forEach(function (vi) {
    if (String(vi.technician || '').trim().toLowerCase() !== F06.LUB.technician.toLowerCase()) {
      r.correcoes.push({ campo: 'technician (visita ' + vi.n + ')', de: vi.technician || '', para: F06.LUB.technician, em: agora });
      feitos.push('vistoriador v' + vi.n);
    }
    vi.technician = F06.LUB.technician; vi.inspectorRole = F06.LUB.inspectorRole; vi.inspectorRegistration = F06.LUB.inspectorRegistration;
  });
  // Materiais entregues (total do atendimento, lançado na visita 1)
  if (a.mat) {
    const antes = m19MatTexto_(r), antesJ = JSON.stringify(r.visitas.map(function (vi) { return vi.materials || []; }));
    r.visitas.forEach(function (vi, k) { vi.materials = k === 0 ? a.mat.map(function (m) { return Object.assign({}, m); }) : []; });
    r.visitas[0].deliveryStatus = 'Entregue no ato';
    r.visitas.slice(1).forEach(function (vi) { if (vi.deliveryStatus === 'A entregar') vi.deliveryStatus = 'Não se aplica'; });
    if (JSON.stringify(r.visitas.map(function (vi) { return vi.materials || []; })) !== antesJ) { r.correcoes.push({ campo: 'materiais', de: antes, para: m19MatTexto_(r), em: agora, origem: F06.ORIGEM }); feitos.push('material'); }
  }
  if (a.obsMat) {
    const v1 = r.visitas[0];
    if (String(v1.technicalOpinion || '').indexOf(a.obsMat) < 0) { v1.technicalOpinion = [v1.technicalOpinion, a.obsMat].filter(Boolean).join(' '); feitos.push('observação'); }
  }
  // Localização: só preenche quando não há GPS (ou quando forceGeo)
  if (a.geo && (a.forceGeo ? (r.lat !== a.geo[0] || r.lon !== a.geo[1]) : (r.lat == null || r.lon == null))) {
    r.lat = a.geo[0]; r.lon = a.geo[1];
    r.coordOrigem = F06.GEO + (a.geoObs ? ' (' + a.geoObs + ')' : '');
    r.correcoes.push({ campo: 'coordenadas', de: '', para: a.geo.join(','), em: agora, origem: r.coordOrigem });
    feitos.push('coordenadas');
  }
  // Endereço, bairro, solicitante
  ['address', 'district', 'requester'].forEach(function (k) {
    if (a[k] && String(r[k] || '').trim() !== a[k]) {
      r.correcoes.push({ campo: k, de: r[k] || '', para: a[k], em: agora, origem: F06.ORIGEM });
      r[k] = a[k]; feitos.push(k);
    }
  });
  if (!feitos.length) return prot + ': já estava conforme a ficha';
  r.updatedAt = agora;
  jsonArq.setContent(JSON.stringify(r));
  // Aba Entregas: refaz as linhas do protocolo
  if (cfg.en) {
    if (cfg.en.getLastRow() > 1) {
      const pe = cfg.en.getRange(2, 1, cfg.en.getLastRow() - 1, 1).getValues();
      for (let i = pe.length - 1; i >= 0; i--) if (String(pe[i][0]).trim().toUpperCase() === prot) cfg.en.deleteRow(i + 2);
    }
    r.visitas.forEach(function (vi) {
      (vi.materials || []).forEach(function (m) {
        cfg.en.appendRow([prot, vi.n, m19DataObj_(vi.date), vi.technician, m.item, m.qty, m.unit || '', m.detail || '', vi.deliveryStatus, r.district || '', r.event || '']);
      });
    });
  }
  // Planilha Controle
  const set = function (c, val) { sh.getRange(row, M19COL[c]).setValue(val); };
  set('Vistoriador', F06.LUB.technician); set('Material', m19MatTexto_(r));
  set('Situação da entrega', r.visitas[r.visitas.length - 1].deliveryStatus || 'Não se aplica');
  set('Endereço', r.address); set('Bairro/localidade', r.district); set('Solicitante', r.requester || '');
  // Auto e PDF, sem e-mail
  if (g('Auto (Doc)')) {
    DriveApp.getFileById(m19Id_(g('Auto (Doc)'))).setName('Auto de Vistoria ' + prot + ' – ' + r.address);
    atualizarAuto_(sh, row, true);
  }
  return prot + ': ' + feitos.join(', ');
}

/* Atendimentos que só existiam na ficha de papel */
const F06_NOVOS = [
  { address: 'Rua São Filipe, 95', district: 'Dona Carlota – Loteamento Beckenkamp', requester: 'João Marcelo Barros dos Santos',
    date: '2026-12-06', geo: [-29.7575636, -52.4512516], mat: [f06Lona_(1), f06Telha_(2, '5 mm', '2,44 m')], entrega: 'Entregue no ato' },
  { address: 'Rua São Tiago, 248', district: 'Dona Carlota – Loteamento Beckenkamp', requester: 'Marli Borges',
    date: '2026-12-06', geo: [-29.7567752, -52.4529091], mat: [f06Telha_(10, '5 mm', '')], entrega: 'Entregue no ato' },
  { address: 'Rua São Filipe, 304', district: 'Dona Carlota – Loteamento Beckenkamp', requester: 'Lisane Morimal Fobrich',
    date: '2026-12-07', geo: [-29.7570886, -52.4533662], mat: [f06Telha_(5, '4 mm', '')], entrega: 'Entregue no ato',
    obs: 'Entrega feita pelo servidor Kolling (mat. 14393).' },
  { address: 'Rua São Filipe, 352 (fundos)', district: 'Dona Carlota – Loteamento Beckenkamp', requester: 'Gilberto Rocha',
    date: '2026-12-07', geo: [-29.7570761, -52.4538719], mat: [], entrega: 'A entregar',
    obs: 'Telhas de 4 mm a entregar depois (quantidade não informada na ficha). Ficha sem assinatura do morador.' },
  { address: 'Rua Primavera, 486', district: 'Viver Bem', requester: 'Lenis da Silva Machado',
    date: '2026-12-07', geo: [-29.759941, -52.4400215], mat: [f06Lona_(1)], entrega: 'Entregue no ato',
    obs: 'Ficha registra também telha cerâmica, sem quantidade. Entrega feita pelo servidor Kolling (mat. 14393).' }
];

function fichas06DezNovos() {
  const cfg = m19Cfg_(), log = [];
  const n = cfg.sh.getLastRow();
  const ends = n > 1 ? cfg.sh.getRange(2, M19COL['Endereço'], n - 1, 1).getValues().map(function (x) { return f06Norm_(x[0]); }) : [];
  F06_NOVOS.forEach(function (o) {
    if (ends.indexOf(f06Norm_(o.address)) >= 0) { log.push(o.address + ': já existe, não criado'); return; }
    const reg = { id: Utilities.getUuid(), technician: F06.LUB.technician, inspectorRole: F06.LUB.inspectorRole,
      inspectorRegistration: F06.LUB.inspectorRegistration, date: o.date, event: 'Vendaval – 06/12/2026', kind: 'Vendaval',
      address: o.address, district: o.district, requestDate: '', requester: o.requester, taxId: '', requestPhone: '',
      locationLink: '', requestNarrative: 'Atendimento registrado a partir da ficha de entrega de material em papel.',
      findings: 'Danos na cobertura causados pelo vendaval de 06/12/2026.', technicalOpinion: o.obs || '',
      materials: o.mat, deliveryStatus: o.entrega, photos: [], lat: o.geo[0], lon: o.geo[1] };
    const dados = { recordType: 'primeiro', semFotos: 'sim', motivoSemFotos: 'Registro feito a partir da ficha de entrega em papel', concluido: '' };
    try {
      const res = m19Receber_(reg, dados);
      const prot = String(res).split(' ')[0];
      // origem das coordenadas
      const row = m19Linha_(cfg.sh, prot);
      if (row) {
        const arq = DriveApp.getFileById(m19Id_(cfg.sh.getRange(row, M19COL['Registro (JSON)']).getValue()));
        const r = JSON.parse(arq.getBlob().getDataAsString()); r.coordOrigem = F06.GEO; arq.setContent(JSON.stringify(r));
      }
      log.push(o.address + ': ' + res);
    } catch (e) { log.push(o.address + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n'));
}
function f06Norm_(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, ''); }

/* Ajuste de 07/12/2026, conforme o coordenador: 0024 é o nº 52; hotel recebeu 3 lonas 5 x 6; nomes das fichas */
const F06_AJUSTE2 = {
  'M19-2026-0024': { address: 'Rua das Oliveiras, 52', geo: [-29.7660197, -52.4442593], forceGeo: true,
    geoObs: 'endereço nº 52 confirmado pelo coordenador' },
  'M19-2026-0015': { mat: [f06Lona_(3)] },
  'M19-2026-0003': { requester: 'Bruno Franke' },
  'M19-2026-0004': { requester: 'Elias da Rosa' }
};
function fichas06DezAjuste2() {
  const cfg = m19Cfg_(), log = [];
  Object.keys(F06_AJUSTE2).forEach(function (prot) {
    try { log.push(f06Ajustar_(cfg, prot, F06_AJUSTE2[prot])); } catch (e) { log.push(prot + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n'));
}

/* 07/12/2026: Leci (0027) recebeu 10 telhas, conforme o coordenador */
function fichas06DezAjuste3() {
  const cfg = m19Cfg_();
  Logger.log(f06Ajustar_(cfg, 'M19-2026-0027', { mat: [f06Lona_(1), f06Telha_(10, '', '')] }));
}

/* 07/12/2026: telhas sem espessura (0003 e 0027) eram de 5 mm, conforme o coordenador */
function fichas06DezAjuste4() {
  const cfg = m19Cfg_();
  Logger.log(f06Ajustar_(cfg, 'M19-2026-0003', { mat: [f06Lona_(1), f06Telha_(8, '5 mm', '')] }));
  Logger.log(f06Ajustar_(cfg, 'M19-2026-0027', { mat: [f06Lona_(1), f06Telha_(10, '5 mm', '')] }));
}
