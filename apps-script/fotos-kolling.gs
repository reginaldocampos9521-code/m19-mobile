
/* ---------- Fotos do Kolling (pasta KOLLING): GPS de cada foto e protocolo mais próximo ---------- */
function m19ExifGps_(bytes) {
  const b = bytes, u8 = function (i) { return b[i] & 255; };
  if (u8(0) !== 0xFF || u8(1) !== 0xD8) return null;
  let p = 2;
  while (p < b.length - 4) {
    if (u8(p) !== 0xFF) return null;
    const mk = u8(p + 1), len = u8(p + 2) * 256 + u8(p + 3);
    if (mk === 0xE1 && String.fromCharCode(u8(p + 4), u8(p + 5), u8(p + 6), u8(p + 7)) === 'Exif') {
      const t = p + 10, le = u8(t) === 0x49;
      const r16 = function (o) { return le ? u8(t + o) + u8(t + o + 1) * 256 : u8(t + o) * 256 + u8(t + o + 1); };
      const r32 = function (o) { return le ? (u8(t + o) + u8(t + o + 1) * 256 + u8(t + o + 2) * 65536 + u8(t + o + 3) * 16777216)
        : (u8(t + o) * 16777216 + u8(t + o + 1) * 65536 + u8(t + o + 2) * 256 + u8(t + o + 3)); };
      const ifd = function (o) { const n = r16(o), m = {}; for (let i = 0; i < n; i++) { const e = o + 2 + i * 12; m[r16(e)] = { tipo: r16(e + 2), n: r32(e + 4), v: e + 8 }; } return m; };
      const str = function (x) { const o = x.n > 4 ? r32(x.v) : x.v; let s = ''; for (let i = 0; i < x.n - 1; i++) s += String.fromCharCode(u8(t + o + i)); return s; };
      const rat = function (x) { const o = r32(x.v), a = []; for (let i = 0; i < 3; i++) a.push(r32(o + i * 8) / r32(o + i * 8 + 4)); return a[0] + a[1] / 60 + a[2] / 3600; };
      const d0 = ifd(r32(4)), out = { data: d0[306] ? str(d0[306]) : '', autor: d0[270] ? str(d0[270]) : '' };
      if (d0[34853]) {
        const g = ifd(r32(d0[34853].v));
        if (g[2] && g[4]) { out.lat = rat(g[2]) * (str(g[1]) === 'S' ? -1 : 1); out.lon = rat(g[4]) * (str(g[3]) === 'W' ? -1 : 1); }
      }
      return out;
    }
    p += 2 + len;
  }
  return null;
}
function fotosKollingGps() {
  const cfg = m19Cfg_(), sh = cfg.sh, n = sh.getLastRow();
  const v = sh.getRange(2, 1, n - 1, M19.CABEC.length).getValues(), prots = [];
  v.forEach(function (l) {
    const s = l[M19COL['Situação'] - 1];
    if (!l[M19COL['Registro (JSON)'] - 1] || s === 'Duplicado' || s === 'Excluir (teste)') return;
    try {
      const r = JSON.parse(DriveApp.getFileById(m19Id_(l[M19COL['Registro (JSON)'] - 1])).getBlob().getDataAsString());
      if (r.lat != null) prots.push({ p: l[0], lat: +r.lat, lon: +r.lon, end: l[M19COL['Endereço'] - 1] });
    } catch (e) {}
  });
  const dist = function (a, b, c, d) { const R = 6371000, k = Math.PI / 180, x = (d - b) * k * Math.cos((a + c) / 2 * k), y = (c - a) * k; return Math.round(R * Math.sqrt(x * x + y * y)); };
  const it = DriveApp.getFolderById('1NIffSDtuzpncCW7tdQV2yqmDnqtGc0MH').getFiles(), linhas = [];
  while (it.hasNext()) {
    const f = it.next();
    let g = null; try { g = m19ExifGps_(f.getBlob().getBytes().slice(0, 131072)); } catch (e) {}
    let best = null;
    if (g && g.lat != null) prots.forEach(function (q) { const d = dist(g.lat, g.lon, q.lat, q.lon); if (!best || d < best.d) best = { p: q.p, d: d, end: q.end }; });
    linhas.push([f.getName(), f.getId(), g ? g.data : '', g && g.lat != null ? g.lat.toFixed(6) : '', g && g.lon != null ? g.lon.toFixed(6) : '',
      best ? best.p : '', best ? best.d : '', best ? best.end : ''].join('\t'));
  }
  linhas.sort();
  const gr = {}, sem = [], vistos = {};
  linhas.forEach(function (l) { const c = l.split('\t'); if (vistos[c[0]]) return; vistos[c[0]] = 1;
    if (c[5] && +c[6] <= 60) { const k = c[5]; gr[k] = gr[k] || { n: 0, ini: c[2], fim: c[2], dmax: 0 }; gr[k].n++; gr[k].fim = c[2]; gr[k].dmax = Math.max(gr[k].dmax, +c[6]); }
    else sem.push(c[0] + ' ' + c[2] + ' ' + c[3] + ',' + c[4] + ' (perto de ' + c[5] + ' a ' + c[6] + ' m)'); });
  Logger.log('RESUMO ' + Object.keys(vistos).length + ' fotos unicas\n' + Object.keys(gr).sort().map(function (k) { return k + ': ' + gr[k].n + ' fotos, ' + gr[k].ini + ' a ' + gr[k].fim + ', ate ' + gr[k].dmax + ' m'; }).join('\n') + '\nSEM PROTOCOLO (>60 m):\n' + sem.join('\n'));
  return;
  Logger.log('PROTOCOLOS\n' + prots.map(function (q) { return q.p + '\t' + q.lat + '\t' + q.lon + '\t' + q.end; }).join('\n'));
  Logger.log('FOTOS ' + linhas.length + '\n' + linhas.join('\n'));
}

/* Junta aos protocolos as fotos do Kolling tiradas a até 60 m do endereço (cópia reduzida a 1600 px na pasta de fotos do
 * protocolo, na última visita) e refaz o Auto sem e-mail. Pode rodar de novo: pula as fotos já juntadas. */
function anexarFotosKolling() {
  const t0 = Date.now(), cfg = m19Cfg_(), sh = cfg.sh, n = sh.getLastRow();
  const v = sh.getRange(2, 1, n - 1, M19.CABEC.length).getValues(), prots = [];
  v.forEach(function (l) {
    const s = l[M19COL['Situação'] - 1];
    if (!l[M19COL['Registro (JSON)'] - 1] || s === 'Duplicado' || s === 'Excluir (teste)') return;
    try {
      const r = JSON.parse(DriveApp.getFileById(m19Id_(l[M19COL['Registro (JSON)'] - 1])).getBlob().getDataAsString());
      if (r.lat != null) prots.push({ p: l[0], lat: +r.lat, lon: +r.lon });
    } catch (e) {}
  });
  const dist = function (a, b, c, d) { const R = 6371000, k = Math.PI / 180, x = (d - b) * k * Math.cos((a + c) / 2 * k), y = (c - a) * k; return Math.round(R * Math.sqrt(x * x + y * y)); };
  const it = DriveApp.getFolderById('1NIffSDtuzpncCW7tdQV2yqmDnqtGc0MH').getFiles(), por = {}, vistos = {};
  while (it.hasNext()) {
    const f = it.next(), nome = f.getName();
    if (vistos[nome]) continue; vistos[nome] = 1;
    let g = null; try { g = m19ExifGps_(f.getBlob().getBytes().slice(0, 131072)); } catch (e) {}
    if (!g || g.lat == null) continue;
    let best = null;
    prots.forEach(function (q) { const d = dist(g.lat, g.lon, q.lat, q.lon); if (!best || d < best.d) best = { p: q.p, d: d }; });
    if (best && best.d <= 60) (por[best.p] = por[best.p] || []).push({ id: f.getId(), nome: nome, data: g.data, lat: g.lat, lon: g.lon });
  }
  const log = [], token = ScriptApp.getOAuthToken();
  Object.keys(por).sort().forEach(function (prot) {
    if (Date.now() - t0 > 270000) { log.push(prot + ': ficou para a próxima execução'); return; }
    try {
      const row = m19Linha_(sh, prot); if (!row) { log.push(prot + ': linha não encontrada'); return; }
      const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
      const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
      const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
      r.fotosKolling = r.fotosKolling || [];
      const novas = por[prot].filter(function (x) { return r.fotosKolling.indexOf(x.nome) < 0; }).sort(function (a, b) { return a.nome < b.nome ? -1 : 1; });
      if (!novas.length) { log.push(prot + ': nada novo'); return; }
      const pasta = m19PastaFotos_(cfg, prot), vis = r.visitas[r.visitas.length - 1];
      vis.fotos = vis.fotos || [];
      novas.forEach(function (x) {
        let blob;
        try {
          const resp = UrlFetchApp.fetch('https://drive.google.com/thumbnail?id=' + x.id + '&sz=w1600', { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
          if (resp.getResponseCode() === 200 && /image/.test(resp.getHeaders()['Content-Type'] || '')) blob = resp.getBlob();
        } catch (e) {}
        if (!blob) blob = DriveApp.getFileById(x.id).getBlob();
        blob.setName(prot + ' – Kolling – ' + x.nome);
        vis.fotos.push(pasta.createFile(blob).getId());
        r.fotosKolling.push(x.nome);
      });
      vis.semFotos = false; vis.motivoSemFotos = '';
      r.correcoes = r.correcoes || [];
      r.correcoes.push({ campo: 'fotos', de: '', para: novas.length + ' foto(s) do Guarda Municipal Kolling (GPS a até 60 m do endereço)', em: new Date().toISOString(), origem: 'Pasta KOLLING no Drive' });
      r.updatedAt = new Date().toISOString();
      jsonArq.setContent(JSON.stringify(r));
      atualizarAuto_(sh, row, true);
      log.push(prot + ': +' + novas.length + ' fotos');
    } catch (e) { log.push(prot + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n'));
}

/* Fotos da Rua Erva Mate (07/12, 14h45–14h56): o endereço está carimbado nas próprias fotos.
 * 392 → 0019 (nº 400 na ficha), 360 → 0017 (nº 352), 68 → 0020 (conta de luz da Rua Erva Mate, 68).
 * Junta as fotos e troca a coordenada aproximada (meio da rua) pela média do GPS das fotos. */
function anexarFotosKollingErvaMate() {
  const mapa = {
    'M19-2026-0019': ['TimePhoto_20261207_144542.jpg'],
    'M19-2026-0017': ['TimePhoto_20261207_144715.jpg', 'TimePhoto_20261207_144721.jpg', 'TimePhoto_20261207_144751.jpg'],
    'M19-2026-0020': ['TimePhoto_20261207_145137.jpg', 'TimePhoto_20261207_145221.jpg', 'TimePhoto_20261207_145311.jpg', 'TimePhoto_20261207_145328.jpg', 'TimePhoto_20261207_145605.jpg']
  };
  const cfg = m19Cfg_(), sh = cfg.sh, token = ScriptApp.getOAuthToken(), log = [], arq = {};
  const it = DriveApp.getFolderById('1NIffSDtuzpncCW7tdQV2yqmDnqtGc0MH').getFiles();
  while (it.hasNext()) { const f = it.next(); if (!arq[f.getName()]) arq[f.getName()] = f; }
  Object.keys(mapa).forEach(function (prot) {
    try {
      const row = m19Linha_(sh, prot); if (!row) { log.push(prot + ': linha não encontrada'); return; }
      const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
      const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
      const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
      r.fotosKolling = r.fotosKolling || []; r.correcoes = r.correcoes || [];
      const pasta = m19PastaFotos_(cfg, prot), vis = r.visitas[r.visitas.length - 1], agora = new Date().toISOString();
      vis.fotos = vis.fotos || [];
      let sLat = 0, sLon = 0, k = 0, n = 0;
      mapa[prot].forEach(function (nome) {
        const f = arq[nome]; if (!f) { log.push(prot + ': ' + nome + ' não achada'); return; }
        const g = m19ExifGps_(f.getBlob().getBytes().slice(0, 131072));
        if (g && g.lat != null) { sLat += g.lat; sLon += g.lon; k++; }
        if (r.fotosKolling.indexOf(nome) >= 0) return;
        let blob;
        try {
          const resp = UrlFetchApp.fetch('https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w1600', { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
          if (resp.getResponseCode() === 200 && /image/.test(resp.getHeaders()['Content-Type'] || '')) blob = resp.getBlob();
        } catch (e) {}
        if (!blob) blob = f.getBlob();
        blob.setName(prot + ' – Kolling – ' + nome);
        vis.fotos.push(pasta.createFile(blob).getId()); r.fotosKolling.push(nome); n++;
      });
      if (n) { vis.semFotos = false; vis.motivoSemFotos = '';
        r.correcoes.push({ campo: 'fotos', de: '', para: n + ' foto(s) do Guarda Municipal Kolling (endereço carimbado na foto)', em: agora, origem: 'Pasta KOLLING no Drive' }); }
      if (k) {
        const lat = +(sLat / k).toFixed(7), lon = +(sLon / k).toFixed(7);
        if (r.lat !== lat || r.lon !== lon) {
          r.correcoes.push({ campo: 'coordenadas', de: r.lat + ', ' + r.lon, para: lat + ', ' + lon, em: agora, origem: 'GPS das fotos do Guarda Municipal Kolling' });
          r.lat = lat; r.lon = lon; r.locationLink = 'https://maps.google.com/?q=' + lat + ',' + lon;
          r.visitas.forEach(function (vi) { vi.lat = lat; vi.lon = lon; vi.locationLink = r.locationLink; });
        }
      }
      r.updatedAt = agora;
      jsonArq.setContent(JSON.stringify(r));
      atualizarAuto_(sh, row, true);
      log.push(prot + ': +' + n + ' fotos, coordenada ' + r.lat + ', ' + r.lon);
    } catch (e) { log.push(prot + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n'));
}

/* Vendaval de 06/12/2026: solicitante da 0020 (Rua Erva Mate, 68) informado em 07/12 */
function solicitante0020() {
  const cfg = m19Cfg_(), row = m19Linha_(cfg.sh, 'M19-2026-0020');
  cfg.sh.getRange(row, M19COL['Solicitante']).setValue('Marília Moreira da Rosa');
  sincronizarProtocoloM19('M19-2026-0020');
}

/* 0020: tira do Auto as fotos de documentos pessoais (conta de luz e CNH) */
function tirarDocumentos0020() {
  const tirar = ['TimePhoto_20261207_145311.jpg', 'TimePhoto_20261207_145328.jpg'], log = [];
  const cfg = m19Cfg_(), sh = cfg.sh, row = m19Linha_(sh, 'M19-2026-0020');
  const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
  const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
  let n = 0;
  r.visitas.forEach(function (vi) {
    vi.fotos = (vi.fotos || []).filter(function (id) {
      try { const f = DriveApp.getFileById(id), nm = f.getName();
        if (tirar.some(function (t) { return nm.indexOf(t) >= 0; })) { f.setTrashed(true); n++; return false; } } catch (e) {}
      return true; });
  });
  tirar.forEach(function (t) { const it = DriveApp.searchFiles("title contains '" + t.replace('.jpg', '') + "' and trashed = false");
    while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf('M19-2026-0020') >= 0) { f.setTrashed(true); log.push('lixeira: ' + f.getName()); } } });
  r.correcoes = r.correcoes || [];
  r.correcoes.push({ campo: 'fotos', de: '', para: 'retiradas ' + n + ' fotos de documentos pessoais (conta de luz e CNH)', em: new Date().toISOString(), origem: 'Pedido do Coordenador' });
  r.updatedAt = new Date().toISOString();
  jsonArq.setContent(JSON.stringify(r));
  atualizarAuto_(sh, row, true);
  Logger.log('retiradas do registro: ' + n + '\n' + log.join('\n'));
}

/* 0033: na vistoria não foram constatados danos nas telhas; sem entrega de material (informado pelo Coordenador em 07/12) */
function semDanos0033() {
  const cfg = m19Cfg_(), sh = cfg.sh, row = m19Linha_(sh, 'M19-2026-0033');
  const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
  const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
  const v = r.visitas[0], agora = new Date().toISOString();
  r.correcoes = r.correcoes || [];
  r.correcoes.push({ campo: 'constatação', de: v.findings + ' / ' + v.technicalOpinion + ' / ' + v.deliveryStatus, para: 'sem danos nas telhas; sem material', em: agora, origem: 'Informado pelo Coordenador em 07/12/2026' });
  v.findings = 'Não foram constatados danos nas telhas da cobertura.';
  v.technicalOpinion = 'Não houve necessidade de entrega de material. Ficha em papel sem assinatura do morador.';
  v.materials = []; v.deliveryStatus = 'Não se aplica';
  r.materials = []; r.deliveryStatus = 'Não se aplica'; r.updatedAt = agora;
  jsonArq.setContent(JSON.stringify(r));
  sh.getRange(row, M19COL['Material']).setValue('');
  sh.getRange(row, M19COL['Situação da entrega']).setValue('Não se aplica');
  sh.getRange(row, M19COL['Situação']).setValue('Concluído');
  atualizarAuto_(sh, row, true);
  Logger.log('0033 concluído sem danos');
}

/* 0028: entregues 6 telhas e 3 cumeeiras (informado pelo Coordenador em 07/12); tira a pendência */
function entrega0028() {
  const cfg = m19Cfg_(), sh = cfg.sh, row = m19Linha_(sh, 'M19-2026-0028');
  const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
  const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
  r.visitas.forEach(function (vi) { vi.technicalOpinion = String(vi.technicalOpinion || '').replace(/\s*Pendente: 2 telhas e 2 cumeeiras \(a quantificar após a chuva\)\./, '').trim(); });
  jsonArq.setContent(JSON.stringify(r));
  Logger.log(f06Ajustar_(cfg, 'M19-2026-0028', { mat: [f06Lona_(1), f06Telha_(6, '5 mm', ''), f06Cumeeira_(3)],
    obsMat: 'Telhas e cumeeiras entregues após a vistoria (6 telhas e 3 cumeeiras).' }));
}

/* 0033: viatura voltou em 08/12 e foram entregues 30 telhas de fibrocimento de 4 mm (informado pelo Coordenador em 08/12) */
function entrega0033() {
  const cfg = m19Cfg_(), sh = cfg.sh, row = m19Linha_(sh, 'M19-2026-0033');
  const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
  const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
  const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
  const v = r.visitas[0], agora = new Date().toISOString();
  r.correcoes = r.correcoes || [];
  r.correcoes.push({ campo: 'constatação', de: v.findings + ' / ' + v.technicalOpinion, para: 'retorno em 08/12 com entrega de 30 telhas de 4 mm', em: agora, origem: 'Informado pelo Coordenador em 08/12/2026' });
  v.findings = 'Na vistoria de 07/12/2026 não foram constatados danos nas telhas. Em 08/12/2026 a equipe retornou ao local com viatura e constatou necessidade de reposição de telhas da cobertura.';
  v.technicalOpinion = 'Entregues em 08/12/2026 30 telhas de fibrocimento de 4 mm para recomposição da cobertura.';
  jsonArq.setContent(JSON.stringify(r));
  Logger.log(f06Ajustar_(cfg, 'M19-2026-0033', { mat: [f06Telha_(30, '4 mm', '')],
    obsMat: 'Telhas entregues em 08/12/2026, no retorno da viatura (30 telhas de 4 mm).' }));
  sh.getRange(row, M19COL['Situação da entrega']).setValue('Entregue no ato');
  atualizarAuto_(sh, row, true);
  Logger.log('Material: ' + sh.getRange(row, M19COL['Material']).getValue() + ' | Situação: ' + sh.getRange(row, M19COL['Situação']).getValue());
}
