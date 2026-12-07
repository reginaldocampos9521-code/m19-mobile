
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
