
/* Copia as fotos escolhidas para o Relatório Fotográfico do S2ID (2 por situação), reduzidas a 1600 px,
 * para a pasta M19_VISTORIAS_REDE/S2ID/Fotos S2ID, e dá acesso de leitura à conta pessoal do Coordenador. */
const S2F = [
  ['S01', 'M19-2026-0007', '13VB3BgaRCPEEna34ARq464f_GKqp1Ti2', '1Bu0_GKezuGzd6PxXhQmxOdK9k8wigeXj'],
  ['S02', 'M19-2026-0016', '1zZOC8AYwoA6wSrS4Vby8aDbdfXFEM8g4', '1YCLrq7TARuAyYdk3WwTgAZWbqV0MH1L6'],
  ['S03', 'M19-2026-0015', '16IoVfOJbZzTAGdmujCuf4dDB_gu1e7F5', '1v6sfGccLDJYX6bdDTcV5da3nJLOvBiqE'],
  ['S04', 'M19-2026-0015', '1NacrV5R_qJ4bCe2TVXpXtNbyIKU5Tko-', '1eP91aDlGKz_ScU0BChUob5Ul_H0wzvdv'],
  ['S05', 'M19-2026-0013', '1OtEn0QXCgRDSb69AiHwFBStnSoS356os', '1yb1V8sQ7L61Ur4e2xktxgGoyDHZHPICP'],
  ['S06', 'M19-2026-0008', '1TPN_PxPl4xv9JTHlBFzQ8fJpKzZUUO9v', '1Sq7XVaUW2v7jC2pM-nsObjX_3qftm-xH'],
  ['S07', 'M19-2026-0004', '1d145HfaWJUETOmUmCBwYnrX6hMgoBqNp', '1iRfK9rEuJwAVsch6G4aTGPWl_3CoJ4rx'],
  ['S08', 'M19-2026-0020', '1sv4XNqDqK3qBlZ5dNaG2Bf5ccHPmJhGc', '1bgu7aZ4W7WfYDBZaKv4Da7NHZHPNnXE-'],
  ['S09', 'M19-2026-0031', '1sXRpXhugSWn3Jiev6F1JUwRdo_tu0vdF', '1SZ_5VFBpsaWtX3sDa6isOtcQ0exCAjwo'],
  ['S10', 'M19-2026-0028', '14kiR-Ijc1kfW-aV3muCJ_D2FEdmEJk9C', '1l0xhd5octE3HXHRknPj6KKt_ejKXbEU6']
];
function prepararFotosS2ID() {
  const token = ScriptApp.getOAuthToken(), log = [];
  const raiz = DriveApp.getFoldersByName('M19_VISTORIAS_REDE').next();
  const s2 = raiz.getFoldersByName('S2ID').next();
  const it = s2.getFoldersByName('Fotos S2ID'), pasta = it.hasNext() ? it.next() : s2.createFolder('Fotos S2ID');
  const fs = pasta.getFiles(); while (fs.hasNext()) fs.next().setTrashed(true);
  S2F.forEach(function (s) {
    [s[2], s[3]].forEach(function (id, k) {
      const resp = UrlFetchApp.fetch('https://drive.google.com/thumbnail?id=' + id + '&sz=w1600', { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      const blob = resp.getResponseCode() === 200 ? resp.getBlob() : DriveApp.getFileById(id).getBlob();
      const f = pasta.createFile(blob.setName(s[0] + (k ? 'b' : 'a') + '_' + s[1] + '.jpg'));
      log.push(f.getName() + '|' + f.getId() + '|' + Math.round(f.getSize() / 1024) + 'KB');
    });
  });
  try { s2.addViewer('reginaldocampos9521@gmail.com'); } catch (e) { log.push('compartilhar: ' + e.message); }
  const pdf = s2.getFilesByName('Relatório Fotográfico – Vendaval 06-12-2026 – Santa Cruz do Sul.pdf');
  if (pdf.hasNext()) { const p = pdf.next(); log.push('PDF|' + p.getId() + '|' + Math.round(p.getSize() / 1024) + 'KB'); }
  Logger.log(log.join('\n'));
}
