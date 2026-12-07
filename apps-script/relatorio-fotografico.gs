
/* ---------- Relatório fotográfico para o S2ID (vendaval 06/12/2026) ----------
 * Fotos escolhidas na análise de 07/12/2026, com legenda, data, autor e coordenada do imóvel.
 * Gera um Google Doc e o PDF na pasta M19_VISTORIAS_REDE/S2ID (sincronizada no PC). */
const RF06 = [["M19-2026-0004", "1d145HfaWJUETOmUmCBwYnrX6hMgoBqNp", "06/12/2026 17:46", "Guarda Municipal – GM Kolling", "Atendimento da equipe na residência no dia do evento, ainda sob chuva."], ["M19-2026-0004", "1iRfK9rEuJwAVsch6G4aTGPWl_3CoJ4rx", "07/12/2026 14:13", "Guarda Municipal – GM Kolling", "Área coberta da residência com fragmentos de telhas de fibrocimento no pátio."], ["M19-2026-0007", "13VB3BgaRCPEEna34ARq464f_GKqp1Ti2", "06/12/2026 17:06", "Defesa Civil – Téc. Lubarino", "Vista interna: telhas de fibrocimento arrancadas pelo vento, com o madeiramento exposto."], ["M19-2026-0007", "1dpRL5DQRtobkDSFMil74MzhU3fGRf2pz", "06/12/2026 17:06", "Defesa Civil – Téc. Lubarino", "Ambiente interno sem cobertura, com a estrutura de madeira à mostra."], ["M19-2026-0007", "1Bu0_GKezuGzd6PxXhQmxOdK9k8wigeXj", "06/12/2026 17:19", "Defesa Civil – Téc. Lubarino", "Abertura na cobertura vista de dentro da residência."], ["M19-2026-0008", "1TPN_PxPl4xv9JTHlBFzQ8fJpKzZUUO9v", "06/12/2026 18:00", "Guarda Municipal – GM Kolling", "Fachada da residência de madeira atendida."], ["M19-2026-0008", "1Sq7XVaUW2v7jC2pM-nsObjX_3qftm-xH", "06/12/2026 18:02", "Guarda Municipal – GM Kolling", "Cobertura vista por dentro, com frestas entre as telhas por onde entra a luz."], ["M19-2026-0008", "1tiDJfggW2u82DS6fbI9DmuN0rifgPkkO", "07/12/2026 10:37", "Guarda Municipal – GM Kolling", "Telha de fibrocimento entregue pela Defesa Civil junto à residência."], ["M19-2026-0013", "1OtEn0QXCgRDSb69AiHwFBStnSoS356os", "06/12/2026 18:05", "Defesa Civil – Téc. Lubarino", "Telhado de telhas cerâmicas com peças deslocadas pelo vento."], ["M19-2026-0013", "1yb1V8sQ7L61Ur4e2xktxgGoyDHZHPICP", "07/12/2026 15:03", "Guarda Municipal – GM Kolling", "Fachada da residência no dia seguinte ao evento."], ["M19-2026-0015", "12PlwgEgtik9Nmss1yguEM6axpxqaCIul", "06/12/2026", "Defesa Civil – Téc. Lubarino", "Fachada do restaurante do hotel."], ["M19-2026-0015", "16IoVfOJbZzTAGdmujCuf4dDB_gu1e7F5", "06/12/2026 18:13", "Guarda Municipal – GM Kolling", "Vistoria no restaurante do hotel, com infiltração pela cobertura danificada."], ["M19-2026-0015", "1v6sfGccLDJYX6bdDTcV5da3nJLOvBiqE", "06/12/2026 18:14", "Guarda Municipal – GM Kolling", "Baldes recolhendo a água que entra pela cobertura danificada."], ["M19-2026-0015", "1NacrV5R_qJ4bCe2TVXpXtNbyIKU5Tko-", "06/12/2026 18:14", "Guarda Municipal – GM Kolling", "Piso do salão molhado pela água que entrou pela cobertura."], ["M19-2026-0015", "1eP91aDlGKz_ScU0BChUob5Ul_H0wzvdv", "07/12/2026 15:20", "Guarda Municipal – GM Kolling", "Fachada do hotel com lonas protegendo a área do restaurante."], ["M19-2026-0016", "1zZOC8AYwoA6wSrS4Vby8aDbdfXFEM8g4", "06/12/2026 17:27", "Defesa Civil – Téc. Lubarino", "Telhas de fibrocimento trincadas e deslocadas, vistas de dentro."], ["M19-2026-0016", "1kempUxHXnzavloUR9pneNzog-lYm0Ozg", "06/12/2026 17:27", "Defesa Civil – Téc. Lubarino", "Cobertura danificada vista de dentro, com entrada de luz entre as telhas."], ["M19-2026-0016", "1YCLrq7TARuAyYdk3WwTgAZWbqV0MH1L6", "06/12/2026 17:31", "Defesa Civil – Téc. Lubarino", "Vão entre a cobertura e a parede, por onde entra água."], ["M19-2026-0017", "1RnaJUHMcRDJ5PCw-JtPICIcbDfis0ii7", "07/12/2026 14:47", "Guarda Municipal – GM Kolling", "Residência atendida na Rua Erva Mate."], ["M19-2026-0019", "1woUtBLbEsHZHlauT3Ighwc-X8jM3y0IJ", "07/12/2026 14:45", "Guarda Municipal – GM Kolling", "Equipe na residência atendida."], ["M19-2026-0020", "1sv4XNqDqK3qBlZ5dNaG2Bf5ccHPmJhGc", "07/12/2026 14:52", "Guarda Municipal – GM Kolling", "Cobertura de fibrocimento da varanda vista de baixo."], ["M19-2026-0020", "1bgu7aZ4W7WfYDBZaKv4Da7NHZHPNnXE-", "07/12/2026 14:56", "Guarda Municipal – GM Kolling", "Entrega de telhas de fibrocimento pela equipe."], ["M19-2026-0021", "1DCcdDRSORu0ugUmiu1DrqTlHfjroiGRB", "07/12/2026 14:59", "Guarda Municipal – GM Kolling", "Residência atendida."], ["M19-2026-0022", "1tQSQpMeEKRkxIRo-HCJqLzVj7H_gvODA", "07/12/2026 14:58", "Guarda Municipal – GM Kolling", "Equipe na residência atendida."], ["M19-2026-0023", "1azILnjVxUaXgYNpQJ6nCoUCUWbM8_CYN", "07/12/2026 15:10", "Guarda Municipal – GM Kolling", "Equipe na residência atendida."], ["M19-2026-0027", "1XyGFITBBObnYZvncc-BjYWilVuD6dtPV", "07/12/2026 14:28", "Guarda Municipal – GM Kolling", "Telhas de fibrocimento novas entregues para reposição."], ["M19-2026-0027", "14kiR-Ijc1kfW-aV3muCJ_D2FEdmEJk9C", "07/12/2026 14:31", "Guarda Municipal – GM Kolling", "Telhas entregues em frente à residência."], ["M19-2026-0028", "1bszRxaMWtX0ZaOx3i7nH6hLwdkXJkf_9", "07/12/2026 14:25", "Guarda Municipal – GM Kolling", "Residência atendida."], ["M19-2026-0028", "1l0xhd5octE3HXHRknPj6KKt_ejKXbEU6", "07/12/2026 14:31", "Guarda Municipal – GM Kolling", "Descarregamento das telhas entregues."], ["M19-2026-0031", "1G0NIpHVhOCDdnsiz679MOGS85IzmYVH9", "06/12/2026 17:40", "Guarda Municipal – GM Kolling", "Atendimento da equipe no dia do evento."], ["M19-2026-0031", "1sXRpXhugSWn3Jiev6F1JUwRdo_tu0vdF", "07/12/2026 10:25", "Guarda Municipal – GM Kolling", "Telhas de fibrocimento novas entregues para reposição."], ["M19-2026-0031", "1SZ_5VFBpsaWtX3sDa6isOtcQ0exCAjwo", "07/12/2026 14:09", "Guarda Municipal – GM Kolling", "Descarregamento das telhas entregues."], ["M19-2026-0032", "1yNuJFDBOME-y0rKXqSvDoIyotjsEeiJp", "07/12/2026 09:50", "Guarda Municipal – GM Kolling", "Telha de fibrocimento entregue para reposição."]];
function relatorioFotograficoS2ID() {
  const cfg = m19Cfg_(), sh = cfg.sh, H = DocumentApp.HorizontalAlignment, token = ScriptApp.getOAuthToken();
  const raizIt = DriveApp.getFoldersByName('M19_VISTORIAS_REDE'), raiz = raizIt.hasNext() ? raizIt.next() : DriveApp.getRootFolder();
  const sIt = raiz.getFoldersByName('S2ID'), pasta = sIt.hasNext() ? sIt.next() : raiz.createFolder('S2ID');
  const nome = 'Relatório Fotográfico – Vendaval 06-12-2026 – Santa Cruz do Sul';
  const velhos = pasta.getFilesByName(nome); while (velhos.hasNext()) velhos.next().setTrashed(true);
  const velhosPdf = pasta.getFilesByName(nome + '.pdf'); while (velhosPdf.hasNext()) velhosPdf.next().setTrashed(true);
  const doc = DocumentApp.create(nome), b = doc.getBody();
  DriveApp.getFileById(doc.getId()).moveTo(pasta);
  b.setMarginTop(42).setMarginBottom(42).setMarginLeft(48).setMarginRight(48);
  const W = 595 - 96;
  // dados dos protocolos
  const info = {};
  RF06.forEach(function (f) {
    if (info[f[0]]) return;
    const row = m19Linha_(sh, f[0]); const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
    const r = JSON.parse(DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1])).getBlob().getDataAsString());
    info[f[0]] = { end: r.address, bairro: r.district, lat: r.lat, lon: r.lon };
  });
  const p = function (t, tam, neg, al) { const x = b.appendParagraph(t); x.setAlignment(al || H.CENTER).setSpacingAfter(2).setSpacingBefore(0); x.editAsText().setFontSize(tam).setBold(!!neg).setFontFamily('Arial'); return x; };
  const p0 = b.getChild(0).asParagraph(); p0.setText('PREFEITURA MUNICIPAL DE SANTA CRUZ DO SUL'); p0.setAlignment(H.CENTER); p0.editAsText().setFontSize(11).setBold(true).setFontFamily('Arial');
  p('Secretaria Municipal de Segurança e Trânsito – SEST', 10, false);
  p('Coordenadoria Municipal de Proteção e Defesa Civil', 10, false);
  p(' ', 6);
  p('RELATÓRIO FOTOGRÁFICO', 14, true);
  p('Vendaval de 06/12/2026 – Registro S2ID RS-F-4316808-13215-20261206', 10, true);
  p(' ', 6);
  const intro = p('Registro fotográfico das vistorias e do atendimento realizados pela Defesa Civil municipal e pela Guarda Municipal nos dias 06 e 07/12/2026, ' +
    'nos imóveis atingidos pelo vendaval. As fotos trazem gravados data, hora e localização (GPS) do aparelho; a coordenada informada em cada legenda é a do imóvel no sistema municipal de vistorias (M19). ' +
    'Total: ' + RF06.length + ' fotos de ' + Object.keys(info).length + ' imóveis.', 10, false, H.JUSTIFY);
  intro.setSpacingAfter(8);
  b.appendPageBreak();
  for (let i = 0; i < RF06.length; i += 2) {
    const t = b.appendTable(); t.setBorderWidth(0);
    const linha = t.appendTableRow();
    for (let j = i; j < i + 2; j++) {
      const c = linha.appendTableCell(); c.setWidth(W / 2).setPaddingLeft(3).setPaddingRight(3);
      if (j >= RF06.length) continue;
      const f = RF06[j], d = info[f[0]];
      let blob = null;
      try { const resp = UrlFetchApp.fetch('https://drive.google.com/thumbnail?id=' + f[1] + '&sz=w800', { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
        if (resp.getResponseCode() === 200) blob = resp.getBlob(); } catch (e) {}
      if (!blob) blob = DriveApp.getFileById(f[1]).getBlob();
      const pi = c.getChild(0).asParagraph(); pi.setAlignment(H.CENTER);
      const im = pi.appendInlineImage(blob); const k = Math.min((W / 2 - 10) / im.getWidth(), 320 / im.getHeight());
      im.setWidth(Math.round(im.getWidth() * k)).setHeight(Math.round(im.getHeight() * k));
      const lg = c.appendParagraph('Foto ' + (j + 1) + ' – ' + f[0] + ' – ' + d.end + (d.bairro ? ', ' + d.bairro : '') + '\n' + f[4] + '\n' +
        f[2] + ' · ' + f[3] + (d.lat != null ? ' · ' + Number(d.lat).toFixed(5) + ', ' + Number(d.lon).toFixed(5) : ''));
      lg.setAlignment(H.LEFT).setSpacingAfter(6); lg.editAsText().setFontSize(8).setFontFamily('Arial').setBold(false);
      lg.editAsText().setBold(0, ('Foto ' + (j + 1) + ' – ' + f[0]).length - 1, true);
    }
    if ((i / 2) % 2 === 1 && i + 2 < RF06.length) b.appendPageBreak();
  }
  p(' ', 10);
  p('______________________________', 10, false);
  p('Reginaldo Martins Brito de Campos', 10, true);
  p('Secretário Municipal de Segurança e Trânsito', 9, false);
  p('Coordenador Municipal de Proteção e Defesa Civil', 9, false);
  doc.saveAndClose();
  const pdf = pasta.createFile(DriveApp.getFileById(doc.getId()).getAs('application/pdf').setName(nome + '.pdf'));
  Logger.log('Doc: ' + doc.getUrl() + '\nPDF: ' + pdf.getUrl() + '\nTamanho PDF: ' + Math.round(pdf.getSize() / 1024) + ' KB\nPasta: ' + pasta.getUrl());
}
