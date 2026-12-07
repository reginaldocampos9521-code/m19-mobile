
/* ---------- Planilha oficial "VISTORIAS_AP_06_OUT_26", aba "07 DEZ" (controle do Lubarino) ----------
 * Fonte oficial confirmada pelo Coordenador em 07/12/2026: materiais, nomes, endereços, CPF e telefone.
 * Pode rodar de novo: o que já está conforme é pulado; para depois de 4,5 min (rodar outra vez para terminar). */
const P07_ORIGEM = 'Planilha oficial de controle VISTORIAS_AP_06_OUT_26, aba 07 DEZ';
function p07T_(n, esp) { return f06Telha_(n, esp || '5 mm', '2,44 m'); }
function p07C_(n) { const c = f06Cumeeira_(n); c.detail = '5 mm'; return c; }
const P07 = {
  'M19-2026-0003': { requester: 'Bruno Pranke', taxId: '76858880097', phone: '51 99833-8898', mat: [f06Lona_(1), p07T_(8)] },
  'M19-2026-0004': { requester: 'Elias da Rosa (Jocelaine)', taxId: '015.958.580-59', phone: '51 99692-0083 / 51 9573-7984', mat: [f06Lona_(1), p07C_(2)] },
  'M19-2026-0005': { requester: 'Sandra Regina da Maia', taxId: '3077623005', mat: [f06Lona_(1)] },
  'M19-2026-0007': { address: 'Rua São Marcos, 45', requester: 'Everton José Oliveira e Jhenifer Brito Bortoloto', taxId: '030.748.950-71 / 017.226.340-90', phone: '51 98900-3553', mat: [f06Lona_(2), p07T_(40)] },
  'M19-2026-0008': { requester: 'Georgeane Patrícia Mohr', taxId: '813.018.470-20', phone: '51 99731-2169', district: 'Santa Vitória', mat: [f06Lona_(1), p07T_(5, '4 mm')] },
  'M19-2026-0010': { requester: 'Claudio Schulz', taxId: '90951697078', phone: '51 99865-0318', mat: [f06Lona_(1), p07T_(8), p07C_(4)] },
  'M19-2026-0012': { requester: 'Carolina de Oliveira', taxId: '49054414049', phone: '51 93380-4817', mat: [f06Lona_(1)] },
  'M19-2026-0013': { requester: 'Amanda Sabrina Paz de Carvalho', taxId: '3454120012', phone: '51 99950-8899', mat: [f06Lona_(1)] },
  'M19-2026-0015': { requester: 'Diogo Gonzatti', taxId: '1889804070', phone: '51 99697-2079', mat: [f06Lona_(4)] },
  'M19-2026-0016': { requester: 'Ariel Ronieri Jappe Bernardes', taxId: '3589166070', phone: '51 99925-9976', mat: [f06Lona_(1), p07T_(4), p07C_(2)] },
  'M19-2026-0017': { requester: 'Valquíria de Fátima Almeida', taxId: '000.452.040-80', mat: [f06Lona_(1)] },
  'M19-2026-0018': { requester: 'Susane Inês Baierle', taxId: '930.658.840-20', mat: [f06Lona_(1)] },
  'M19-2026-0019': { requester: 'Betina', mat: [f06Lona_(1)] },
  'M19-2026-0020': { requester: 'Marília Moreira da Rosa', phone: '51 98031-9846', mat: [f06Lona_(1), p07T_(8)] },
  'M19-2026-0021': { requester: 'Fabiana Arruda da Silva', mat: [f06Lona_(1)] },
  'M19-2026-0022': { requester: 'Zeli Vanderléia da Silva', mat: [f06Lona_(1)] },
  'M19-2026-0023': { requester: 'Clarice Rodrigues de Oliveira', taxId: '472.608.740-15', mat: [f06Lona_(1)] },
  'M19-2026-0024': { requester: 'Marquele Aline Frantz', mat: [f06Lona_(1)] },
  'M19-2026-0027': { requester: 'Leci da Rosa', district: 'Santa Vitória', mat: [f06Lona_(1), p07T_(5), p07C_(3)] },
  'M19-2026-0028': { requester: 'Lucas Gonçalves', taxId: '04415179002', district: 'Santa Vitória', mat: [f06Lona_(1), p07T_(6), p07C_(3)] },
  'M19-2026-0029': { requester: 'Gilberto Fernando Alves', mat: [p07T_(1)] },
  'M19-2026-0030': { requester: 'João Marcelo Barros dos Santos', mat: [f06Lona_(1), p07T_(2)] },
  'M19-2026-0031': { requester: 'Marli Borges', mat: [p07T_(10)] },
  'M19-2026-0032': { requester: 'Lisane Morimal Fobrich', mat: [p07T_(5, '4 mm')] },
  'M19-2026-0034': { requester: 'Lenis da Silva Machado', mat: [f06Lona_(1)] }
};
function planilha07Dez() {
  const t0 = Date.now(), cfg = m19Cfg_(), sh = cfg.sh, log = [];
  const props = PropertiesService.getScriptProperties(), feitos = JSON.parse(props.getProperty('P07_FEITOS') || '{}');
  Object.keys(P07).forEach(function (prot) {
    if (feitos[prot]) return;
    if (Date.now() - t0 > 270000) { log.push(prot + ': ficou para a próxima execução'); return; }
    try {
      const a = P07[prot], row = m19Linha_(sh, prot); if (!row) { log.push(prot + ': não encontrado'); return; }
      const lin = sh.getRange(row, 1, 1, M19.CABEC.length).getValues()[0];
      const jsonArq = DriveApp.getFileById(m19Id_(lin[M19COL['Registro (JSON)'] - 1]));
      const r = m19Normaliza_(JSON.parse(jsonArq.getBlob().getDataAsString()));
      let mudouDoc = false; r.correcoes = r.correcoes || [];
      [['taxId', a.taxId], ['requestPhone', a.phone]].forEach(function (p) {
        if (p[1] && String(r[p[0]] || '') !== p[1]) { r.correcoes.push({ campo: p[0], de: r[p[0]] || '', para: p[1], em: new Date().toISOString(), origem: P07_ORIGEM }); r[p[0]] = p[1]; mudouDoc = true; }
      });
      // tira observações antigas de pendência que a planilha oficial superou
      r.visitas.forEach(function (vi) { const o = String(vi.technicalOpinion || ''); const n = o.replace(/\s*Pendente:[^.]*\.?/g, '').trim(); if (n !== o) { vi.technicalOpinion = n; mudouDoc = true; } });
      if (mudouDoc) jsonArq.setContent(JSON.stringify(r));
      const res = f06Ajustar_(cfg, prot, a);
      if (mudouDoc && /já estava conforme/.test(res)) atualizarAuto_(sh, row, true);
      log.push(res + (mudouDoc ? ' + CPF/telefone' : ''));
      feitos[prot] = 1; props.setProperty('P07_FEITOS', JSON.stringify(feitos));
    } catch (e) { log.push(prot + ': ERRO ' + e.message); }
  });
  Logger.log(log.join('\n'));
}
