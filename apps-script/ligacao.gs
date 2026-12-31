/* ============================================================================
 * M19 – LIGAÇÃO COM OS PEDIDOS DO CIDADÃO (SOL / REG)
 * A rota m19Rota_ chama ligRota_ na primeira linha. Sem senha guardada: cada chamada leva um código
 * de uso único (2 minutos), que o servidor dos pedidos confirma aqui antes de responder.
 * ========================================================================== */
const LIG_URL = 'https://script.google.com/macros/s/AKfycbyrNaTHFEfzOHmZOLtcnw-xgEwYfCSZ-gMLvZHcHNy2UYpUCh_VnrzgBhq3SmM7hlSBKg/exec';

function ligChamar_(corpo) {
  const codigo = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('LIG_' + codigo, '1', 120);
  const r = UrlFetchApp.fetch(LIG_URL, { method: 'post', contentType: 'text/plain;charset=utf-8', muteHttpExceptions: true,
    payload: JSON.stringify(Object.assign({}, corpo, { ligCodigo: codigo })) });
  let j; try { j = JSON.parse(r.getContentText()); } catch (e) { throw Error('O sistema de pedidos do cidadão não respondeu (' + r.getResponseCode() + ').'); }
  if (!j.ok) throw Error(j.erro || 'Falha na consulta do pedido.');
  return j;
}

/* Devolve null para as ações que continuam no caminho normal do M19. */
function ligRota_(req) {
  if (req.acao === 'ligConfirma') {
    const c = CacheService.getScriptCache(), k = 'LIG_' + String(req.codigo || '').slice(0, 80), ok = c.get(k) === '1';
    if (ok) c.remove(k);
    return { ok: true, confirmado: ok };
  }
  if (req.acao === 'buscarSolicitacao') {
    if (!valida_(req.chave)) throw Error('Link de envio inválido ou desativado.');
    return { ok: true, dados: ligChamar_({ acao: 'ligBuscar', protocolo: req.protocolo }).dados };
  }
  if (req.acao === 'painel' || req.acao === 'painelFotos' || req.acao === 'painelLaudo') {
    if (!valida_(req.chave)) throw Error('Link inválido ou desativado.');
    if (req.acao === 'painelFotos') return { ok: true, fotos: ligChamar_({ acao: 'ligFotos', protocolo: req.protocolo }).fotos };
    if (req.acao === 'painelLaudo') return ligLaudo_(req.protocolo);
    return ligPainelM19_();
  }
  if (req.acao === 'painelEditar') {
    if (!valida_(req.chave)) throw Error('Link inválido ou desativado.');
    return { ok: true, alterados: ligChamar_({ acao: 'ligEditar', protocolo: req.protocolo, novo: req.novo, antes: req.antes, complemento: req.complemento, falta: req.falta, quem: req.quem, envio: req.envio }).alterados };
  }
  if (req.acao) return null;
  // Envio de visita: primeiro grava no M19; a ligação vem depois e nunca derruba o registro.
  const resp = { ok: true, protocolo: enviarVistoria(req.chave, req.dados) };
  const d = req.dados || {}, compl = d.recordType === 'complemento';
  const sol = compl ? '' : String(req.solProtocolo || '').trim();
  if (!sol && !compl) return resp;
  try {
    const m = String(resp.protocolo).match(/M19-\d{4}-\d{4}/);
    if (!m) throw Error('Protocolo M19 não identificado.');
    const mats = (d.materials || []).map(function (x) { return x.item + ': ' + String(x.qty).replace('.', ',') + ' ' + (x.unit || '') + (x.detail ? ' (' + x.detail + ')' : ''); }).join('; ');
    const j = ligChamar_({ acao: 'ligVincular', protocolo: sol, protocoloM19: m[0], envio: d.id, responsavel: d.technician, material: mats,
      entrega: mats ? d.deliveryStatus : '', pendencias: req.pendencias, concluido: resp.protocolo.indexOf('atendimento em andamento') < 0 });
    resp.vinculados = j.vinculados || [];
  } catch (e) {
    console.error('Ligação SOL', e);
    if (sol) resp.avisoLigacao = 'A visita foi gravada, mas o pedido ' + sol + ' não foi atualizado (' + e.message + '). Anote o protocolo M19 na planilha do cidadão.';
    else resp.avisoLigacao = 'A visita foi gravada, mas não foi possível atualizar a planilha do cidadão. Se houver pedido SOL ligado a este atendimento, atualize à mão.';
  }
  return resp;
}

/* ---------- Painel de acompanhamento: pedidos do cidadão + visitas do M19 ---------- */
function ligPainelM19_() {
  const sh = m19Cfg_().sh, n = sh.getLastRow() - 1;
  const visitas = (n > 0 ? sh.getRange(2, 1, n, M19.CABEC.length).getValues() : []).filter(function (v) { return v[0]; }).map(function (v) {
    const g = function (c) { return String(v[M19COL[c] - 1] == null ? '' : v[M19COL[c] - 1]); }, rec = v[M19COL['Recebido em'] - 1];
    return { protocolo: g('Protocolo'), em: rec instanceof Date ? rec.getTime() : 0, vistoriador: g('Vistoriador'), tipo: g('Tipo'), endereco: g('Endereço'), bairro: g('Bairro/localidade'),
      nome: g('Solicitante'), situacao: g('Situação'), material: g('Material'), entrega: g('Situação da entrega'), visitas: Number(g('Visitas')) || 1, laudo: !!g('Auto (PDF)') };
  });
  const r = { ok: true, agora: Date.now(), visitas: visitas, pedidos: [] };
  try { r.pedidos = ligChamar_({ acao: 'ligPainel' }).itens; } catch (e) { console.error('Painel', e); r.aviso = 'Não foi possível carregar os pedidos do cidadão: ' + e.message; }
  return r;
}
function ligLaudo_(protocolo) {
  const cfg = m19Cfg_(), prot = m19Prot_(protocolo), row = m19Linha_(cfg.sh, prot);
  if (!row) throw Error('Protocolo ' + prot + ' não encontrado.');
  const url = cfg.sh.getRange(row, M19COL['Auto (PDF)']).getValue();
  if (!url) throw Error('O laudo do ' + prot + ' ainda não foi gerado.');
  return { ok: true, nome: 'Laudo ' + prot + '.pdf', b64: Utilities.base64Encode(DriveApp.getFileById(m19Id_(url)).getBlob().getBytes()) };
}

/* Teste seguro: só consulta, não grava. */
function testarLigacaoSOL() {
  try { ligChamar_({ acao: 'ligBuscar', protocolo: 'SOL-2026-0001' }); console.log('Ligação funcionando.'); }
  catch (e) { console.log(/não encontrado/.test(e.message) ? 'Ligação funcionando (não há SOL-2026-0001).' : 'FALHOU: ' + e.message); }
}
