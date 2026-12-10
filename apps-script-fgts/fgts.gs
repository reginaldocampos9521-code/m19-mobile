/* ============================================================================
 * FGTS CALAMIDADE – Pedidos de declaração de residência em área afetada
 * Defesa Civil de Santa Cruz do Sul – evento climático de 21/09/2026
 *
 * Projeto Apps Script PRÓPRIO (separado do M19). Instalação:
 *   1. script.google.com > Novo projeto > cole este arquivo como "fgts.gs".
 *   2. Execute configurarFGTS() uma vez e autorize. Ele cria no Meu Drive a pasta
 *      FGTS_CALAMIDADE_2026 com as subpastas, a planilha de controle, o modelo da
 *      declaração e a chave do painel (veja o Registro de execução).
 *   3. Implantar > Nova implantação > App da Web > Executar como: Eu;
 *      Quem pode acessar: Qualquer pessoa. Copie a URL /exec para as páginas.
 * Pode executar configurarFGTS() de novo a qualquer momento: não apaga dados.
 * ========================================================================== */
const FG = {
  RAIZ: 'FGTS_CALAMIDADE_2026',
  EVENTO: 'evento climático de 21 de setembro de 2026',
  DECRETO: 'Decreto Municipal nº 12.973, de 22 de setembro de 2026',
  PORTARIA: 'Portaria MIDR nº 3.535, publicada em 16 de outubro de 2026',
  PRAZO: '14/01/2027',
  EMAIL_AVISO: 'defesacivil@santacruz.rs.gov.br',
  LOGOS: 'https://reginaldocampos9521-code.github.io/m19-mobile/',
  M19_PLANILHA: 'M19 – Controle de Vistorias',
  COORD: ['Reginaldo Martins Brito de Campos', 'Secretário Municipal de Segurança e Trânsito', 'Coordenador Municipal de Proteção e Defesa Civil'],
  AZUL: '#1f2f6b', W: 493,
  STATUS: ['Recebido', 'Em análise', 'Aguardando vistoria', 'Aguardando complemento', 'Aguardando ratificação', 'Deferido', 'Indeferido', 'Cancelado'],
  ABERTOS: ['Recebido', 'Em análise', 'Aguardando vistoria', 'Aguardando complemento', 'Aguardando ratificação'],
  ITENS_AVAL: {
    residencia: 'O requerente reside no endereço informado',
    danos: 'Os danos relatados são compatíveis com o evento de 21/09/2026',
    arquivos: 'As fotos, os vídeos e os documentos são do imóvel e mostram os danos',
    localizacao: 'A localização no mapa confere com o endereço'
  },
  RESP_AVAL: { concordo: 'Concordo', discordo: 'Não concordo', nao_verificado: 'Não foi possível verificar' },
  PARECER: { favoravel: 'Favorável', desfavoravel: 'Desfavorável', inconclusivo: 'Inconclusivo – precisa de visita técnica ou complemento' },
  CAIXA_OP: ['Pedido negado pela Caixa', 'App FGTS não aceitou o endereço', 'Ainda não pediu'],
  FUNDAMENTOS: {
    m19: 'Vistoria ou atendimento da Defesa Civil registrado no M19',
    lista: 'Endereço incluído na relação de áreas afetadas encaminhada à Caixa',
    provas: 'Análise dos documentos e provas de prejuízo apresentados pelo requerente',
    visita: 'Visita técnica da Defesa Civil ao imóvel, com prejuízo constatado'
  },
  CABEC: ['Protocolo', 'Recebido em', 'Nome', 'CPF', 'Telefone', 'E-mail', 'Logradouro', 'Número', 'Complemento',
    'Bairro/localidade', 'CEP', 'Vínculo com o imóvel', 'Danos informados', 'Protocolo M19 informado',
    'Conferência M19', 'Conferência lista de áreas', 'Provas anexadas', 'Situação', 'Fundamento',
    'Motivo / observações', 'Ratificado por', 'Data da ratificação', 'Declaração (PDF)', 'Pasta de provas', 'Registro (JSON)', 'Localização', 'Situação na Caixa',
    'Parecer da avaliação', 'Avaliado por', 'Data da avaliação', 'Itens da avaliação', 'Visita técnica'],
  AREAS: ['Logradouro', 'Bairro/localidade', 'Nº inicial', 'Nº final', 'CEP', 'Observação'],
  CAIXA: ['UF', 'Município', 'CEP', 'Logradouro', 'Número', 'Complemento', 'Bairro', 'Protocolo FGTS', 'Fundamento', 'Deferido em'],
  DANOS: ['Água entrou na residência', 'Perda de móveis ou eletrodomésticos', 'Destelhamento ou dano no telhado',
    'Dano estrutural (paredes, piso, muro)', 'Ficou desalojado(a) ou desabrigado(a)', 'Acesso ao imóvel bloqueado', 'Outro']
};
/* Texto da declaração de veracidade e responsabilidade: o MESMO aparece no formulário e no requerimento assinado. */
const FG_DECLARACAO = [
  'resido no imóvel indicado neste requerimento, em Santa Cruz do Sul/RS, e ali residia na data do evento;',
  'o imóvel foi efetivamente atingido pelo ' + FG.EVENTO + ', e os danos e prejuízos que relatei são verdadeiros;',
  'as fotos, os vídeos e os documentos que anexei são autênticos, mostram o meu imóvel e os danos causados por esse evento, e não foram montados nem alterados;',
  'assumo inteira responsabilidade civil, administrativa e penal pelas informações prestadas e pelos arquivos apresentados, ciente de que declaração falsa constitui crime de falsidade ideológica (art. 299 do Código Penal) e de que o saque obtido com base em informação falsa pode configurar estelionato (art. 171, § 3º, do Código Penal), além da obrigação de devolver os valores;',
  'estou ciente de que as informações poderão ser verificadas pela Defesa Civil, pela Caixa Econômica Federal e pelos órgãos de controle, inclusive por vistoria no local, e de que a declaração municipal poderá ser anulada se for constatada falsidade;',
  'autorizo o uso dos meus dados pela Defesa Civil de Santa Cruz do Sul exclusivamente para a análise deste pedido e para a comunicação à Caixa Econômica Federal (Lei nº 13.709/2018 – LGPD).'
];
const FGCOL = {}; FG.CABEC.forEach(function (c, i) { FGCOL[c] = i + 1; });
const FGCOR = {
  'Recebido': ['#e8f0fe', '#1a3d8f'], 'Aguardando vistoria': ['#e0f2f1', '#00695c'], 'Aguardando ratificação': ['#ede7f6', '#4527a0'], 'Em análise': ['#fff4e5', '#8a4b00'], 'Aguardando complemento': ['#fff8d6', '#7a5d00'],
  'Deferido': ['#e6f4ea', '#14652f'], 'Indeferido': ['#fdecea', '#a4161a'], 'Cancelado': ['#f5f5f5', '#555555']
};

/* ---------------------------- Configuração ---------------------------- */
function configurarFGTS() {
  const p = PropertiesService.getScriptProperties();
  let raiz;
  if (p.getProperty('FG_RAIZ')) raiz = DriveApp.getFolderById(p.getProperty('FG_RAIZ'));
  else { const it = DriveApp.getRootFolder().getFoldersByName(FG.RAIZ); raiz = it.hasNext() ? it.next() : DriveApp.createFolder(FG.RAIZ); }
  p.setProperty('FG_RAIZ', raiz.getId());
  const sub = function (nome) { const it = raiz.getFoldersByName(nome); return it.hasNext() ? it.next() : raiz.createFolder(nome); };
  p.setProperty('FG_PEDIDOS', sub('01_Pedidos').getId());
  p.setProperty('FG_PROVAS', sub('02_Provas').getId());
  const decl = sub('03_Declaracoes_Emitidas');
  p.setProperty('FG_DECL', decl.getId());
  p.setProperty('FG_INDEF', sub('04_Indeferidos').getId());
  p.setProperty('FG_CAIXA', sub('05_Lista_Caixa').getId());
  p.setProperty('FG_TEMP', sub('99_Envios_em_andamento').getId());
  p.setProperty('FG_XLSX', sub('06_Planilha_Excel').getId());
  const mod = sub('00_Modelo');
  if (!p.getProperty('FG_MODELO')) {
    const velhos = mod.getFilesByName('FGTS – Modelo da Declaração (não apagar)');
    while (velhos.hasNext()) velhos.next().setTrashed(true);   // sobra de execução interrompida
    p.setProperty('FG_MODELO', fgCriarModelo_(mod));
  }
  if (!p.getProperty('FG_CHAVE')) p.setProperty('FG_CHAVE', fgHex_(24));

  let ss;
  if (p.getProperty('FG_PLANILHA')) ss = SpreadsheetApp.openById(p.getProperty('FG_PLANILHA'));
  else {
    ss = SpreadsheetApp.create('FGTS Calamidade – Controle de Pedidos');
    DriveApp.getFileById(ss.getId()).moveTo(raiz);
    ss.getSheets()[0].setName('Pedidos');
    p.setProperty('FG_PLANILHA', ss.getId());
  }
  const cab = function (nome, cols, larg) {
    let sh = ss.getSheetByName(nome);
    if (!sh) sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground(FG.AZUL).setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1); sh.setColumnWidths(1, cols.length, larg || 140);
    return sh;
  };
  const sh = cab('Pedidos', FG.CABEC);
  sh.setFrozenColumns(1);
  const col = sh.getRange(2, FGCOL['Situação'], 5000, 1);
  col.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FG.STATUS, true).setAllowInvalid(false).build());
  sh.setConditionalFormatRules(FG.STATUS.map(function (s) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(s).setBackground(FGCOR[s][0]).setFontColor(FGCOR[s][1]).setRanges([col]).build();
  }));
  sh.getRange(2, FGCOL['Recebido em'], 5000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(2, FGCOL['Data da ratificação'], 5000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(2, FGCOL['Data da avaliação'], 5000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(2, FGCOL['CPF'], 5000, 1).setNumberFormat('@');
  sh.getRange(2, FGCOL['CEP'], 5000, 1).setNumberFormat('@');
  sh.getRange(1, FGCOL['Situação']).setNote('Prefira decidir pelo Painel de Análise: ao "Deferir" por lá, a declaração em PDF é gerada e o endereço entra na aba "Lista Caixa".');
  const ar = cab('Áreas afetadas', FG.AREAS, 170);
  ar.getRange(1, 1).setNote('Cole aqui a relação de endereços/trechos atingidos já enviada à Caixa (Anexo I). Nº inicial e Nº final em branco = rua inteira. A conferência automática usa esta aba.');
  const cx = cab('Lista Caixa', FG.CAIXA, 140);
  cx.getRange(2, 3, 5000, 1).setNumberFormat('@');
  cx.getRange(1, 1).setNote('Preenchida automaticamente a cada deferimento (um endereço por linha, sem repetir). Use exportarListaCaixa() para gerar o CSV em 05_Lista_Caixa.');
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'exportarPlanilhaFGTS'; }))
    ScriptApp.newTrigger('exportarPlanilhaFGTS').timeBased().everyHours(1).create();
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'limparEnviosAbandonados'; }))
    ScriptApp.newTrigger('limparEnviosAbandonados').timeBased().everyDays(1).atHour(3).create();
  Logger.log('Pasta: ' + raiz.getUrl());
  Logger.log('Planilha: ' + ss.getUrl());
  Logger.log('CHAVE DO PAINEL (use no link painel.html?chave=...): ' + p.getProperty('FG_CHAVE'));
}

function fgCfg_() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('FG_PLANILHA')) throw Error('Sistema não configurado: execute configurarFGTS().');
  const ss = SpreadsheetApp.openById(p.getProperty('FG_PLANILHA'));
  const f = function (k) { return DriveApp.getFolderById(p.getProperty(k)); };
  return { p: p, ss: ss, sh: ss.getSheetByName('Pedidos'), areas: ss.getSheetByName('Áreas afetadas'), caixa: ss.getSheetByName('Lista Caixa'),
    pedidos: f('FG_PEDIDOS'), provas: f('FG_PROVAS'), decl: f('FG_DECL'), indef: f('FG_INDEF'), listaCaixa: f('FG_CAIXA'), temp: f('FG_TEMP'),
    modelo: p.getProperty('FG_MODELO'), chave: p.getProperty('FG_CHAVE') };
}

/* ------------------------------ Entrada web ------------------------------ */
function doGet() { return fgJson_({ ok: true, servico: 'FGTS Calamidade – Defesa Civil SCS' }); }

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    const cfg = fgCfg_();
    const publico = { textos: fgTextos_, upIni: fgUpIni_, upParte: fgUpParte_, pedido: fgPedido_, consulta: fgConsulta_, declaracao: fgDeclaracaoCidadao_, complemento: fgComplemento_ };
    const painel = { avaliar: fgAvaliar_, lista: fgLista_, abrir: fgAbrir_, decidir: fgDecidir_, verDeclaracao: fgVerDeclaracao_, csvCaixa: fgCsvCaixa_ };
    if (publico[q.acao]) return fgJson_(Object.assign({ ok: true }, publico[q.acao](q, cfg)));
    if (painel[q.acao]) {
      if (!q.chave || String(q.chave) !== cfg.chave) throw Error('Chave de acesso do painel inválida.');
      return fgJson_(Object.assign({ ok: true }, painel[q.acao](q, cfg)));
    }
    throw Error('Ação desconhecida.');
  } catch (err) {
    console.error(err);
    return fgJson_({ ok: false, erro: String(err && err.message || err) });
  }
}
function fgJson_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ------------------------------ Cidadão ------------------------------ */
function fgPedido_(q, cfg) {
  const d = q.dados || {};
  if (d.site) throw Error('Envio recusado.');               // campo-armadilha contra robôs
  const t = function (k, n) { return String(d[k] == null ? '' : d[k]).replace(/\s+/g, ' ').trim().slice(0, n || 150); };
  const r = {
    nome: t('nome', 120), cpf: fgCpf_(d.cpf), telefone: t('telefone', 30), email: t('email', 120).toLowerCase(),
    cep: String(d.cep || '').replace(/\D/g, '').slice(0, 8), logradouro: t('logradouro'), numero: t('numero', 15),
    complemento: t('complemento', 80), bairro: t('bairro', 80), vinculo: t('vinculo', 40), resideDesde: t('resideDesde', 20),
    caixa: FG.CAIXA_OP.indexOf(t('caixa', 60)) >= 0 ? t('caixa', 60) : '', caixaData: /^\d{4}-\d{2}-\d{2}$/.test(t('caixaData', 10)) ? t('caixaData', 10) : '',
    caixaNum: t('caixaNum', 40), caixaMotivo: String(d.caixaMotivo || '').trim().slice(0, 500),
    atendido: t('atendido', 10), protM19: t('protM19', 20).toUpperCase(), relato: String(d.relato || '').trim().slice(0, 3000),
    danos: (Array.isArray(d.danos) ? d.danos : []).map(String).filter(function (x) { return FG.DANOS.indexOf(x) >= 0; })
  };
  const la = Number(String(d.lat || '').replace(',', '.')), lo = Number(String(d.lon || '').replace(',', '.'));
  if (d.lat !== '' && d.lat != null && isFinite(la) && isFinite(lo) && Math.abs(la) <= 90 && Math.abs(lo) <= 180 && (la || lo)) {
    r.lat = Math.round(la * 1e6) / 1e6; r.lon = Math.round(lo * 1e6) / 1e6; r.precisao = Math.round(Number(d.precisao) || 0) || '';
  }
  const lk = String(d.linkLocal || '').trim().slice(0, 500);
  if (lk && !/^https:\/\/\S+$/i.test(lk)) throw Error('O link de localização deve começar com https://');
  r.linkLocal = lk;
  r.origemLocal = r.lat != null ? (d.origemLocal === 'gps' ? 'GPS do celular' : 'Coordenadas do link') : (lk ? 'Link informado' : '');
  if (r.lat == null && !lk) throw Error('Cole o link do Google Maps do imóvel (ou use "Estou no imóvel").');
  if (!r.cpf) throw Error('CPF inválido. Confira os números.');
  if (!r.caixa) throw Error('Informe o que aconteceu no pedido de saque na Caixa.');
  ['nome', 'telefone', 'logradouro', 'numero', 'bairro', 'vinculo'].forEach(function (k) { if (!r[k]) throw Error('Preencha todos os campos obrigatórios.'); });
  if (r.cep.length !== 8) throw Error('Informe o CEP com 8 números.');
  if (r.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(r.email)) throw Error('E-mail inválido.');
  if (d.declaro !== 'sim') throw Error('É preciso ler e aceitar a Declaração de Veracidade e Responsabilidade.');
  if (!r.danos.length && !r.relato) throw Error('Informe os danos sofridos.');
  const arquivos = fgArquivos_(d.arquivos, cfg);
  if (!arquivos.length) throw Error('Anexe ao menos um arquivo: fotos/vídeos do local ou documentos.');
  const ass = String(d.assinatura || '');
  if (!/^data:image\/png;base64,[A-Za-z0-9+/]+=*$/.test(ass) || ass.length > 1500000) throw Error('Assine o pedido com o dedo no quadro de assinatura.');

  const cache = CacheService.getScriptCache();
  const ja = cache.get('FG_ENV_' + String(d.id || '').slice(0, 60)); if (ja) return { protocolo: ja, repetido: true };
  const n = Number(cache.get('FG_CPF_' + r.cpf) || 0); if (n >= 5) throw Error('Muitas tentativas com este CPF. Aguarde alguns minutos.');
  cache.put('FG_CPF_' + r.cpf, String(n + 1), 600);

  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let row;
  try {
    const existente = fgPorCpf_(cfg.sh, r.cpf);
    if (existente) return { protocolo: existente.protocolo, repetido: true,
      aviso: 'Já existe o pedido ' + existente.protocolo + ' para este CPF (situação: ' + existente.situacao + '). Use a aba "Consultar pedido".' };
    r.protocolo = fgProximo_(cfg.p);
    r.recebidoEm = new Date().toISOString();
    r.situacao = 'Recebido';
    r.historico = [{ em: r.recebidoEm, por: 'Requerente', acao: 'Pedido enviado e assinado; aceitou a Declaração de Veracidade e Responsabilidade' }];
    r.declaracaoAceita = FG_DECLARACAO;
    cfg.sh.appendRow([r.protocolo, new Date(r.recebidoEm)].concat(new Array(FG.CABEC.length - 2).fill('')));
    row = cfg.sh.getLastRow();
    cache.put('FG_ENV_' + String(d.id || '').slice(0, 60), r.protocolo, 21600);
  } finally { lock.releaseLock(); }

  const pasta = cfg.provas.createFolder(r.protocolo + ' – ' + r.nome);
  r.pasta = pasta.getId();
  r.arquivos = fgSalvar_(arquivos, pasta, r.protocolo, 'inicial');
  r.assinadoEm = r.recebidoEm;
  r.assinatura = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(ass.split(',')[1]), 'image/png', r.protocolo + '_assinatura_requerente.png')).getId();
  try { r.requerimento = fgRequerimento_(r, pasta, ass); } catch (x) { console.error('Requerimento', x); }
  r.m19 = fgConferirM19_(r);
  r.lista = fgConferirAreas_(r, cfg);
  const json = cfg.pedidos.createFile('FGTS_' + r.protocolo + '.json', JSON.stringify(r), MimeType.PLAIN_TEXT);
  r.json = json.getId();
  json.setContent(JSON.stringify(r));
  fgEscreverLinha_(cfg, row, r);
  try { fgAvisar_(r, pasta); } catch (x) { console.error('Aviso', x); }
  return { protocolo: r.protocolo };
}

/** O formulário busca o texto da declaração aqui, para que tela e PDF digam exatamente o mesmo. */
function fgTextos_() { return { declaracao: FG_DECLARACAO, evento: FG.EVENTO, prazo: FG.PRAZO, danos: FG.DANOS }; }

function fgConsulta_(q, cfg) {
  const r = fgCarregarCidadao_(q, cfg);
  const pub = { protocolo: r.protocolo, situacao: r.situacao, recebidoEm: fgDh_(r.recebidoEm), nome: r.nome,
    endereco: fgEndereco_(r), temDeclaracao: r.situacao === 'Deferido' && !!r.pdf, prazo: FG.PRAZO };
  if (r.situacao === 'Aguardando complemento' || r.situacao === 'Indeferido') pub.motivo = r.motivo || '';
  return { dados: pub };
}

function fgDeclaracaoCidadao_(q, cfg) {
  const r = fgCarregarCidadao_(q, cfg);
  if (r.situacao !== 'Deferido' || !r.pdf) throw Error('A declaração ainda não foi emitida para este pedido.');
  const b = DriveApp.getFileById(r.pdf).getBlob();
  return { nome: b.getName(), pdf: Utilities.base64Encode(b.getBytes()) };
}

function fgComplemento_(q, cfg) {
  const r0 = fgCarregarCidadao_(q, cfg);
  if (r0.situacao !== 'Aguardando complemento') throw Error('Este pedido não está aguardando complemento (situação: ' + r0.situacao + ').');
  const arquivos = fgArquivos_((q.dados || {}).arquivos, cfg);
  const texto = String((q.dados || {}).texto || '').trim().slice(0, 3000);
  if (!arquivos.length && !texto) throw Error('Anexe os documentos pedidos ou escreva a explicação.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const r = fgLer_(cfg, r0.protocolo).r;
    const novos = fgSalvar_(arquivos, DriveApp.getFolderById(r.pasta), r.protocolo, 'complemento' + ((r.historico || []).length));
    r.arquivos = (r.arquivos || []).concat(novos);
    if (texto) r.relato = (r.relato ? r.relato + '\n\n' : '') + '[Complemento ' + fgDh_(new Date()) + '] ' + texto;
    r.situacao = 'Em análise';
    r.historico.push({ em: new Date().toISOString(), por: 'Requerente', acao: 'Complemento enviado (' + novos.length + ' arquivo(s))' });
    fgGravar_(cfg, r);
  } finally { lock.releaseLock(); }
  return { protocolo: r0.protocolo };
}

function fgCarregarCidadao_(q, cfg) {
  const prot = fgProt_(q.protocolo), cpf = fgCpf_(q.cpf);
  const cache = CacheService.getScriptCache(), k = 'FG_CONS_' + prot;
  const n = Number(cache.get(k) || 0); if (n >= 10) throw Error('Muitas tentativas. Aguarde alguns minutos.');
  const achado = prot && cpf ? fgLer_(cfg, prot) : null;
  if (!achado || achado.r.cpf !== cpf) { cache.put(k, String(n + 1), 600); throw Error('Pedido não encontrado. Confira o protocolo e o CPF.'); }
  return achado.r;
}

/* ------------------------------ Painel ------------------------------ */
function fgLista_(q, cfg) {
  const last = cfg.sh.getLastRow(); if (last < 2) return { itens: [], contagem: {} };
  const v = cfg.sh.getRange(2, 1, last - 1, FG.CABEC.length).getValues();
  const g = function (l, c) { return l[FGCOL[c] - 1]; };
  const filtro = String(q.situacao || '');
  const busca = fgNorm_(q.busca || '');
  const cont = {};
  const itens = [];
  v.forEach(function (l) {
    if (!g(l, 'Protocolo')) return;
    const s = g(l, 'Situação') || 'Recebido'; cont[s] = (cont[s] || 0) + 1;
    if (filtro && filtro !== s && !(filtro === 'abertos' && FG.ABERTOS.indexOf(s) >= 0)) return;
    const end = g(l, 'Logradouro') + ', ' + g(l, 'Número') + ' – ' + g(l, 'Bairro/localidade');
    if (busca && fgNorm_([g(l, 'Protocolo'), g(l, 'Nome'), g(l, 'CPF'), end].join(' ')).indexOf(busca) < 0) return;
    itens.push({ protocolo: g(l, 'Protocolo'), recebidoEm: fgDh_(g(l, 'Recebido em')), nome: g(l, 'Nome'), endereco: end,
      situacao: s, m19: String(g(l, 'Conferência M19') || ''), lista: String(g(l, 'Conferência lista de áreas') || ''), provas: g(l, 'Provas anexadas') });
  });
  itens.reverse();
  return { itens: itens.slice(0, 300), contagem: cont };
}

function fgAbrir_(q, cfg) {
  const r = fgLer_(cfg, fgProt_(q.protocolo)).r;
  if (q.reconferir) { r.m19 = fgConferirM19_(r); r.lista = fgConferirAreas_(r, cfg); fgGravar_(cfg, r); }
  const arqs = (r.arquivos || []).map(function (a) {
    const o = { nome: a.nome, tipo: a.tipo, url: 'https://drive.google.com/file/d/' + a.id + '/view' };
    if (/^image\//.test(a.tipo)) try {
      const f = DriveApp.getFileById(a.id);
      const b = f.getSize() < 2500000 ? f.getBlob() : f.getThumbnail();
      if (b) o.dados = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
    } catch (x) { }
    return o;
  });
  const c = JSON.parse(JSON.stringify(r)); delete c.arquivos;
  c.recebidoEmTxt = fgDh_(r.recebidoEm); c.endereco = fgEndereco_(r); c.mapa = fgMapa_(r);
  if (r.assinatura) try { c.assinaturaDados = 'data:image/png;base64,' + Utilities.base64Encode(DriveApp.getFileById(r.assinatura).getBlob().getBytes()); } catch (x) { }
  if (r.requerimento) c.requerimentoUrl = 'https://drive.google.com/file/d/' + r.requerimento + '/view';
  return { dados: c, arquivos: arqs, fundamentos: FG.FUNDAMENTOS, itensAval: FG.ITENS_AVAL, respAval: FG.RESP_AVAL, pareceres: FG.PARECER, pasta: 'https://drive.google.com/drive/folders/' + r.pasta };
}

function fgDecidir_(q, cfg) {
  const d = q.dados || {};
  const sit = String(d.situacao || '');
  if (FG.STATUS.indexOf(sit) < 0 || sit === 'Recebido') throw Error('Situação inválida.');
  const op = { nome: String(d.opNome || '').trim().slice(0, 120), cargo: String(d.opCargo || '').trim().slice(0, 120), mat: String(d.opMat || '').trim().slice(0, 40) };
  if (!op.nome) throw Error('Informe o nome do servidor que analisou.');
  const fund = (Array.isArray(d.fundamentos) ? d.fundamentos : []).filter(function (k) { return FG.FUNDAMENTOS[k]; });
  const motivo = String(d.motivo || '').trim().slice(0, 2000);
  if (sit === 'Deferido' && !fund.length) throw Error('Para deferir, marque ao menos um fundamento.');
  if (!op.cargo || !op.mat) throw Error('Informe cargo e matrícula de quem ratifica.');
  if ((sit === 'Indeferido' || sit === 'Aguardando complemento') && !motivo) throw Error('Escreva o motivo (ele aparece para o requerente na consulta).');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let r;
  try {
    r = fgLer_(cfg, fgProt_(d.protocolo)).r;
    if (r.situacao === 'Deferido' && sit === 'Deferido' && r.pdf && !d.reemitir) throw Error('Pedido já deferido. A declaração já foi emitida.');
    const ult = (r.avaliacoes || []).slice(-1)[0];
    if (sit === 'Deferido' && (!ult || ult.parecer !== 'favoravel')) throw Error('Para deferir, é preciso uma avaliação técnica com parecer favorável.');
    if (fund.indexOf('visita') >= 0 && !(r.avaliacoes || []).some(function (a) { return a.visita === 'realizada' && a.visitaResultado === 'constatado'; }))
      throw Error('O fundamento "visita técnica" exige uma visita registrada com prejuízo constatado.');
    const antes = r.situacao;
    r.situacao = sit; r.motivo = motivo; r.analisadoPor = op; r.analisadoEm = new Date().toISOString();
    r.fundamentos = fund;
    if (fund.indexOf('m19') >= 0) r.m19Usado = String(d.m19Usado || (r.m19 && r.m19[0] && r.m19[0].protocolo) || r.protM19 || '').toUpperCase().slice(0, 20);
    if (sit === 'Deferido') {
      if (r.pdf && d.reemitir) try { DriveApp.getFileById(r.pdf).setTrashed(true); } catch (x) { }
      r.codigo = r.codigo || fgHex_(4).toUpperCase();
      r.pdf = fgEmitir_(r, cfg);
      fgIncluirCaixa_(r, cfg);
    } else if (antes === 'Deferido' && r.pdf) {
      try { DriveApp.getFileById(r.pdf).setTrashed(true); } catch (x) { }
      r.pdf = '';
      fgRemoverCaixa_(r, cfg);
    }
    if (sit === 'Indeferido') try { DriveApp.getFolderById(r.pasta).moveTo(cfg.indef); } catch (x) { }
    else if (antes === 'Indeferido') try { DriveApp.getFolderById(r.pasta).moveTo(cfg.provas); } catch (x) { }
    r.historico.push({ em: r.analisadoEm, por: op.nome + ' (' + op.cargo + ', mat. ' + op.mat + ')', acao: 'Ratificação: ' + sit + (motivo ? ' – ' + motivo : '') });
    fgGravar_(cfg, r);
  } finally { lock.releaseLock(); }
  try { fgAvisarCidadao_(r); } catch (x) { console.error('E-mail ao cidadão', x); }
  return { protocolo: r.protocolo, situacao: r.situacao, pdf: r.pdf ? 'https://drive.google.com/file/d/' + r.pdf + '/view' : '' };
}

/** Avaliação técnica: o avaliador concorda (ou não) com cada informação, registra a visita técnica e dá o parecer. */
function fgAvaliar_(q, cfg) {
  const d = q.dados || {};
  const t = function (k, n) { return String(d[k] == null ? '' : d[k]).replace(/\s+/g, ' ').trim().slice(0, n || 120); };
  const av = { em: new Date().toISOString(), avaliador: { nome: t('opNome'), cargo: t('opCargo'), mat: t('opMat', 40) }, itens: {},
    visita: ['nao', 'necessaria', 'realizada'].indexOf(d.visita) >= 0 ? d.visita : 'nao',
    parecer: FG.PARECER[d.parecer] ? d.parecer : '', obs: String(d.obs || '').trim().slice(0, 2000) };
  if (!av.avaliador.nome || !av.avaliador.cargo || !av.avaliador.mat) throw Error('Informe nome, cargo e matrícula de quem avaliou.');
  Object.keys(FG.ITENS_AVAL).forEach(function (k) {
    const v = (d.itens || {})[k]; if (!FG.RESP_AVAL[v]) throw Error('Responda todos os itens da avaliação.'); av.itens[k] = v;
  });
  if (av.visita === 'realizada') {
    av.visitaData = /^\d{4}-\d{2}-\d{2}$/.test(t('visitaData', 10)) ? t('visitaData', 10) : '';
    av.visitaResultado = ['constatado', 'nao_constatado'].indexOf(d.visitaResultado) >= 0 ? d.visitaResultado : '';
    av.visitaEquipe = t('visitaEquipe', 200); av.visitaM19 = fgProtM19_(d.visitaM19);
    if (!av.visitaData || !av.visitaResultado) throw Error('Informe a data e o resultado da visita técnica.');
  }
  if (av.visita === 'necessaria') av.parecer = av.parecer || 'inconclusivo';
  if (!av.parecer) throw Error('Escolha o parecer.');
  if (av.parecer === 'favoravel' && (av.itens.residencia === 'discordo' || av.itens.danos === 'discordo')) throw Error('Parecer favorável não combina com "Não concordo" em residência ou danos.');
  if (av.parecer !== 'favoravel' && !av.obs) throw Error('Explique o parecer nas observações.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let r;
  try {
    r = fgLer_(cfg, fgProt_(d.protocolo)).r;
    if (['Deferido', 'Indeferido', 'Cancelado'].indexOf(r.situacao) >= 0) throw Error('Pedido já decidido (' + r.situacao + ').');
    r.avaliacoes = (r.avaliacoes || []).concat([av]);
    r.situacao = av.visita === 'necessaria' ? 'Aguardando vistoria' : 'Aguardando ratificação';
    r.historico.push({ em: av.em, por: av.avaliador.nome + ' (' + av.avaliador.cargo + ', mat. ' + av.avaliador.mat + ')',
      acao: 'Avaliação técnica: parecer ' + FG.PARECER[av.parecer].split(' –')[0].toLowerCase() + (av.visita !== 'nao' ? '; ' + fgTxtVisita_(av) : '') + (av.obs ? ' – ' + av.obs : '') });
    fgGravar_(cfg, r);
  } finally { lock.releaseLock(); }
  try { fgAvisarCidadao_(r); } catch (x) { console.error('E-mail ao cidadão', x); }
  return { protocolo: r.protocolo, situacao: r.situacao };
}
function fgProtM19_(p) { const m = String(p || '').toUpperCase().match(/M19-\d{4}-\d{4}/); return m ? m[0] : ''; }
function fgTxtVisita_(a) {
  if (a.visita === 'necessaria') return 'visita técnica solicitada';
  if (a.visita !== 'realizada') return 'sem visita técnica';
  return 'visita técnica em ' + a.visitaData.split('-').reverse().join('/') + ' – prejuízo ' + (a.visitaResultado === 'constatado' ? 'constatado' : 'não constatado') +
    (a.visitaEquipe ? ' (equipe: ' + a.visitaEquipe + ')' : '') + (a.visitaM19 ? ' – ' + a.visitaM19 : '');
}

function fgVerDeclaracao_(q, cfg) {
  const r = fgLer_(cfg, fgProt_(q.protocolo)).r;
  if (!r.pdf) throw Error('Este pedido não tem declaração emitida.');
  const b = DriveApp.getFileById(r.pdf).getBlob();
  return { nome: b.getName(), pdf: Utilities.base64Encode(b.getBytes()) };
}

function fgCsvCaixa_(q, cfg) { const f = exportarListaCaixa(); return { nome: f.getName(), csv: f.getBlob().getDataAsString(), url: f.getUrl() }; }

/** Teste: gera uma declaração fictícia em 00_Modelo (não usa protocolo nem planilha) e mostra o link no registro. */
function testarDeclaracaoFGTS() {
  const cfg = fgCfg_();
  const pasta = DriveApp.getFolderById(cfg.p.getProperty('FG_RAIZ')).getFoldersByName('00_Modelo').next();
  const r = { protocolo: 'FGTS-TESTE-0000', codigo: 'TESTE', nome: 'Requerente de Teste', cpf: '52998224725', logradouro: 'Rua de Teste',
    numero: '100', complemento: '', bairro: 'Centro', cep: '96800000', fundamentos: ['provas', 'visita'], m19Usado: '',
    analisadoPor: { nome: 'Ratificador de Teste', cargo: 'Cargo', mat: '0' }, analisadoEm: new Date().toISOString(),
    avaliacoes: [{ em: new Date().toISOString(), avaliador: { nome: 'Avaliador de Teste', cargo: 'Cargo', mat: '0' }, visita: 'realizada',
      visitaData: '2026-12-10', visitaResultado: 'constatado', visitaEquipe: 'Equipe de Teste', visitaM19: '' }] };
  const id = fgEmitir_(r, { modelo: cfg.modelo, decl: pasta });
  const f = DriveApp.getFileById(id); f.setName('TESTE – Declaração FGTS (pode apagar).pdf');
  Logger.log('Declaração de teste: ' + f.getUrl());
}

/** Apaga um pedido de TESTE: linha da planilha, registro, pasta de provas, declaração e linha da Lista Caixa (vão para a lixeira do Drive).
 *  Se for o último protocolo do ano, a numeração volta um número. Ex.: excluirTesteFGTS('FGTS-2026-0001') */
function excluirTesteFGTS(protocolo) {
  const cfg = fgCfg_(), prot = fgProt_(protocolo);
  if (!prot) throw Error('Informe o protocolo, ex.: FGTS-2026-0001');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const a = fgLer_(cfg, prot); if (!a) throw Error('Protocolo ' + prot + ' não encontrado.');
    const r = a.r, lixo = [];
    [r.json, r.pdf].forEach(function (id) { if (id) try { DriveApp.getFileById(id).setTrashed(true); lixo.push(id); } catch (x) { } });
    if (r.pasta) try { DriveApp.getFolderById(r.pasta).setTrashed(true); lixo.push('pasta'); } catch (x) { }
    fgRemoverCaixa_(r, cfg);
    cfg.sh.deleteRow(a.row);
    const ano = prot.slice(5, 9), n = Number(prot.slice(-4)), k = 'FG_SEQ_' + ano;
    if (Number(cfg.p.getProperty(k)) === n) cfg.p.setProperty(k, String(n - 1));
    Logger.log('Teste ' + prot + ' excluído (' + lixo.length + ' itens na lixeira). Próximo protocolo: FGTS-' + ano + '-' + ('0000' + (Number(cfg.p.getProperty(k)) + 1)).slice(-4));
  } finally { lock.releaseLock(); }
}
function excluirTesteFGTS_0001() { excluirTesteFGTS('FGTS-2026-0001'); }

/** Gera o CSV da aba "Lista Caixa" na pasta 05_Lista_Caixa (para conferir e copiar para a planilha oficial da Caixa). */
function exportarListaCaixa() {
  const cfg = fgCfg_();
  const v = cfg.caixa.getDataRange().getDisplayValues();
  const csv = v.map(function (l) { return l.map(function (c) { return '"' + String(c).replace(/"/g, '""') + '"'; }).join(';'); }).join('\r\n');
  const nome = 'Lista_Caixa_FGTS_' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HHmm') + '.csv';
  return cfg.listaCaixa.createFile(nome, '﻿' + csv, MimeType.CSV);
}

/* ------------------------------ Conferências ------------------------------ */
function fgConferirM19_(r) {
  try {
    const it = DriveApp.getFilesByName(FG.M19_PLANILHA);
    if (!it.hasNext()) return [];
    const sh = SpreadsheetApp.open(it.next()).getSheetByName('Controle');
    const v = sh.getDataRange().getValues(), cab = v.shift();
    const ix = function (n) { return cab.indexOf(n); };
    const iP = ix('Protocolo'), iE = ix('Endereço'), iB = ix('Bairro/localidade'), iS = ix('Situação'), iN = ix('Solicitante'), iD = ix('Data da vistoria');
    const rua = fgRua_(r.logradouro), num = String(r.numero).replace(/\D/g, '');
    const fora = ['Cancelado', 'Duplicado', 'Excluir (teste)', 'Refazer'];
    const out = [];
    v.forEach(function (l) {
      const prot = String(l[iP] || ''); if (!prot || fora.indexOf(l[iS]) >= 0) return;
      const end = fgNorm_(l[iE]);
      let motivo = '';
      if (r.protM19 && prot.toUpperCase() === r.protM19) motivo = 'protocolo informado';
      else if (rua.length >= 4 && end.indexOf(rua) >= 0) {
        const nums = (String(l[iE]).match(/\d+/g) || []);
        if (num && nums.indexOf(num) >= 0) motivo = 'mesmo endereço';
        else if (!nums.length) motivo = 'mesma rua (sem número no M19)';
      }
      if (motivo) out.push({ protocolo: prot, endereco: String(l[iE]) + (l[iB] ? ' – ' + l[iB] : ''), situacao: String(l[iS] || ''),
        solicitante: String(l[iN] || ''), data: l[iD] instanceof Date ? fgD_(l[iD]) : String(l[iD] || ''), motivo: motivo });
    });
    return out.slice(0, 10);
  } catch (e) { console.error('Conferência M19', e); return [{ erro: 'Não foi possível ler a planilha do M19: ' + e.message }]; }
}

function fgConferirAreas_(r, cfg) {
  const last = cfg.areas.getLastRow(); if (last < 2) return [];
  const v = cfg.areas.getRange(2, 1, last - 1, FG.AREAS.length).getValues();
  const rua = fgRua_(r.logradouro), num = Number(String(r.numero).replace(/\D/g, '')) || 0;
  const out = [];
  v.forEach(function (l) {
    const ruaL = fgRua_(l[0]); if (!ruaL) return;
    const cepL = String(l[4] || '').replace(/\D/g, '');
    const mesmaRua = ruaL === rua || (ruaL.length >= 6 && (rua.indexOf(ruaL) >= 0 || ruaL.indexOf(rua) >= 0));
    if (!mesmaRua && !(cepL && cepL === r.cep && cepL.slice(-3) !== '000')) return;
    const ini = Number(l[2]) || 0, fim = Number(l[3]) || 0;
    const dentro = (!ini && !fim) || (num && num >= (ini || 0) && num <= (fim || Infinity));
    out.push({ trecho: l[0] + (ini || fim ? ' (nº ' + (ini || '…') + ' a ' + (fim || '…') + ')' : ' (rua inteira)') + (l[1] ? ' – ' + l[1] : ''),
      dentro: !!dentro, obs: String(l[5] || '') });
  });
  return out.slice(0, 10);
}

/* ------------------------------ Lista Caixa ------------------------------ */
function fgIncluirCaixa_(r, cfg) {
  fgRemoverCaixa_(r, cfg);
  const chave = [r.cep, fgRua_(r.logradouro), String(r.numero).replace(/\D/g, ''), fgNorm_(r.complemento)].join('|');
  const last = cfg.caixa.getLastRow();
  if (last >= 2) {
    const v = cfg.caixa.getRange(2, 1, last - 1, FG.CAIXA.length).getValues();
    if (v.some(function (l) { return [String(l[2]).replace(/\D/g, ''), fgRua_(l[3]), String(l[4]).replace(/\D/g, ''), fgNorm_(l[5])].join('|') === chave; })) return;
  }
  cfg.caixa.appendRow(['RS', 'Santa Cruz do Sul', r.cep, r.logradouro, r.numero, r.complemento, r.bairro, r.protocolo,
    r.fundamentos.map(function (k) { return FG.FUNDAMENTOS[k]; }).join('; '), new Date()]);
}
function fgRemoverCaixa_(r, cfg) {
  const last = cfg.caixa.getLastRow(); if (last < 2) return;
  const v = cfg.caixa.getRange(2, 8, last - 1, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === r.protocolo) cfg.caixa.deleteRow(i + 2);
}

/* ------------------------------ Declaração ------------------------------ */
function fgCriarModelo_(pasta) {
  const doc = DocumentApp.create('FGTS – Modelo da Declaração (não apagar)');
  DriveApp.getFileById(doc.getId()).moveTo(pasta);
  const body = doc.getBody();
  body.setPageWidth(595.28).setPageHeight(841.89).setMarginLeft(51).setMarginRight(51).setMarginTop(30).setMarginBottom(36);
  const h = doc.addHeader();
  const t = h.appendTable([['', '', '']]);
  t.setBorderWidth(0); t.setColumnWidth(0, 72); t.setColumnWidth(1, FG.W - 144); t.setColumnWidth(2, 72);
  const logo = function (cell, arq, alin) {
    const blob = UrlFetchApp.fetch(FG.LOGOS + arq).getBlob();
    const p = cell.getChild(0).asParagraph(); p.setAlignment(alin);
    const im = p.appendInlineImage(blob); const k = 57 / im.getHeight();
    im.setHeight(57).setWidth(Math.round(im.getWidth() * k));
  };
  logo(t.getCell(0, 0), 'Brasao_Santa_Cruz_do_Sul.png', DocumentApp.HorizontalAlignment.LEFT);
  logo(t.getCell(0, 2), 'Logo_Defesa_Civil_Santa_Cruz_do_Sul.png', DocumentApp.HorizontalAlignment.RIGHT);
  const c = t.getCell(0, 1); c.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
  const l1 = c.getChild(0).asParagraph(); l1.setText('PREFEITURA MUNICIPAL DE SANTA CRUZ DO SUL');
  const l2 = c.appendParagraph('Secretaria Municipal de Segurança e Trânsito – SEST');
  const l3 = c.appendParagraph('Coordenadoria Municipal de Proteção e Defesa Civil – COMPDEC');
  [l1, l2, l3].forEach(function (p, i) { p.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setSpacingAfter(0).setSpacingBefore(0); fgEstilo_(p, i ? 9 : 10.5, !i); });
  h.getChild(0).asParagraph().editAsText().setFontSize(1);
  const f = doc.addFooter();
  const fp = f.getChild(0).asParagraph();
  fp.setText('SEST – Parque da Oktoberfest, Rua Galvão Costa, 755 – Centro, Santa Cruz do Sul/RS · {{RODAPE}}');
  fp.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  fgEstilo_(fp, 7.5, false, '#444444');
  body.getChild(0).asParagraph().setText('Modelo do FGTS Calamidade. Não edite este documento.');
  doc.saveAndClose();
  return doc.getId();
}

function fgEmitir_(r, cfg) {
  const copia = DriveApp.getFileById(cfg.modelo).makeCopy('Declaração FGTS ' + r.protocolo + ' – ' + r.nome, cfg.decl);
  const doc = DocumentApp.openById(copia.getId());
  doc.getFooter().replaceText('\\{\\{RODAPE\\}\\}', 'Pedido ' + r.protocolo + ' · Código de verificação ' + r.codigo);
  const b = doc.getBody(); b.clear();
  const H = DocumentApp.HorizontalAlignment;
  const par = function (txt, tam, neg, al, depois) {
    const p = b.appendParagraph(txt); fgEstilo_(p, tam || 11, !!neg); p.setAlignment(al || H.JUSTIFY).setSpacingAfter(depois == null ? 8 : depois).setLineSpacing(1.25); return p;
  };
  par('DECLARAÇÃO DE RESIDÊNCIA EM ÁREA AFETADA', 14, true, H.CENTER, 2);
  par('Saque do FGTS – modalidade calamidade (Lei nº 8.036/1990, art. 20, XVI; Decreto nº 5.113/2004)', 9.5, false, H.CENTER, 18);
  const comp = r.complemento ? ', ' + r.complemento : '';
  const p1 = par('A Coordenadoria Municipal de Proteção e Defesa Civil de Santa Cruz do Sul/RS DECLARA, para fins de comprovação de endereço junto à Caixa Econômica Federal, que ' +
    r.nome.toUpperCase() + ', inscrito(a) no CPF sob o nº ' + fgCpfFmt_(r.cpf) + ', reside no imóvel situado na ' + r.logradouro + ', nº ' + r.numero + comp +
    ', bairro/localidade ' + r.bairro + ', CEP ' + r.cep.replace(/(\d{5})(\d{3})/, '$1-$2') + ', em Santa Cruz do Sul/RS, localizado em área atingida pelo ' +
    FG.EVENTO + ', objeto do ' + FG.DECRETO + ', reconhecido pela ' + FG.PORTARIA + '.');
  p1.editAsText().setBold(p1.getText().indexOf(r.nome.toUpperCase()), p1.getText().indexOf(r.nome.toUpperCase()) + r.nome.length - 1, true);
  par('A presente declaração foi emitida após análise do pedido nº ' + r.protocolo + ', com o(s) seguinte(s) fundamento(s):', 11, false, H.JUSTIFY, 4);
  r.fundamentos.forEach(function (k) {
    const li = b.appendListItem(FG.FUNDAMENTOS[k] + (k === 'm19' && r.m19Usado ? ' (protocolo ' + r.m19Usado + ')' : '') + '.');
    fgEstilo_(li, 11, false); li.setGlyphType(DocumentApp.GlyphType.BULLET).setSpacingAfter(2);
  });
  par(' ', 6, false, H.LEFT, 0);
  par('Esta declaração atesta exclusivamente a localização do imóvel em área afetada pelo desastre e não substitui a análise da Caixa Econômica Federal quanto ao direito ao saque. O requerente declarou, sob as penas da lei (art. 299 do Código Penal), a veracidade das informações prestadas.', 10, false, H.JUSTIFY, 18);
  const meses = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  const hoje = new Date(Utilities.formatDate(new Date(), 'America/Sao_Paulo', "yyyy-MM-dd'T'12:00:00"));
  par('Santa Cruz do Sul, ' + hoje.getDate() + ' de ' + meses[hoje.getMonth()] + ' de ' + hoje.getFullYear() + '.', 11, false, H.RIGHT, 48);
  par('_____________________________________________', 11, false, H.CENTER, 0);
  par(FG.COORD[0], 11, true, H.CENTER, 0);
  par(FG.COORD[1], 10, false, H.CENTER, 0);
  par(FG.COORD[2], 10, false, H.CENTER, 22);
  const a = r.analisadoPor || {};
  const av = (r.avaliacoes || []).slice(-1)[0] || { avaliador: {} };
  const vis = (r.avaliacoes || []).filter(function (x) { return x.visita === 'realizada'; }).slice(-1)[0];
  [['Avaliação técnica', av.avaliador, av.em], ['Ratificação', a, r.analisadoEm]].forEach(function (l) {
    par(l[0] + ': ' + (l[1].nome || '—') + (l[1].cargo ? ' – ' + l[1].cargo : '') + (l[1].mat ? ' (matrícula ' + l[1].mat + ')' : '') + (l[2] ? ', em ' + fgDh_(l[2]) : '') + '.', 8.5, false, H.LEFT, 0)
      .editAsText().setForegroundColor('#444444');
  });
  if (vis) par('Visita técnica: ' + fgTxtVisita_(vis).replace(/^visita técnica /, '') + '.', 8.5, false, H.LEFT, 0).editAsText().setForegroundColor('#444444');
  const p0 = b.getChild(0);   // parágrafo vazio que sobra do clear()
  if (b.getNumChildren() > 1 && p0.getType() === DocumentApp.ElementType.PARAGRAPH && !p0.asParagraph().getText()) p0.removeFromParent();
  doc.saveAndClose();
  const pdf = cfg.decl.createFile(copia.getAs(MimeType.PDF).setName('Declaracao_FGTS_' + r.protocolo + '.pdf'));
  copia.setTrashed(true);
  return pdf.getId();
}
function fgEstilo_(p, tam, neg, cor) { const t = p.editAsText(); t.setFontFamily('Arial').setFontSize(tam).setBold(!!neg); if (cor) t.setForegroundColor(cor); return p; }

/* ------------------------------ Avisos por e-mail ------------------------------ */
function fgAvisar_(r, pasta) {
  const esc = function (v) { return String(v == null || v === '' ? '—' : v).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const lin = [['Protocolo', r.protocolo], ['Requerente', r.nome], ['Telefone', r.telefone], ['Caixa', r.caixa + (r.caixaMotivo ? ' – ' + r.caixaMotivo : '')], ['Endereço', fgEndereco_(r)], ['Localização', (r.origemLocal || '') + (r.lat != null ? ' ' + r.lat + ', ' + r.lon : '')], ['Vínculo', r.vinculo],
    ['Danos', r.danos.join('; ')], ['Protocolo M19 informado', r.protM19], ['Conferência M19', fgTxtM19_(r.m19)],
    ['Lista de áreas', fgTxtLista_(r.lista)], ['Arquivos', r.arquivos.length]];
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px"><h2 style="color:#1f2f6b;margin:0 0 8px">Novo pedido – FGTS Calamidade – ' + esc(r.protocolo) + '</h2>' +
    '<table style="border-collapse:collapse">' + lin.map(function (l) { return '<tr><td style="padding:5px 9px;background:#edf2f6;font-weight:bold;border:1px solid #ccc">' + l[0] + '</td><td style="padding:5px 9px;border:1px solid #ccc">' + esc(l[1]) + '</td></tr>'; }).join('') +
    '</table><p>' + (fgMapa_(r) ? '<a href="' + esc(fgMapa_(r)) + '">Abrir local no mapa</a> · ' : '') + '<a href="' + pasta.getUrl() + '">Provas no Drive</a></p><p style="font-size:12px;color:#666">Analise pelo Painel de Análise do FGTS. CPF omitido neste aviso (LGPD).</p></div>';
  MailApp.sendEmail(FG.EMAIL_AVISO, 'FGTS Calamidade – ' + r.protocolo + ' – ' + r.bairro, 'Novo pedido ' + r.protocolo, { htmlBody: html, name: 'FGTS Calamidade – Defesa Civil SCS' });
}
function fgAvisarCidadao_(r) {
  if (!r.email) return;
  const txt = {
    'Deferido': 'A Defesa Civil confirmou o prejuízo no seu imóvel. Seu endereço será incluído na relação complementar de áreas afetadas enviada à Caixa. A declaração segue em anexo: guarde-a e, quando a Caixa liberar, faça novo pedido no App FGTS (prazo: ' + FG.PRAZO + ').',
    'Aguardando vistoria': 'A Defesa Civil fará uma visita técnica ao seu imóvel. A equipe poderá entrar em contato pelo telefone informado.',
    'Indeferido': 'Seu pedido foi INDEFERIDO. Motivo: ' + r.motivo,
    'Aguardando complemento': 'Seu pedido precisa de complemento: ' + r.motivo + '\nEnvie pelo mesmo endereço do formulário, na aba "Consultar pedido".'
  }[r.situacao];
  if (!txt) return;
  const opc = { name: 'Defesa Civil de Santa Cruz do Sul' };
  if (r.situacao === 'Deferido' && r.pdf) opc.attachments = [DriveApp.getFileById(r.pdf).getBlob()];
  MailApp.sendEmail(r.email, 'Pedido ' + r.protocolo + ' – Declaração para saque do FGTS – ' + r.situacao,
    'Olá, ' + r.nome + '.\n\n' + txt + '\n\nProtocolo: ' + r.protocolo + '\nDefesa Civil de Santa Cruz do Sul', opc);
}

/* ------------------------------ Armazenamento ------------------------------ */
function fgLer_(cfg, prot) {
  const row = fgLinha_(cfg.sh, prot); if (!row) return null;
  const id = String(cfg.sh.getRange(row, FGCOL['Registro (JSON)']).getValue() || '').match(/[-\w]{25,}/);
  if (!id) return null;
  const r = JSON.parse(DriveApp.getFileById(id[0]).getBlob().getDataAsString());
  r.situacao = cfg.sh.getRange(row, FGCOL['Situação']).getValue() || r.situacao;   // planilha manda
  return { r: r, row: row };
}
function fgGravar_(cfg, r) {
  DriveApp.getFileById(r.json).setContent(JSON.stringify(r));
  fgEscreverLinha_(cfg, fgLinha_(cfg.sh, r.protocolo), r);
}
function fgEscreverLinha_(cfg, row, r) {
  const a = r.analisadoPor || {};
  const vals = [r.protocolo, new Date(r.recebidoEm), r.nome, fgCpfFmt_(r.cpf), r.telefone, r.email, r.logradouro, r.numero, r.complemento,
    r.bairro, r.cep, r.vinculo, (r.danos || []).join('; '), r.protM19, fgTxtM19_(r.m19), fgTxtLista_(r.lista), (r.arquivos || []).length,
    r.situacao, (r.fundamentos || []).map(function (k) { return FG.FUNDAMENTOS[k]; }).join('; '), r.motivo || '', a.nome || '',
    r.analisadoEm ? new Date(r.analisadoEm) : '', r.pdf ? 'https://drive.google.com/file/d/' + r.pdf + '/view' : '',
    'https://drive.google.com/drive/folders/' + r.pasta, r.json ? 'https://drive.google.com/file/d/' + r.json + '/view' : '', fgMapa_(r), [r.caixa, r.caixaData ? r.caixaData.split('-').reverse().join('/') : '', r.caixaMotivo].filter(Boolean).join(' – ')];
  const av = (r.avaliacoes || []).slice(-1)[0];
  vals.push(av ? FG.PARECER[av.parecer] : '', av ? av.avaliador.nome + ' – ' + av.avaliador.cargo + ' (mat. ' + av.avaliador.mat + ')' : '', av ? new Date(av.em) : '',
    av ? Object.keys(FG.ITENS_AVAL).map(function (k) { return FG.ITENS_AVAL[k] + ': ' + FG.RESP_AVAL[av.itens[k]]; }).join('; ') : '', av ? fgTxtVisita_(av) : '');
  cfg.sh.getRange(row, 1, 1, vals.length).setValues([vals]);
}
/* Envio em partes (fotos, vídeos e PDF): o navegador manda pedaços de 4 MB que vão direto para o Drive. */
const FG_TIPOS = /^(image\/(jpeg|png|heic|heif|webp)|video\/(mp4|quicktime|3gpp|webm|x-matroska|x-msvideo)|application\/pdf)$/;
function fgUpIni_(q, cfg) {
  const tipo = String(q.tipo || '').toLowerCase(), tam = Number(q.tamanho) || 0;
  if (!FG_TIPOS.test(tipo)) throw Error('Formato não aceito: envie fotos, vídeos (MP4/MOV) ou PDF.');
  const max = /^video\//.test(tipo) ? 200 * 1048576 : 20 * 1048576;
  if (!tam || tam > max) throw Error('Arquivo muito grande (máximo ' + (max / 1048576) + ' MB por ' + (/^video\//.test(tipo) ? 'vídeo' : 'arquivo') + ').');
  const cache = CacheService.getScriptCache(), ip = 'FG_UPN_' + String(q.envio || '').slice(0, 60);
  const n = Number(cache.get(ip) || 0); if (n >= 30) throw Error('Limite de arquivos por pedido atingido.'); cache.put(ip, String(n + 1), 21600);
  const nome = 'tmp_' + Utilities.getUuid() + '_' + String(q.nome || 'arquivo').replace(/[^\w.() -]/g, '').slice(-60);
  const resp = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': tipo, 'X-Upload-Content-Length': String(tam) },
    payload: JSON.stringify({ name: nome, parents: [cfg.temp.getId()] })
  });
  const sess = resp.getHeaders()['Location'] || resp.getHeaders()['location'];
  if (resp.getResponseCode() !== 200 || !sess) throw Error('O Drive recusou o envio. Tente novamente.');
  const token = Utilities.getUuid();
  cache.put('FG_UP_' + token, JSON.stringify({ s: sess, t: tam, tipo: tipo, nome: String(q.nome || '').slice(0, 80) }), 21600);
  return { token: token };
}
function fgUpParte_(q, cfg) {
  const cache = CacheService.getScriptCache(), k = 'FG_UP_' + String(q.token || '');
  const u = JSON.parse(cache.get(k) || 'null'); if (!u) throw Error('Envio expirado. Selecione o arquivo novamente.');
  const bytes = Utilities.base64Decode(String(q.b64 || '')), ini = Number(q.inicio) || 0, fim = ini + bytes.length - 1;
  if (!bytes.length || fim >= u.t) throw Error('Parte inválida do arquivo.');
  const resp = UrlFetchApp.fetch(u.s, { method: 'put', payload: bytes, contentType: u.tipo, muteHttpExceptions: true,
    headers: { 'Content-Range': 'bytes ' + ini + '-' + fim + '/' + u.t } });
  const c = resp.getResponseCode();
  if (c === 308) return { recebido: fim + 1 };
  if (c === 200 || c === 201) {
    const id = JSON.parse(resp.getContentText()).id;
    cache.put('FG_UPOK_' + q.token, JSON.stringify({ id: id, tipo: u.tipo, nome: u.nome }), 21600);
    return { recebido: u.t, pronto: true };
  }
  throw Error('Falha ao gravar parte do arquivo (' + c + '). Tente novamente.');
}
function fgArquivos_(lista, cfg) {
  lista = Array.isArray(lista) ? lista : [];
  if (lista.length > 30) throw Error('Anexe no máximo 30 arquivos.');
  const cache = CacheService.getScriptCache(), temp = cfg.temp.getId();
  return lista.map(function (a) {
    const u = JSON.parse(cache.get('FG_UPOK_' + String(a && a.token || '')) || 'null');
    if (!u) throw Error('Um dos arquivos não terminou de enviar. Envie novamente.');
    const f = DriveApp.getFileById(u.id), pais = f.getParents();
    if (!pais.hasNext() || pais.next().getId() !== temp) throw Error('Arquivo inválido.');
    return { f: f, tipo: u.tipo, nome: u.nome, cat: String(a.cat || '').slice(0, 30) };
  });
}
function fgSalvar_(arquivos, pasta, prot, etapa) {
  return arquivos.map(function (a, i) {
    const ext = (a.nome.match(/\.[A-Za-z0-9]{2,5}$/) || [a.tipo === 'application/pdf' ? '.pdf' : /^video/.test(a.tipo) ? '.mp4' : '.jpg'])[0].toLowerCase();
    const nome = prot + '_' + etapa + '_' + ('0' + (i + 1)).slice(-2) + (a.cat ? '_' + a.cat.replace(/\s+/g, '-') : '') + ext;
    a.f.setName(nome); a.f.moveTo(pasta);
    return { id: a.f.getId(), nome: nome + (a.nome ? ' (' + a.nome + ')' : ''), tipo: a.tipo, cat: a.cat, tamanho: a.f.getSize() };
  });
}
/** Requerimento assinado pelo cidadão (PDF na pasta de provas). */
function fgRequerimento_(r, pasta, ass) {
  const esc = function (v) { return String(v == null ? '' : v).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const img = function (arq) { try { return 'data:image/png;base64,' + Utilities.base64Encode(UrlFetchApp.fetch(FG.LOGOS + arq).getBlob().getBytes()); } catch (e) { return ''; } };
  const lin = [['Protocolo', r.protocolo], ['Recebido em', fgDh_(r.recebidoEm)], ['Nome', r.nome], ['CPF', fgCpfFmt_(r.cpf)], ['Telefone', r.telefone], ['E-mail', r.email],
    ['Endereço do imóvel', fgEndereco_(r)],
    ['Localização', (r.lat != null ? r.lat + ', ' + r.lon + ' (' + r.origemLocal + (r.precisao ? ', precisão de ' + r.precisao + ' m' : '') + ')' : r.origemLocal) + (fgMapa_(r) ? '\n' + fgMapa_(r) : '')],
    ['Vínculo com o imóvel', r.vinculo + (r.resideDesde ? ' – reside desde ' + r.resideDesde : '')],
    ['Pedido na Caixa', [r.caixa, r.caixaData ? 'em ' + r.caixaData.split('-').reverse().join('/') : '', r.caixaNum ? 'nº ' + r.caixaNum : '', r.caixaMotivo].filter(Boolean).join(' – ')],
    ['Atendido pela Defesa Civil no evento', r.atendido === 'sim' ? 'Sim' + (r.protM19 ? ' – ' + r.protM19 : '') : 'Não'],
    ['Danos informados', (r.danos || []).join('; ')], ['Relato', r.relato], ['Protocolo M19 informado', r.protM19 || '—'],
    ['Arquivos anexados', (r.arquivos || []).length + ' (' + (r.arquivos || []).filter(function (a) { return /^video/.test(a.tipo); }).length + ' vídeo(s))']];
  const html = '<html><body style="font-family:Arial;font-size:11pt;color:#111">' +
    '<table style="width:100%"><tr><td style="width:80px"><img src="' + img('Brasao_Santa_Cruz_do_Sul.png') + '" style="height:64px"></td>' +
    '<td style="text-align:center"><b>PREFEITURA MUNICIPAL DE SANTA CRUZ DO SUL</b><br><span style="font-size:9pt">Secretaria Municipal de Segurança e Trânsito – SEST<br>Coordenadoria Municipal de Proteção e Defesa Civil – COMPDEC</span></td>' +
    '<td style="width:80px;text-align:right"><img src="' + img('Logo_Defesa_Civil_Santa_Cruz_do_Sul.png') + '" style="height:64px"></td></tr></table>' +
    '<h3 style="text-align:center;margin:14px 0 4px">REQUERIMENTO DE VERIFICAÇÃO DE IMÓVEL ATINGIDO</h3>' +
    '<p style="text-align:center;font-size:9pt;margin:0 0 10px">Saque do FGTS negado – inclusão na relação complementar de áreas afetadas – ' + esc(FG.EVENTO) + '</p>' +
    '<table style="width:100%;border-collapse:collapse;font-size:10pt">' + lin.map(function (l) { return '<tr><td style="border:1px solid #bbb;padding:4px;background:#eef2f7;width:30%"><b>' + l[0] + '</b></td><td style="border:1px solid #bbb;padding:4px;white-space:pre-wrap">' + esc(l[1]) + '</td></tr>'; }).join('') + '</table>' +
    '<h4 style="margin:14px 0 4px;text-align:center">DECLARAÇÃO DE VERACIDADE E RESPONSABILIDADE</h4>' +
    '<p style="text-align:justify;font-size:10pt;margin:4px 0">Eu, <b>' + esc(r.nome) + '</b>, CPF ' + fgCpfFmt_(r.cpf) + ', DECLARO, sob as penas da lei, que:</p>' +
    '<ol style="font-size:10pt;text-align:justify;margin:2px 0 8px;padding-left:22px">' + FG_DECLARACAO.map(function (t) { return '<li style="margin:2px 0">' + esc(t) + '</li>'; }).join('') + '</ol>' +
    '<p style="font-size:10pt;margin:4px 0">Li esta declaração, concordei com cada item e assino abaixo.</p>' +
    '<div style="text-align:center;margin-top:10px"><img src="' + ass + '" style="height:90px"><br>______________________________________<br><b>' + esc(r.nome) + '</b><br>' +
    '<span style="font-size:9pt">Assinado na tela do celular em ' + fgDh_(r.assinadoEm) + '</span></div></body></html>';
  return pasta.createFile(Utilities.newBlob(html, 'text/html', 'x.html').getAs(MimeType.PDF).setName(r.protocolo + '_Requerimento_assinado.pdf')).getId();
}
/** A cada hora: salva a planilha de controle em Excel na pasta 06_Planilha_Excel (vai para o servidor da Prefeitura). */
function exportarPlanilhaFGTS() {
  const cfg = fgCfg_();
  const pasta = DriveApp.getFolderById(cfg.p.getProperty('FG_XLSX'));
  const resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + cfg.ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) throw Error('Falha ao exportar a planilha (' + resp.getResponseCode() + ').');
  const nome = 'FGTS_Controle_de_Pedidos.xlsx', blob = resp.getBlob().setName(nome);
  const it = pasta.getFilesByName(nome);
  if (it.hasNext()) {
    const f = it.next();
    UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files/' + f.getId() + '?uploadType=media', { method: 'patch',
      contentType: MimeType.MICROSOFT_EXCEL, payload: blob.getBytes(), headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
  } else pasta.createFile(blob);
}

/** Gatilho diário opcional: apaga envios abandonados com mais de 2 dias. */
function limparEnviosAbandonados() {
  const it = fgCfg_().temp.getFiles(), lim = Date.now() - 2 * 864e5;
  while (it.hasNext()) { const f = it.next(); if (f.getDateCreated().getTime() < lim) f.setTrashed(true); }
}
function fgProximo_(p) {
  const ano = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy'), k = 'FG_SEQ_' + ano;
  const n = Number(p.getProperty(k) || 0) + 1; p.setProperty(k, String(n));
  return 'FGTS-' + ano + '-' + ('0000' + n).slice(-4);
}
function fgLinha_(sh, prot) {
  if (!prot || sh.getLastRow() < 2) return 0;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).toUpperCase() === prot) return i + 2;
  return 0;
}
function fgPorCpf_(sh, cpf) {
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, FG.CABEC.length).getValues();
  const l = v.find(function (x) { return String(x[FGCOL['CPF'] - 1]).replace(/\D/g, '') === cpf && ['Indeferido', 'Cancelado'].indexOf(x[FGCOL['Situação'] - 1]) < 0; });
  return l ? { protocolo: l[0], situacao: l[FGCOL['Situação'] - 1] } : null;
}

/* ------------------------------ Utilitários ------------------------------ */
function fgProt_(p) { const m = String(p || '').toUpperCase().match(/FGTS-\d{4}-\d{4}/); return m ? m[0] : ''; }
function fgCpf_(c) {
  const d = String(c || '').replace(/\D/g, '');
  if (d.length !== 11 || /^(\d)\1+$/.test(d)) return '';
  const dv = function (n) { let s = 0; for (let i = 0; i < n; i++) s += Number(d[i]) * (n + 1 - i); const r = (s * 10) % 11; return r === 10 ? 0 : r; };
  return dv(9) === Number(d[9]) && dv(10) === Number(d[10]) ? d : '';
}
function fgCpfFmt_(c) { return String(c).replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4'); }
function fgNorm_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); }
function fgRua_(s) { return fgNorm_(s).replace(/^(rua|r|avenida|av|travessa|tv|estrada|est|rodovia|rod|beco|alameda|al|linha|praca|pc)\s+/, '').replace(/\b(de|da|do|das|dos)\b/g, ' ').replace(/\s+/g, ' ').trim(); }
function fgMapa_(r) { return r.linkLocal || (r.lat != null ? 'https://maps.google.com/?q=' + r.lat + ',' + r.lon : ''); }
function fgEndereco_(r) { return r.logradouro + ', ' + r.numero + (r.complemento ? ', ' + r.complemento : '') + ' – ' + r.bairro + ' – CEP ' + r.cep; }
function fgTxtM19_(m) { if (!m || !m.length) return 'Sem registro'; if (m[0].erro) return m[0].erro; return m.map(function (x) { return x.protocolo + ' (' + x.motivo + ', ' + x.situacao + ')'; }).join('; '); }
function fgTxtLista_(l) { if (!l || !l.length) return 'Fora da lista'; return l.some(function (x) { return x.dentro; }) ? 'Na lista: ' + l.filter(function (x) { return x.dentro; })[0].trecho : 'Mesma rua, fora do trecho'; }
function fgDh_(s) { return s ? Utilities.formatDate(new Date(s), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : ''; }
function fgD_(s) { return Utilities.formatDate(new Date(s), 'America/Sao_Paulo', 'dd/MM/yyyy'); }
function fgHex_(n) { return Utilities.getUuid().replace(/-/g, '').concat(Utilities.getUuid().replace(/-/g, '')).slice(0, n * 2); }
