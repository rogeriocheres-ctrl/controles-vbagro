/**
 * CONTROLES VB AGRO — SERVIDOR
 * Fazenda Fortaleza do Guaporé · Confinamento Galerinha
 * Google Planilhas + Apps Script. Recebe os lançamentos do app "Controles VB Agro".
 * Totalmente separado do app de Controle de Mortes.
 *
 * Abas (criadas sozinhas):
 *   Config                -> PIN, senha do administrador e ajustes
 *   Colaboradores         -> quem pode usar o app (coluna Atividades: em branco = todas)
 *   Animais               -> base de animais ATIVOS (vem da pasta "Atualizar ativo" do Drive)
 *   Transferencias        -> cada animal transferido / rejeitado
 *   Destinos              -> lista de destinos que aparece no app
 *   Motivos_Transferencia -> lista de motivos que aparece no app
 *   Historico_Ativo       -> registro de cada atualização da base
 *
 * Primeiro uso: no editor, selecione a função "configurarSistema" e clique em Executar.
 */

const ABA = {
  CONFIG: 'Config',
  COLAB: 'Colaboradores',
  ANIMAIS: 'Animais',
  TEMP: 'Animais_importando',
  TRANSF: 'Transferencias',
  DESTINOS: 'Destinos',
  MOTIVOS_T: 'Motivos_Transferencia',
  HIST: 'Historico_Ativo'
};

const COLAB_PADRAO = [
  ['Fabiane', '', 'Gerente', 'SIM', ''],
  ['Rogerio', '', 'Encarregado', 'SIM', ''],
  ['Laiza', '', 'Zootecnista', 'SIM', ''],
  ['Crys', '', 'Zootecnista', 'SIM', ''],
  ['Juscelino', 'Manão', 'Capataz geral', 'SIM', ''],
  ['Douglas Rafael', 'Doglão', 'Vaqueiro', 'SIM', ''],
  ['Arlei', 'Cacerense', 'Vaqueiro', 'SIM', '']
];

const CONFIG_PADRAO = [
  ['NOME_FAZENDA', 'Fazenda Fortaleza do Guaporé', 'Nome da fazenda'],
  ['PIN_ACESSO', '', 'Código que o colaborador digita para entrar. Em branco = sem código'],
  ['SENHA_ADMIN', '', 'Senha do administrador (relatórios)'],
  ['TEMPO_BLOQUEIO_MIN', '5', 'Minutos sem uso para o app bloquear e pedir o PIN e "Quem está usando?". 0 = nunca'],
  ['EMAIL_AVISOS', 'rogeriocheres@gmail.com', 'E-mail(s) que recebem os avisos de atualização do ativo (separe por vírgula)'],
  ['COPIAS_GUARDAR', '30', 'Quantas cópias de segurança diárias manter'],
  ['LINK_APP', 'https://rogeriocheres-ctrl.github.io/controles-vbagro/', 'Endereço do app'],
  ['COLUNA_BRINCO', '', 'Nome da coluna do brinco na base. Em branco = automático'],
  ['PASTA_FOTOS_ID', '', 'Pasta das fotos (criada sozinha, não mexer)'],
  ['PASTA_ATIVO_ID', '', 'Pasta "Atualizar ativo" (criada sozinha, não mexer)'],
  ['PASTA_COPIAS_ID', '', 'Pasta das cópias de segurança (criada sozinha, não mexer)']
];

const CAB_TRANSF = ['ID', 'Transferência', 'Lançado em', 'Sincronizado em', 'Data', 'Fazenda', 'SISBOV', 'Local atual',
  'Destino', 'Motivo', 'Observação', 'Colaborador', 'Foto', 'Situação na base', 'Dados do animal'];
const CT = {}; CAB_TRANSF.forEach((h, i) => CT[h] = i);
const DESTINOS_PADRAO = ['REJEIÇÃO', 'REFUGOS VB AGRO', 'FUNDO CURRAL', 'ENFERMARIA'];
const MOTIVOS_T_PADRAO = ['Machucado', 'Magro / refugo de cocho', 'Doente', 'Mancando', 'Outro'];

const NOMES_BRINCO = ['brinco sisbov', 'sisbov', 'brinco', 'numero', 'n°', 'nº', 'codigo', 'identificacao', 'animal'];

const FORMATO_GESTAO = [
  ['sisbov', 'Brinco SISBOV'], ['categoria_animal', 'Categoria'], ['raca', 'Raça'], ['era', 'Era (meses)'],
  ['local_atual', 'Lote / Local'], ['retiro_atual', 'Retiro'], ['ultimo_peso', 'Último peso (kg)'],
  ['dt_ultimo_peso', 'Data último peso'], ['sistema_produtivo', 'Sistema'], ['rebanho', 'Rebanho'],
  ['dt_entrada', 'Entrada'], ['dt_nascimento', 'Nascimento'], ['animal_id', 'ID animal'], ['chip', 'Chip'],
  ['fazenda', 'Fazenda']
];

/* ============================== ENTRADA ============================== */

function doGet() {
  return json_({ ok: true, dados: { sistema: 'Controles VB Agro', status: 'servidor no ar' } });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const acoes = {
      iniciar: () => iniciar(req.pin),
      base: () => baixarBase(req.pin, req.versao),
      registrarRefugo: () => registrarTransferencia(req.pin, req.dados),
      registrarTransferencia: () => registrarTransferencia(req.pin, req.dados),
      transferencias: () => listarTransferencias(req.pin),
      fotos: () => fotos(req.pin, req.ids),
      verificarAdmin: () => { checarAdmin_(req.senha); return true; }
    };
    if (!acoes[req.acao]) throw new Error('Ação desconhecida: ' + req.acao);
    return json_({ ok: true, dados: acoes[req.acao]() });
  } catch (err) {
    return json_({ ok: false, erro: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ============================ CONFIGURAÇÃO =========================== */

/** Rode uma vez no editor: cria abas, pastas, senha e os agendamentos. */
function configurarSistema() {
  const ss = SpreadsheetApp.getActive();
  const cfg = garantirConfig_();
  if (!cfg.SENHA_ADMIN) salvarConfig_('SENHA_ADMIN', String(Math.floor(100000 + Math.random() * 900000)));
  garantirColaboradores_();
  abaTransf_();
  lerLista_(ABA.DESTINOS, 'Destino', DESTINOS_PADRAO);
  lerLista_(ABA.MOTIVOS_T, 'Motivo', MOTIVOS_T_PADRAO);
  const an = obterOuCriarAba_(ss, ABA.ANIMAIS);
  if (an.getLastRow() === 0) an.getRange(1, 1, 1, 2).setValues([['Brinco SISBOV', 'Lote / Local']]).setFontWeight('bold');
  const h = obterOuCriarAba_(ss, ABA.HIST);
  if (h.getLastRow() === 0) h.getRange(1, 1, 1, 4).setValues([['Data', 'Arquivo', 'Animais na base', 'Origem']]).setFontWeight('bold');
  pastaConfig_('PASTA_FOTOS_ID', 'Controles VB Agro - Fotos');
  pastaConfig_('PASTA_ATIVO_ID', 'Controles VB Agro - Atualizar ativo');
  pastaConfig_('PASTA_COPIAS_ID', 'Controles VB Agro - Cópias de segurança');
  ['Página1', 'Sheet1', 'Página 1'].forEach(n => { const p = ss.getSheetByName(n); if (p && p.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(p); });

  const fns = ['copiaSeguranca', 'verificarPastaAtivo'];
  ScriptApp.getProjectTriggers().forEach(t => { if (fns.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('copiaSeguranca').timeBased().everyDays(1).atHour(2).create();
  ScriptApp.newTrigger('verificarPastaAtivo').timeBased().everyHours(1).create();
  novaVersaoBase_();
  const msg = 'Controles VB Agro configurado. Senha do administrador está na aba Config.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* fora da planilha */ }
  console.log(msg);
  return msg;
}

function obterOuCriarAba_(ss, nome) { return ss.getSheetByName(nome) || ss.insertSheet(nome); }

function lerConfig_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.CONFIG);
  const cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(([k, v]) => { if (k) cfg[String(k).trim()] = String(v).trim(); });
  return cfg;
}

function garantirConfig_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ABA.CONFIG);
  if (!sh) {
    sh = ss.insertSheet(ABA.CONFIG);
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange(1, 1, 1, 3).setValues([['Chave', 'Valor', 'Explicação']]).setFontWeight('bold');
  }
  const cfg = lerConfig_();
  CONFIG_PADRAO.forEach(([k, v, exp]) => { if (!(k in cfg)) sh.appendRow([k, v, exp]); });
  return lerConfig_();
}

function salvarConfig_(chave, valor) {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.CONFIG);
  const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 0; i < vals.length; i++) if (vals[i][0] === chave) { sh.getRange(i + 1, 2).setValue(valor); return; }
  sh.appendRow([chave, valor, '']);
}

function checarPin_(pin) {
  const cfg = garantirConfig_();
  if (cfg.PIN_ACESSO && String(pin || '').trim() !== cfg.PIN_ACESSO) throw new Error('PIN de acesso inválido.');
  return cfg;
}

function checarAdmin_(senha) {
  const cfg = lerConfig_();
  if (!cfg.SENHA_ADMIN || String(senha || '').trim() !== cfg.SENHA_ADMIN) throw new Error('Senha do administrador incorreta.');
  return cfg;
}

function pastaConfig_(chave, nome) {
  const cfg = garantirConfig_();
  if (cfg[chave]) {
    try { const p = DriveApp.getFolderById(cfg[chave]); if (!p.isTrashed()) return p; } catch (e) { /* recria */ }
  }
  const p = DriveApp.createFolder(nome);
  salvarConfig_(chave, p.getId());
  return p;
}

/* ============================== UTILIDADES ============================== */

function semAcento_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim(); }

function normBrinco_(s) {
  const t = String(s || '').toUpperCase().replace(/[^0-9A-Z]/g, '');
  const z = t.replace(/^0+/, '');
  return z || t;
}

function detectarColunaBrinco_(cab, preferida) {
  const n = cab.map(semAcento_);
  if (preferida) { const i = n.indexOf(semAcento_(preferida)); if (i >= 0) return i; }
  for (const nome of NOMES_BRINCO) { const i = n.indexOf(nome); if (i >= 0) return i; }
  for (const nome of NOMES_BRINCO) { if (nome.length < 4) continue; const i = n.findIndex(h => h.indexOf(nome) >= 0); if (i >= 0) return i; }
  return 0;
}

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function fmtData_(d, padrao) { return d instanceof Date ? Utilities.formatDate(d, tz_(), padrao || 'yyyy-MM-dd') : String(d || ''); }
function parseData_(txt) {
  const m = String(txt || '').match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3], m[4] ? +m[4] : 12, m[5] ? +m[5] : 0, 0) : null;
}
function escHtml_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

function hashPin_(pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'fortaleza-cm|' + String(pin).trim(), Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}

/* ======================= BASE DE ANIMAIS (com cache) ======================= */

function novaVersaoBase_() { PropertiesService.getScriptProperties().setProperty('VERSAO_BASE', String(Date.now())); limparCache_(); }
function versaoBase_() { return PropertiesService.getScriptProperties().getProperty('VERSAO_BASE') || '0'; }
function limparCache_() {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('base_n') || 0), ch = ['base_n'];
  for (let i = 0; i < n; i++) ch.push('base_' + i);
  c.removeAll(ch);
}

function lerBase_() {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('base_n') || 0);
  if (n > 0) {
    const p = c.getAll(Array.from({ length: n }, (_, i) => 'base_' + i));
    if (Object.keys(p).length === n) { try { return JSON.parse(Array.from({ length: n }, (_, i) => p['base_' + i]).join('')); } catch (e) { /* refaz */ } }
  }
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.ANIMAIS);
  const base = { cab: [], idx: 0, lote: -1, linhas: [] };
  if (sh && sh.getLastRow() >= 1 && sh.getLastColumn() >= 1) {
    const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues();
    base.cab = vals[0].map(String);
    base.idx = detectarColunaBrinco_(base.cab, lerConfig_().COLUNA_BRINCO);
    const n2 = base.cab.map(semAcento_);
    base.lote = n2.findIndex(h => h.indexOf('lote') >= 0 || h.indexOf('local') >= 0);
    base.linhas = vals.slice(1).filter(r => String(r[base.idx]).trim() !== '');
  }
  try {
    const txt = JSON.stringify(base), TAM = 90000, obj = {};
    let i = 0;
    for (let p = 0; p < txt.length; p += TAM) obj['base_' + (i++)] = txt.substring(p, p + TAM);
    if (i <= 900) { obj.base_n = String(i); c.putAll(obj, 21600); }
  } catch (e) { /* cache só acelera */ }
  return base;
}

/* ============================ COLABORADORES ============================ */

function garantirColaboradores_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ABA.COLAB);
  if (sh) return sh;
  sh = ss.insertSheet(ABA.COLAB);
  sh.getRange(1, 1, 1, 5).setValues([['Nome', 'Apelido', 'Função', 'Ativo (SIM/NAO)', 'Atividades (vazio = todas)']])
    .setFontWeight('bold').setBackground('#0c6642').setFontColor('#ffffff');
  sh.getRange(2, 1, COLAB_PADRAO.length, 5).setValues(COLAB_PADRAO);
  sh.setFrozenRows(1);
  return sh;
}

function lerColaboradores_() {
  const sh = garantirColaboradores_();
  if (sh.getLastRow() < 2) return [];
  const vals = sh.getRange(1, 1, sh.getLastRow(), Math.max(3, sh.getLastColumn())).getDisplayValues();
  const cab = vals[0].map(semAcento_);
  const col = (f, p) => { const i = cab.findIndex(f); return i >= 0 ? i : p; };
  const iNome = col(h => h.indexOf('nome') === 0, 0), iApe = col(h => h.indexOf('apelido') === 0, 1);
  const iFun = col(h => h.indexOf('funcao') === 0 || h.indexOf('cargo') === 0, -1), iAtivo = col(h => h.indexOf('ativo') === 0, -1);
  const iAtiv = col(h => h.indexOf('atividade') === 0, -1);
  return vals.slice(1)
    .filter(r => String(r[iNome]).trim() && (iAtivo < 0 || semAcento_(r[iAtivo]) !== 'nao'))
    .map(r => {
      const nome = String(r[iNome]).trim(), apelido = String(r[iApe] || '').trim();
      return { nome: nome, apelido: apelido, funcao: iFun >= 0 ? String(r[iFun] || '').trim() : '',
        rotulo: apelido ? nome + ' (' + apelido + ')' : nome, atividades: iAtiv >= 0 ? String(r[iAtiv] || '').trim() : '' };
    });
}

function lerLista_(nomeAba, titulo, padrao) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nomeAba);
  if (!sh) {
    sh = ss.insertSheet(nomeAba);
    sh.getRange(1, 1).setValue(titulo).setFontWeight('bold').setBackground('#0c6642').setFontColor('#ffffff');
    sh.getRange(2, 1, padrao.length, 1).setValues(padrao.map(v => [v]));
    sh.setFrozenRows(1);
  }
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => String(r[0]).trim()).filter(String);
}

/* ============================== AÇÕES DO APP ============================== */

function iniciar(pin) {
  const cfg = checarPin_(pin);
  const v = parseInt(cfg.TEMPO_BLOQUEIO_MIN, 10);
  const shH = SpreadsheetApp.getActive().getSheetByName(ABA.HIST);
  return {
    fazenda: cfg.NOME_FAZENDA || 'Fazenda Fortaleza do Guaporé',
    colaboradores: lerColaboradores_(),
    destinos: lerLista_(ABA.DESTINOS, 'Destino', DESTINOS_PADRAO),
    motivosTransf: lerLista_(ABA.MOTIVOS_T, 'Motivo', MOTIVOS_T_PADRAO),
    pinHash: cfg.PIN_ACESSO ? hashPin_(cfg.PIN_ACESSO) : '',
    tempoBloqueio: isNaN(v) ? 5 : Math.max(0, v),
    versaoBase: versaoBase_(),
    ultimaAtualizacao: shH && shH.getLastRow() > 1 ? fmtData_(shH.getRange(shH.getLastRow(), 1).getValue(), 'dd/MM/yyyy HH:mm') : '',
    pastaAtivo: cfg.PASTA_ATIVO_ID ? 'https://drive.google.com/drive/folders/' + cfg.PASTA_ATIVO_ID : ''
  };
}

function baixarBase(pin, versaoCelular) {
  checarPin_(pin);
  const versao = versaoBase_();
  if (versaoCelular && String(versaoCelular) === versao) return { mesma: true, versao: versao };
  const b = lerBase_();
  return { mesma: false, versao: versao, cab: b.cab, idx: b.idx, lote: b.lote, linhas: b.linhas };
}

/* ================= TRANSFERÊNCIAS / REJEIÇÃO ================= */

function abaTransf_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ABA.TRANSF);
  if (!sh) {
    sh = ss.insertSheet(ABA.TRANSF, 0);
    sh.getRange(1, 1, 1, CAB_TRANSF.length).setValues([CAB_TRANSF]).setFontWeight('bold').setBackground('#0c6642').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('C:D').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('E:E').setNumberFormat('dd/MM/yyyy');
    sh.getRange('G:G').setNumberFormat('@');
  }
  return sh;
}

function pastaFotosTransf_() {
  const mae = pastaConfig_('PASTA_FOTOS_ID', 'Controles VB Agro - Fotos');
  const it = mae.getFoldersByName('Transferências');
  return it.hasNext() ? it.next() : mae.createFolder('Transferências');
}

function registrarTransferencia(pin, d) {
  checarPin_(pin);
  d = d || {};
  const id = String(d.idLocal || '').trim(), brinco = String(d.brinco || '').trim();
  if (!id) throw new Error('Lançamento sem identificação.');
  if (!brinco) throw new Error('Lançamento sem número do animal.');
  if (!d.destino) throw new Error('Lançamento sem destino.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = abaTransf_();
    if (sh.getLastRow() > 1 && sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().some(r => String(r[0]) === id))
      return { ok: true, jaRecebido: true, id: id };
    const base = lerBase_();
    const alvo = normBrinco_(brinco);
    const animal = base.linhas.find(r => normBrinco_(r[base.idx]) === alvo);
    const agora = new Date(), lancado = parseData_(d.criadoEm) || agora;
    let url = '';
    if (d.fotoBase64) {
      const nome = brinco.replace(/[^0-9A-Za-z-]/g, '_') + '_' + Utilities.formatDate(lancado, tz_(), 'yyyy-MM-dd_HHmm') + '_transf.jpg';
      url = pastaFotosTransf_().createFile(Utilities.newBlob(Utilities.base64Decode(d.fotoBase64), 'image/jpeg', nome)).getUrl();
    }
    const campo = n => { if (!animal) return ''; const i = base.cab.findIndex(h => semAcento_(h) === semAcento_(n)); return i >= 0 ? String(animal[i] || '').trim() : ''; };
    const l = new Array(CAB_TRANSF.length).fill('');
    l[CT['ID']] = id;
    l[CT['Transferência']] = String(d.loteId || '');
    l[CT['Lançado em']] = lancado;
    l[CT['Sincronizado em']] = agora;
    l[CT['Data']] = parseData_(d.data) || lancado;
    l[CT['Fazenda']] = campo('Fazenda') || String(d.fazenda || '') || 'FAZENDA GALERINHA';
    l[CT['SISBOV']] = animal ? String(animal[base.idx]).trim() : brinco;
    l[CT['Local atual']] = (animal && base.lote >= 0 ? String(animal[base.lote] || '').trim() : '') || String(d.localAtual || '');
    l[CT['Destino']] = String(d.destino);
    l[CT['Motivo']] = String(d.motivo || '');
    l[CT['Observação']] = String(d.observacao || '');
    l[CT['Colaborador']] = String(d.colaborador || '');
    l[CT['Foto']] = url;
    l[CT['Situação na base']] = animal ? 'Encontrado na base' : 'NÃO estava na base';
    l[CT['Dados do animal']] = animal ? base.cab.map((h, i) => i === base.idx ? '' : (String(animal[i] || '').trim() ? h + ': ' + String(animal[i]).trim() : '')).filter(String).join(' | ') : '';
    sh.appendRow(l);
    return { ok: true, id: id, encontrado: !!animal };
  } finally {
    lock.releaseLock();
  }
}

function listarTransferencias(pin) {
  checarPin_(pin);
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.TRANSF);
  if (!sh || sh.getLastRow() < 2) return { registros: [], hoje: fmtData_(new Date()) };
  const lim = new Date(); lim.setMonth(lim.getMonth() - 13);
  const regs = sh.getRange(2, 1, sh.getLastRow() - 1, CAB_TRANSF.length).getValues()
    .filter(r => r[CT['Data']] instanceof Date && r[CT['Data']] >= lim)
    .map(r => ({
      id: String(r[CT['ID']]), lote: String(r[CT['Transferência']]), data: fmtData_(r[CT['Data']]),
      lancado: r[CT['Lançado em']] instanceof Date ? fmtData_(r[CT['Lançado em']], "yyyy-MM-dd'T'HH:mm") : '',
      fazenda: String(r[CT['Fazenda']] || ''), sisbov: String(r[CT['SISBOV']] || ''), local: String(r[CT['Local atual']] || ''),
      destino: String(r[CT['Destino']] || ''), motivo: String(r[CT['Motivo']] || ''), obs: String(r[CT['Observação']] || ''),
      colaborador: String(r[CT['Colaborador']] || ''), foto: String(r[CT['Foto']] || ''), situacao: String(r[CT['Situação na base']] || '')
    }));
  return { registros: regs, hoje: fmtData_(new Date()) };
}

function idDaFoto_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  return m ? m[0] : '';
}

function fotos(pin, ids) {
  checarPin_(pin);
  ids = (ids || []).slice(0, 10);
  const res = {};
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.TRANSF);
  if (!sh || sh.getLastRow() < 2 || !ids.length) return res;
  const porId = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, CAB_TRANSF.length).getValues().forEach(r => porId[String(r[CT['ID']])] = r[CT['Foto']]);
  ids.forEach(id => {
    const fid = idDaFoto_(porId[id]);
    if (!fid) return;
    try {
      const blob = DriveApp.getFileById(fid).getBlob(), bytes = blob.getBytes();
      if (bytes.length <= 3 * 1024 * 1024) res[id] = { tipo: blob.getContentType() || 'image/jpeg', b64: Utilities.base64Encode(bytes) };
    } catch (e) { /* foto apagada ou sem acesso */ }
  });
  return res;
}

/* ===================== ATUALIZAÇÃO DO ATIVO (pasta do Drive) ===================== */

function lerArquivoAtivo_(arq) {
  let linhas;
  const tipo = arq.getMimeType();
  if (tipo === MimeType.GOOGLE_SHEETS) {
    linhas = SpreadsheetApp.openById(arq.getId()).getSheets()[0].getDataRange().getDisplayValues();
  } else if (/\.(csv|txt)$/i.test(arq.getName()) || /csv|text\/plain/.test(tipo)) {
    const blob = arq.getBlob();
    let txt = blob.getDataAsString('UTF-8');
    if (txt.indexOf('�') >= 0) txt = blob.getDataAsString('ISO-8859-1');
    txt = txt.replace(/^﻿/, '');
    const prim = txt.slice(0, txt.indexOf('\n') > 0 ? txt.indexOf('\n') : 2000);
    linhas = Utilities.parseCsv(txt, prim.split(';').length >= prim.split(',').length ? ';' : ',');
  } else {
    throw new Error('Formato não aceito: ' + arq.getName() + '. Salve como CSV (do sistema de gestão) ou Planilha Google.');
  }
  const iCab = linhas.findIndex(r => r.filter(String).length >= 2);
  if (iCab < 0) throw new Error('Não encontrei o cabeçalho em ' + arq.getName());
  let cab = linhas[iCab].map(h => String(h).trim());
  let dados = linhas.slice(iCab + 1).filter(r => r.some(v => String(v).trim()));
  const n = cab.map(semAcento_);
  if (n.indexOf('sisbov') >= 0 && n.indexOf('categoria_animal') >= 0) {
    const iStatus = n.indexOf('status');
    const usar = FORMATO_GESTAO.map(p => [n.indexOf(p[0]), p[1]]).filter(p => p[0] >= 0);
    dados = dados.filter(r => iStatus < 0 || !r[iStatus] || semAcento_(r[iStatus]) === 'ativo')
      .map(r => usar.map(p => String(r[p[0]] == null ? '' : r[p[0]]).trim()));
    cab = usar.map(p => p[1]);
  }
  const ib = detectarColunaBrinco_(cab, lerConfig_().COLUNA_BRINCO);
  dados = dados.filter(r => String(r[ib] || '').trim());
  if (!dados.length) throw new Error('O arquivo ' + arq.getName() + ' não tem animais.');
  return { cab: cab, dados: dados };
}

function gravarBase_(lido, arquivo, origem) {
  const ss = SpreadsheetApp.getActive();
  const velha = ss.getSheetByName(ABA.TEMP);
  if (velha) ss.deleteSheet(velha);
  const tmp = ss.insertSheet(ABA.TEMP);
  const nCol = lido.cab.length, nLin = lido.dados.length + 1;
  if (tmp.getMaxColumns() < nCol) tmp.insertColumnsAfter(tmp.getMaxColumns(), nCol - tmp.getMaxColumns());
  if (tmp.getMaxRows() < nLin) tmp.insertRowsAfter(tmp.getMaxRows(), nLin - tmp.getMaxRows());
  const rng = tmp.getRange(1, 1, nLin, nCol);
  rng.setNumberFormat('@');
  rng.setValues([lido.cab].concat(lido.dados.map(l => { const x = l.slice(0, nCol); while (x.length < nCol) x.push(''); return x; })));
  tmp.getRange(1, 1, 1, nCol).setFontWeight('bold');
  const antiga = ss.getSheetByName(ABA.ANIMAIS);
  if (antiga) ss.deleteSheet(antiga);
  tmp.setName(ABA.ANIMAIS);
  obterOuCriarAba_(ss, ABA.HIST).appendRow([new Date(), arquivo, lido.dados.length, origem]);
  novaVersaoBase_();
  return lido.dados.length;
}

/** Agendado de hora em hora: arquivo novo na pasta "Atualizar ativo" vira a base de animais. */
function verificarPastaAtivo() {
  const pasta = pastaConfig_('PASTA_ATIVO_ID', 'Controles VB Agro - Atualizar ativo');
  const subs = pasta.getFoldersByName('Já importados');
  const feitos = subs.hasNext() ? subs.next() : pasta.createFolder('Já importados');
  const arqs = [];
  const it = pasta.getFiles();
  while (it.hasNext()) { const f = it.next(); if (!f.isTrashed()) arqs.push(f); }
  if (!arqs.length) return 'nada novo';
  arqs.sort((a, b) => b.getLastUpdated() - a.getLastUpdated());
  const arq = arqs[0];
  const para = String(lerConfig_().EMAIL_AVISOS || '').split(/[,;\s]+/).filter(e => /@/.test(e)).join(',');
  let total;
  try {
    total = gravarBase_(lerArquivoAtivo_(arq), arq.getName(), 'Pasta do Drive');
  } catch (e) {
    arq.setName('ERRO - ' + arq.getName().replace(/^ERRO - /, ''));
    arq.moveTo(feitos);
    if (para) MailApp.sendEmail({ to: para, subject: '❌ Controles VB Agro: ativo não atualizado', name: 'Controles VB Agro',
      htmlBody: '<p>Não consegui usar o arquivo <b>' + escHtml_(arq.getName()) + '</b>:</p><p><b>' + escHtml_(e.message) + '</b></p><p>A base <b>não foi alterada</b>.</p>' });
    return 'erro: ' + e.message;
  }
  arq.moveTo(feitos);
  arqs.slice(1).forEach(f => { f.setName('IGNORADO (mais antigo) - ' + f.getName()); f.moveTo(feitos); });
  if (para) MailApp.sendEmail({ to: para, subject: '✅ Controles VB Agro: base atualizada (' + total.toLocaleString('pt-BR') + ' animais)', name: 'Controles VB Agro',
    htmlBody: '<p>A base de animais do app <b>Controles VB Agro</b> foi atualizada com o arquivo <b>' + escHtml_(arq.getName()) + '</b>: ' + total.toLocaleString('pt-BR') + ' animais ativos.</p>' });
  return total;
}

/* ============================ CÓPIA DE SEGURANÇA ============================ */

function copiaSeguranca() {
  const cfg = garantirConfig_();
  const pasta = pastaConfig_('PASTA_COPIAS_ID', 'Controles VB Agro - Cópias de segurança');
  const ss = SpreadsheetApp.getActive();
  const resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) throw new Error('Não consegui exportar a planilha (' + resp.getResponseCode() + ').');
  const nome = 'Controles VB Agro - cópia ' + fmtData_(new Date(), 'yyyy-MM-dd HH-mm') + '.xlsx';
  pasta.createFile(resp.getBlob().setName(nome));
  const manter = Math.max(5, parseInt(cfg.COPIAS_GUARDAR, 10) || 30);
  const arqs = [];
  const it = pasta.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/^Controles VB Agro - cópia /.test(f.getName())) arqs.push(f); }
  arqs.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  arqs.slice(manter).forEach(f => f.setTrashed(true));
  return nome;
}
