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
 *   Itens                 -> cadastro de medicamentos, vacinas e materiais do almoxarifado
 *   Movimentos_Estoque    -> toda entrada, aplicação, saída e ajuste (o saldo é a soma)
 *   Medicacoes            -> cada animal medicado (causa, medicamentos e quantidades)
 *   Causas_Medicacao      -> lista de causas que aparece no app
 *
 * Base de animais: vem do app Controle de Mortes (o ativo colocado na pasta "Controle de Mortes - Atualizar ativo"
 * atualiza os dois apps). A pasta "Controles VB Agro - Atualizar ativo" continua funcionando para uso eventual.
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
  HIST: 'Historico_Ativo',
  ITENS: 'Itens',
  MOV: 'Movimentos_Estoque',
  MED: 'Medicacoes',
  CAUSAS: 'Causas_Medicacao'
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
  ['PASTA_COPIAS_ID', '', 'Pasta das cópias de segurança (criada sozinha, não mexer)'],
  ['PLANILHA_MORTES_ID', '1acfhQNAZwLuwAoOcsmnqUbrMht1M4q-ZdNcZ9MTEXOE', 'Planilha do app Controle de Mortes. O ativo colocado na pasta do app de mortes atualiza os dois apps. Em branco = não usar']
];

const CAB_TRANSF = ['ID', 'Transferência', 'Lançado em', 'Sincronizado em', 'Data', 'Fazenda', 'SISBOV', 'Local atual',
  'Destino', 'Motivo', 'Observação', 'Colaborador', 'Foto', 'Situação na base', 'Dados do animal'];
const CT = {}; CAB_TRANSF.forEach((h, i) => CT[h] = i);
const DESTINOS_PADRAO = ['REJEIÇÃO', 'REFUGOS VB AGRO', 'FUNDO CURRAL', 'ENFERMARIA'];
const MOTIVOS_T_PADRAO = ['Machucado', 'Magro / refugo de cocho', 'Doente', 'Mancando', 'Outro'];

const CAB_ITENS = ['ID', 'Produto', 'Empresa', 'Princípio ativo', 'Categoria', 'Unidade', 'Tamanhos do frasco', 'Frasco padrão',
  'Estoque mínimo', 'Carência (dias)', 'Situação', 'Origem', 'Cadastrado em', 'Cadastrado por'];
const CI = {}; CAB_ITENS.forEach((h, i) => CI[h] = i);
const CAB_MOV = ['ID', 'Data/hora', 'Tipo', 'Item ID', 'Produto', 'Quantidade', 'Unidade', 'Frascos', 'Tamanho do frasco',
  'Lote', 'Validade', 'Nota fiscal', 'Fornecedor', 'Animal (SISBOV)', 'Referência', 'Colaborador', 'Foto', 'Observação'];
const CMV = {}; CAB_MOV.forEach((h, i) => CMV[h] = i);
const CAB_MED = ['ID', 'Lançado em', 'Sincronizado em', 'Data', 'SISBOV', 'Local atual', 'Causa', 'Medicamentos', 'Total mL',
  'Total doses', 'Observação', 'Colaborador', 'Foto', 'Situação na base'];
const CM_ = {}; CAB_MED.forEach((h, i) => CM_[h] = i);
const CAUSAS_PADRAO = ['Rejeição / refugo de cocho', 'Respiratório', 'Casco / manqueira', 'Fratura / trauma', 'Ingestão de corpo estranho',
  'Timpanismo', 'Diarreia', 'Acidose / laminite', 'Bicheira / ferida', 'Olho', 'Tristeza parasitária', 'Abscesso', 'Vacinação', 'Outro'];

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
      verificarAdmin: () => { checarAdmin_(req.senha); return true; },
      catalogo: () => catalogo(req.pin),
      registrarMedicacao: () => registrarMedicacao(req.pin, req.dados),
      medicacoes: () => listarMedicacoes(req.pin),
      fotosMed: () => fotos(req.pin, req.ids, ABA.MED),
      estoque: () => estoque(req.senha),
      salvarItem: () => salvarItem(req.senha, req.item),
      entradaEstoque: () => entradaEstoque(req.senha, req.dados),
      lerNota: () => lerNota(req.senha, req.fotoBase64)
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
  lerLista_(ABA.CAUSAS, 'Causa', CAUSAS_PADRAO);
  abaComCab_(ABA.ITENS, CAB_ITENS); abaComCab_(ABA.MOV, CAB_MOV); abaComCab_(ABA.MED, CAB_MED);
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
    causasMed: lerLista_(ABA.CAUSAS, 'Causa', CAUSAS_PADRAO),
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

function fotos(pin, ids, aba) {
  checarPin_(pin);
  ids = (ids || []).slice(0, 10);
  const res = {};
  const sh = SpreadsheetApp.getActive().getSheetByName(aba || ABA.TRANSF);
  if (!sh || sh.getLastRow() < 2 || !ids.length) return res;
  const porId = {}, cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], iF = cab.indexOf('Foto');
  sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(r => porId[String(r[0])] = r[iF]);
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

/* ===================== MEDICAÇÃO E ALMOXARIFADO ===================== */

function abaComCab_(nome, cab) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nome);
  if (!sh) sh = ss.insertSheet(nome);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#0c6642').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function linhas_(nome, cab) {
  const sh = abaComCab_(nome, cab);
  return sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, cab.length).getValues();
}
function numBR_(v) { if (typeof v === 'number') return v; const n = parseFloat(String(v || '').replace(/\./g, '').replace(',', '.')); return isNaN(n) ? 0 : n; }
function itemObj_(r) {
  return {
    id: String(r[CI['ID']]), nome: String(r[CI['Produto']]), empresa: String(r[CI['Empresa']] || ''), principio: String(r[CI['Princípio ativo']] || ''),
    categoria: String(r[CI['Categoria']] || ''), un: String(r[CI['Unidade']] || 'mL') || 'mL', tamanhos: String(r[CI['Tamanhos do frasco']] || ''),
    frasco: numBR_(r[CI['Frasco padrão']]) || 0, min: numBR_(r[CI['Estoque mínimo']]) || 0, carencia: numBR_(r[CI['Carência (dias)']]) || 0,
    situacao: String(r[CI['Situação']] || 'ATIVO').toUpperCase()
  };
}
function lerItens_() { return linhas_(ABA.ITENS, CAB_ITENS).filter(r => String(r[CI['ID']]).trim() && String(r[CI['Produto']]).trim()).map(itemObj_); }
function novoIdItem_(itens) {
  let max = 0; itens.forEach(i => { const m = String(i.id).match(/(\d+)$/); if (m) max = Math.max(max, parseInt(m[1], 10)); });
  return 'IT' + String(max + 1).padStart(4, '0');
}
/** Cria um item "PENDENTE" quando o colaborador lança um medicamento que não está no cadastro. */
function itemPendente_(nome, colaborador, itens) {
  const achado = itens.find(i => semAcento_(i.nome) === semAcento_(nome));
  if (achado) return achado;
  const id = novoIdItem_(itens), l = new Array(CAB_ITENS.length).fill('');
  l[CI['ID']] = id; l[CI['Produto']] = nome; l[CI['Unidade']] = 'mL'; l[CI['Situação']] = 'PENDENTE';
  l[CI['Origem']] = 'Lançado no campo (não achou no cadastro)'; l[CI['Cadastrado em']] = new Date(); l[CI['Cadastrado por']] = colaborador || '';
  abaComCab_(ABA.ITENS, CAB_ITENS).appendRow(l);
  const o = itemObj_(l); itens.push(o); return o;
}
function movimento_(m) {
  const l = new Array(CAB_MOV.length).fill('');
  Object.keys(m).forEach(k => { if (k in CMV) l[CMV[k]] = m[k]; });
  return l;
}

/** Lista de itens para o app (sem saldo: o saldo só o administrador vê). */
function catalogo(pin) {
  checarPin_(pin);
  return { itens: lerItens_().filter(i => i.situacao !== 'INATIVO').map(i => ({ id: i.id, nome: i.nome, empresa: i.empresa, principio: i.principio,
    categoria: i.categoria, un: i.un, frasco: i.frasco, pendente: i.situacao === 'PENDENTE' })) };
}

function registrarMedicacao(pin, d) {
  checarPin_(pin);
  d = d || {};
  const id = String(d.idLocal || '').trim(), brinco = String(d.brinco || '').trim();
  if (!id) throw new Error('Lançamento sem identificação.');
  if (!brinco) throw new Error('Lançamento sem número do animal.');
  const meds = (d.itens || []).filter(m => m && (m.id || m.nome) && numBR_(m.qtd) > 0);
  if (!meds.length) throw new Error('Lançamento sem medicamento.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = abaComCab_(ABA.MED, CAB_MED);
    if (sh.getLastRow() > 1 && sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().some(r => String(r[0]) === id))
      return { ok: true, jaRecebido: true, id: id };
    const base = lerBase_(), alvo = normBrinco_(brinco);
    const animal = base.linhas.find(r => normBrinco_(r[base.idx]) === alvo);
    const agora = new Date(), lancado = parseData_(d.criadoEm) || agora, dia = parseData_(d.data) || lancado;
    const sisbov = animal ? String(animal[base.idx]).trim() : brinco;
    const local = (animal && base.lote >= 0 ? String(animal[base.lote] || '').trim() : '') || String(d.localAtual || '');
    let url = '';
    if (d.fotoBase64) {
      const mae = pastaConfig_('PASTA_FOTOS_ID', 'Controles VB Agro - Fotos'), it = mae.getFoldersByName('Medicações');
      const pasta = it.hasNext() ? it.next() : mae.createFolder('Medicações');
      url = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(d.fotoBase64), 'image/jpeg',
        brinco.replace(/[^0-9A-Za-z-]/g, '_') + '_' + Utilities.formatDate(lancado, tz_(), 'yyyy-MM-dd_HHmm') + '_med.jpg')).getUrl();
    }
    const itens = lerItens_(), porId = {}; itens.forEach(i => porId[i.id] = i);
    const movs = [], textos = []; let totMl = 0, totDs = 0;
    meds.forEach((m, k) => {
      const it = (m.id && porId[m.id]) || itemPendente_(String(m.nome || '').trim(), d.colaborador, itens);
      const q = numBR_(m.qtd), un = it.un || 'mL';
      if (un === 'dose') totDs += q; else totMl += q;
      textos.push(it.nome + ' ' + String(q).replace('.', ',') + ' ' + (un === 'dose' ? (q === 1 ? 'dose' : 'doses') : un));
      movs.push(movimento_({ 'ID': id + '-' + (k + 1), 'Data/hora': lancado, 'Tipo': 'APLICAÇÃO', 'Item ID': it.id, 'Produto': it.nome,
        'Quantidade': -q, 'Unidade': un, 'Animal (SISBOV)': sisbov, 'Referência': id, 'Colaborador': String(d.colaborador || ''), 'Observação': String(d.causa || '') }));
    });
    const l = new Array(CAB_MED.length).fill('');
    l[CM_['ID']] = id; l[CM_['Lançado em']] = lancado; l[CM_['Sincronizado em']] = agora; l[CM_['Data']] = dia;
    l[CM_['SISBOV']] = sisbov; l[CM_['Local atual']] = local; l[CM_['Causa']] = String(d.causa || '');
    l[CM_['Medicamentos']] = textos.join('; '); l[CM_['Total mL']] = totMl; l[CM_['Total doses']] = totDs;
    l[CM_['Observação']] = String(d.observacao || ''); l[CM_['Colaborador']] = String(d.colaborador || ''); l[CM_['Foto']] = url;
    l[CM_['Situação na base']] = animal ? 'Encontrado na base' : 'NÃO estava na base';
    sh.appendRow(l);
    const mv = abaComCab_(ABA.MOV, CAB_MOV);
    mv.getRange(mv.getLastRow() + 1, 1, movs.length, CAB_MOV.length).setValues(movs);
    return { ok: true, id: id, encontrado: !!animal };
  } finally { lock.releaseLock(); }
}

function listarMedicacoes(pin) {
  checarPin_(pin);
  const lim = new Date(); lim.setMonth(lim.getMonth() - 13);
  const regs = linhas_(ABA.MED, CAB_MED).filter(r => r[CM_['Data']] instanceof Date && r[CM_['Data']] >= lim).map(r => ({
    id: String(r[CM_['ID']]), data: fmtData_(r[CM_['Data']]), sisbov: String(r[CM_['SISBOV']] || ''), local: String(r[CM_['Local atual']] || ''),
    causa: String(r[CM_['Causa']] || ''), meds: String(r[CM_['Medicamentos']] || ''), totMl: numBR_(r[CM_['Total mL']]), totDs: numBR_(r[CM_['Total doses']]),
    obs: String(r[CM_['Observação']] || ''), colaborador: String(r[CM_['Colaborador']] || ''), foto: String(r[CM_['Foto']] || '')
  }));
  return { registros: regs, hoje: fmtData_(new Date()) };
}

/** Saldo de cada item (só administrador). */
function estoque(senha) {
  checarAdmin_(senha);
  const itens = lerItens_(), saldo = {}, ultEnt = {}, aplic30 = {}, lim = new Date(Date.now() - 30 * 864e5), lotes = {};
  linhas_(ABA.MOV, CAB_MOV).forEach(r => {
    const id = String(r[CMV['Item ID']]); if (!id) return;
    const q = numBR_(r[CMV['Quantidade']]); saldo[id] = (saldo[id] || 0) + q;
    const tipo = String(r[CMV['Tipo']]), dt = r[CMV['Data/hora']];
    if (tipo === 'ENTRADA' && dt instanceof Date) ultEnt[id] = fmtData_(dt, 'dd/MM/yyyy');
    if (tipo === 'APLICAÇÃO' && dt instanceof Date && dt >= lim) aplic30[id] = (aplic30[id] || 0) - q;
    const val = r[CMV['Validade']];
    if (tipo === 'ENTRADA' && val) (lotes[id] = lotes[id] || []).push({ lote: String(r[CMV['Lote']] || ''), validade: val instanceof Date ? fmtData_(val, 'MM/yyyy') : String(val) });
  });
  return { itens: itens.filter(i => i.situacao !== 'INATIVO').map(i => Object.assign(i, { saldo: Math.round((saldo[i.id] || 0) * 100) / 100,
    ultimaEntrada: ultEnt[i.id] || '', uso30: aplic30[i.id] || 0, lotes: (lotes[i.id] || []).slice(-3) })) };
}

function salvarItem(senha, it) {
  checarAdmin_(senha);
  it = it || {};
  const nome = String(it.nome || '').trim();
  if (!nome) throw new Error('Informe o nome do produto.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = abaComCab_(ABA.ITENS, CAB_ITENS), itens = lerItens_();
    let row = -1;
    if (it.id) { const vals = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues(); row = vals.findIndex(r => String(r[0]) === String(it.id)); }
    if (row < 0 && !it.id && itens.some(i => semAcento_(i.nome) === semAcento_(nome))) throw new Error('Já existe um item com o nome "' + nome + '".');
    const l = row >= 0 ? sh.getRange(row + 2, 1, 1, CAB_ITENS.length).getValues()[0] : new Array(CAB_ITENS.length).fill('');
    if (row < 0) { l[CI['ID']] = novoIdItem_(itens); l[CI['Cadastrado em']] = new Date(); l[CI['Origem']] = it.origem || 'Cadastro no app'; l[CI['Cadastrado por']] = it.colaborador || ''; }
    l[CI['Produto']] = nome; l[CI['Empresa']] = it.empresa || ''; l[CI['Princípio ativo']] = it.principio || ''; l[CI['Categoria']] = it.categoria || '';
    l[CI['Unidade']] = it.un === 'dose' ? 'dose' : (it.un || 'mL'); l[CI['Tamanhos do frasco']] = it.tamanhos || (it.frasco ? String(it.frasco) : '');
    l[CI['Frasco padrão']] = numBR_(it.frasco) || ''; l[CI['Estoque mínimo']] = numBR_(it.min) || ''; l[CI['Carência (dias)']] = numBR_(it.carencia) || '';
    l[CI['Situação']] = it.situacao || 'ATIVO';
    if (row >= 0) sh.getRange(row + 2, 1, 1, CAB_ITENS.length).setValues([l]); else sh.appendRow(l);
    return itemObj_(l);
  } finally { lock.releaseLock(); }
}

/** Entrada de compra (uma ou várias linhas da mesma nota). O saldo negativo é descontado sozinho, pois o saldo é a soma. */
function entradaEstoque(senha, d) {
  checarAdmin_(senha);
  d = d || {};
  const id = String(d.idLocal || ('EN' + Date.now())), linhasE = (d.linhas || [d]).filter(x => x && x.itemId && numBR_(x.frascos) > 0);
  if (!linhasE.length) throw new Error('Informe o item e quantos frascos.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const mv = abaComCab_(ABA.MOV, CAB_MOV);
    if (mv.getLastRow() > 1 && mv.getRange(2, 1, mv.getLastRow() - 1, 1).getValues().some(r => String(r[0]).indexOf(id + '-') === 0)) return { ok: true, jaRecebido: true };
    const porId = {}; lerItens_().forEach(i => porId[i.id] = i);
    let url = '';
    if (d.fotoBase64) {
      const mae = pastaConfig_('PASTA_FOTOS_ID', 'Controles VB Agro - Fotos'), it = mae.getFoldersByName('Notas fiscais');
      const pasta = it.hasNext() ? it.next() : mae.createFolder('Notas fiscais');
      url = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(d.fotoBase64), 'image/jpeg', 'NF_' + String(d.nf || '').replace(/[^0-9A-Za-z-]/g, '') + '_' + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd_HHmm') + '.jpg')).getUrl();
    }
    const agora = new Date();
    const movs = linhasE.map((x, k) => {
      const it = porId[x.itemId]; if (!it) throw new Error('Item não encontrado: ' + x.itemId);
      const tam = numBR_(x.tamanho) || it.frasco || 1, fr = numBR_(x.frascos);
      return movimento_({ 'ID': id + '-' + (k + 1), 'Data/hora': agora, 'Tipo': 'ENTRADA', 'Item ID': it.id, 'Produto': it.nome, 'Quantidade': fr * tam,
        'Unidade': it.un, 'Frascos': fr, 'Tamanho do frasco': tam, 'Lote': String(x.lote || ''), 'Validade': String(x.validade || ''),
        'Nota fiscal': String(d.nf || ''), 'Fornecedor': String(d.fornecedor || ''), 'Colaborador': String(d.colaborador || ''), 'Foto': url, 'Observação': String(d.obs || '') });
    });
    mv.getRange(mv.getLastRow() + 1, 1, movs.length, CAB_MOV.length).setValues(movs);
    return { ok: true, linhas: movs.length };
  } finally { lock.releaseLock(); }
}

/** Lê a foto da nota fiscal (OCR do Google Drive, em português) e procura os produtos do cadastro.
 *  Precisa do serviço avançado "Drive API" ligado no Apps Script (Serviços > + > Drive API). */
function lerNota(senha, b64) {
  checarAdmin_(senha);
  if (!b64) throw new Error('Mande a foto da nota.');
  if (typeof Drive === 'undefined') throw new Error('Leitura de nota desligada: no Apps Script, abra Serviços (+), escolha "Drive API" e clique em Adicionar.');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', 'nota_ocr.jpg');
  let docId = '';
  try {
    const f = Drive.Files.create({ name: 'nota_ocr_temp', mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'pt' });
    docId = f.id;
  } catch (e) {
    const f = Drive.Files.insert({ title: 'nota_ocr_temp', mimeType: 'application/vnd.google-apps.document' }, blob, { ocr: true, ocrLanguage: 'pt' });
    docId = f.id;
  }
  let texto = '';
  try { texto = DocumentApp.openById(docId).getBody().getText(); } finally { try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {} }
  const linhas = texto.split(/\n+/).map(t => t.trim()).filter(String);
  const itens = lerItens_().filter(i => i.situacao !== 'INATIVO');
  const chave = n => semAcento_(n).replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
  const achados = [], usados = {};
  linhas.forEach(t => {
    const lt = ' ' + chave(t) + ' ';
    itens.forEach(i => {
      if (usados[i.id]) return;
      const k = chave(i.nome), palavras = k.split(' ').filter(p => p.length >= 3 && !/^\d+$/.test(p));
      const ok = lt.indexOf(' ' + k + ' ') >= 0 || (palavras.length && palavras.every(p => lt.indexOf(p) >= 0));
      if (!ok) return;
      usados[i.id] = 1;
      const nums = (t.match(/\d+[.,]?\d*/g) || []).map(numBR_).filter(n => n > 0 && n < 100000);
      const ml = (t.match(/(\d+)\s*(ml|mL|ML)/) || [])[1];
      achados.push({ itemId: i.id, nome: i.nome, un: i.un, frasco: i.frasco, linha: t, tamanho: ml ? Number(ml) : (i.frasco || ''), qtdSugerida: '' , numeros: nums.slice(0, 6) });
    });
  });
  const nf = (texto.match(/N[º°o.]?\s*:?\s*(\d{3}[.\d]*)/i) || [])[1] || '';
  return { texto: linhas.slice(0, 200).join('\n'), achados: achados, nf: nf.replace(/\./g, '') };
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

/** Lê o ativo da planilha do app de mortes (só leitura: nada é alterado lá).
 *  Só copia quando o app de mortes importou um ativo novo. */
function sincronizarComMortes_(forcar) {
  const id = String(garantirConfig_().PLANILHA_MORTES_ID || '').trim();
  if (!id) return 'sem planilha do app de mortes';
  const ss = SpreadsheetApp.openById(id);
  const h = ss.getSheetByName('Historico_Importacao'), an = ss.getSheetByName('Animais');
  if (!h || !an || an.getLastRow() < 2) return 'app de mortes sem ativo';
  const ult = h.getLastRow() > 1 ? h.getRange(h.getLastRow(), 1, 1, 3).getDisplayValues()[0] : ['', '', String(an.getLastRow() - 1)];
  const assinatura = ult.join('|');
  const props = PropertiesService.getScriptProperties();
  if (!forcar && props.getProperty('ASSINATURA_MORTES') === assinatura) return 'nada novo';
  const vals = an.getRange(1, 1, an.getLastRow(), an.getLastColumn()).getDisplayValues();
  const cab = vals[0].map(v => String(v).trim());
  const nCol = cab.filter(String).length || cab.length;
  const ib = detectarColunaBrinco_(cab, lerConfig_().COLUNA_BRINCO);
  const dados = vals.slice(1).map(r => r.slice(0, nCol)).filter(r => String(r[ib] || '').trim());
  if (!dados.length) return 'app de mortes sem animais';
  const total = gravarBase_({ cab: cab.slice(0, nCol), dados: dados }, (ult[1] || 'Ativo') + ' (do app de mortes)', 'App de mortes');
  props.setProperty('ASSINATURA_MORTES', assinatura);
  const para = String(lerConfig_().EMAIL_AVISOS || '').split(/[,;\s]+/).filter(e => /@/.test(e)).join(',');
  if (para) MailApp.sendEmail({ to: para, subject: '✅ Controles VB Agro: base atualizada pelo app de mortes (' + total.toLocaleString('pt-BR') + ' animais)', name: 'Controles VB Agro',
    htmlBody: '<p>O app de mortes importou o ativo <b>' + escHtml_(ult[1] || '') + '</b> e a base do <b>Controles VB Agro</b> foi atualizada junto: ' + total.toLocaleString('pt-BR') + ' animais.</p>' });
  return total;
}

/** Rode no editor para copiar agora o ativo do app de mortes (sem esperar a hora cheia). */
function puxarAtivoDoAppDeMortes() {
  const r = sincronizarComMortes_(true);
  try { SpreadsheetApp.getUi().alert('Base de animais: ' + r); } catch (e) { /* fora da planilha */ }
  return r;
}

/** Agendado de hora em hora. 1º) arquivo novo na pasta "Atualizar ativo" deste app (uso eventual);
 *  2º) se não tiver, confere se o app de mortes importou um ativo novo e copia. */
function verificarPastaAtivo() {
  const temArquivo = (function () {
    const it = pastaConfig_('PASTA_ATIVO_ID', 'Controles VB Agro - Atualizar ativo').getFiles();
    while (it.hasNext()) { if (!it.next().isTrashed()) return true; }
    return false;
  })();
  if (!temArquivo) {
    try { return sincronizarComMortes_(false); } catch (e) { console.log('Ativo do app de mortes: ' + e.message); return 'erro: ' + e.message; }
  }
  return importarPastaAtivo_();
}

function importarPastaAtivo_() {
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
