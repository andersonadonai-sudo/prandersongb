/**
 * Emagrecimento — Acompanhamento (backend)
 * Apps Script + Google Sheets como nuvem.
 *
 * Como usar:
 * 1) Crie um projeto em script.google.com e cole este código.
 * 2) Execute a função setup() uma vez (ela cria a planilha
 *    "Emagrecimento — Acompanhamento" com as abas PESSOAS e REGISTROS
 *    e guarda o ID nas propriedades do script).
 * 3) Implante como Aplicativo da Web (executar como: você;
 *    acesso: qualquer pessoa) e copie a URL /exec para o index.html.
 *
 * Ações (GET ?action=... ou POST com JSON {"action": ...}):
 *   getstate      -> { ok, pessoas: [...], registros: [...] }
 *   saveperson    -> { person: {...} }   (cria ou atualiza; devolve o estado)
 *   addlog        -> { log: {...} }      (devolve o estado)
 *   deletelog     -> { id }              (devolve o estado)
 *   deleteperson  -> { id }              (apaga a pessoa e os registros dela)
 *   seedinitial   -> cadastra Anderson e Nilceia + dose inicial (sem duplicar)
 */

var PROP_KEY = 'EMAGRECIMENTO_SS_ID';
var SS_NAME = 'Emagrecimento — Acompanhamento';

var PESSOAS_HEADERS = ['id', 'nome', 'altura', 'pesoInicial', 'pesoMeta', 'medicamento', 'doseMg', 'diaSemanaDose', 'dataInicio'];
var REGISTROS_HEADERS = ['id', 'pessoaId', 'data', 'tipo', 'pesoKg', 'doseMg', 'localDose', 'medidas', 'efeitos', 'refeicoes', 'atividade', 'exames', 'obs'];

/* ============================ Planilha ============================ */

function getSS_(criarSePrecisar) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP_KEY);
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* segue */ }
  }
  var ativo = null;
  try { ativo = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ativo = null; }
  if (ativo) {
    props.setProperty(PROP_KEY, ativo.getId());
    return ativo;
  }
  if (criarSePrecisar) {
    var novo = SpreadsheetApp.create(SS_NAME);
    props.setProperty(PROP_KEY, novo.getId());
    return novo;
  }
  throw new Error('Planilha não encontrada. Execute a função setup() uma vez.');
}

function ensureSheets_(ss) {
  var p = ss.getSheetByName('PESSOAS');
  if (!p) { p = ss.insertSheet('PESSOAS'); }
  if (p.getLastRow() === 0) { p.getRange(1, 1, 1, PESSOAS_HEADERS.length).setValues([PESSOAS_HEADERS]); }

  var r = ss.getSheetByName('REGISTROS');
  if (!r) { r = ss.insertSheet('REGISTROS'); }
  if (r.getLastRow() === 0) { r.getRange(1, 1, 1, REGISTROS_HEADERS.length).setValues([REGISTROS_HEADERS]); }

  // Remove a aba padrão vazia "Página1"/"Sheet1" se existir e estiver vazia.
  var padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 2 && padrao.getLastRow() === 0) {
    ss.deleteSheet(padrao);
  }
  return ss;
}

/** Execute uma vez para criar/preparar a planilha. */
function setup() {
  var ss = ensureSheets_(getSS_(true));
  Logger.log('Planilha pronta: ' + ss.getUrl());
  return ss.getUrl();
}

/* ============================ Leitura ============================ */

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  var n = Number(v);
  return isNaN(n) ? null : n;
}

function dataStr_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v).substring(0, 10);
}

function readPessoas_(ss) {
  var sh = ss.getSheetByName('PESSOAS');
  var last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, PESSOAS_HEADERS.length).getValues();
  return rows.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return {
      id: String(r[0]),
      nome: String(r[1] || ''),
      altura: num_(r[2]),
      pesoInicial: num_(r[3]),
      pesoMeta: num_(r[4]),
      medicamento: String(r[5] || ''),
      doseMg: num_(r[6]),
      diaSemanaDose: (r[7] === '' || r[7] === null) ? null : Number(r[7]),
      dataInicio: dataStr_(r[8])
    };
  });
}

function readRegistros_(ss) {
  var sh = ss.getSheetByName('REGISTROS');
  var last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, REGISTROS_HEADERS.length).getValues();
  return rows.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var medidas = r[7];
    if (typeof medidas === 'string' && medidas) {
      try { medidas = JSON.parse(medidas); } catch (e) { /* mantém texto */ }
    }
    if (medidas === '' || medidas === null) medidas = null;
    return {
      id: String(r[0]),
      pessoaId: String(r[1] || ''),
      data: dataStr_(r[2]),
      tipo: String(r[3] || ''),
      pesoKg: num_(r[4]),
      doseMg: num_(r[5]),
      localDose: String(r[6] || ''),
      medidas: medidas,
      efeitos: String(r[8] || ''),
      refeicoes: String(r[9] || ''),
      atividade: String(r[10] || ''),
      exames: String(r[11] || ''),
      obs: String(r[12] || '')
    };
  });
}

function getState_() {
  var ss = ensureSheets_(getSS_(false));
  return { ok: true, pessoas: readPessoas_(ss), registros: readRegistros_(ss) };
}

/* ============================ Escrita ============================ */

function findRowById_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function savePerson_(ss, p) {
  var sh = ss.getSheetByName('PESSOAS');
  var id = p.id ? String(p.id) : Utilities.getUuid();
  var row = [
    id,
    p.nome || '',
    (p.altura === null || p.altura === undefined || p.altura === '') ? '' : Number(p.altura),
    (p.pesoInicial === null || p.pesoInicial === undefined || p.pesoInicial === '') ? '' : Number(p.pesoInicial),
    (p.pesoMeta === null || p.pesoMeta === undefined || p.pesoMeta === '') ? '' : Number(p.pesoMeta),
    p.medicamento || '',
    (p.doseMg === null || p.doseMg === undefined || p.doseMg === '') ? '' : Number(p.doseMg),
    (p.diaSemanaDose === null || p.diaSemanaDose === undefined || p.diaSemanaDose === '') ? '' : Number(p.diaSemanaDose),
    p.dataInicio || ''
  ];
  var linha = findRowById_(sh, id);
  if (linha > 0) {
    sh.getRange(linha, 1, 1, PESSOAS_HEADERS.length).setValues([row]);
  } else {
    sh.appendRow(row);
  }
  return id;
}

function addLog_(ss, l) {
  var sh = ss.getSheetByName('REGISTROS');
  var id = l.id ? String(l.id) : Utilities.getUuid();
  var medidas = '';
  if (l.medidas !== null && l.medidas !== undefined && l.medidas !== '') {
    medidas = (typeof l.medidas === 'string') ? l.medidas : JSON.stringify(l.medidas);
  }
  var row = [
    id,
    l.pessoaId || '',
    l.data || '',
    l.tipo || '',
    (l.pesoKg === null || l.pesoKg === undefined || l.pesoKg === '') ? '' : Number(l.pesoKg),
    (l.doseMg === null || l.doseMg === undefined || l.doseMg === '') ? '' : Number(l.doseMg),
    l.localDose || '',
    medidas,
    l.efeitos || '',
    l.refeicoes || '',
    l.atividade || '',
    l.exames || '',
    l.obs || ''
  ];
  var linha = findRowById_(sh, id);
  if (linha > 0) {
    sh.getRange(linha, 1, 1, REGISTROS_HEADERS.length).setValues([row]);
  } else {
    sh.appendRow(row);
  }
  return id;
}

function deleteLog_(ss, id) {
  var sh = ss.getSheetByName('REGISTROS');
  var linha = findRowById_(sh, id);
  if (linha > 0) sh.deleteRow(linha);
}

function deletePerson_(ss, id) {
  var sh = ss.getSheetByName('PESSOAS');
  var linha = findRowById_(sh, id);
  if (linha > 0) sh.deleteRow(linha);
  // Apaga também os registros da pessoa.
  var rsh = ss.getSheetByName('REGISTROS');
  var last = rsh.getLastRow();
  if (last >= 2) {
    var ids = rsh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][1]) === String(id)) rsh.deleteRow(i + 2);
    }
  }
}

/* ============================ Seed ============================ */

function seedInitial_() {
  var ss = ensureSheets_(getSS_(true));
  var state = getState_();
  var porNome = {};
  state.pessoas.forEach(function (p) { porNome[(p.nome || '').toLowerCase()] = p; });

  var anderson = porNome['anderson'];
  if (!anderson) {
    savePerson_(ss, {
      id: 'anderson', nome: 'Anderson', altura: null, pesoInicial: null, pesoMeta: null,
      medicamento: 'Tirzepatida', doseMg: 2.5, diaSemanaDose: 4, dataInicio: '2026-12-24'
    });
    anderson = { id: 'anderson', nome: 'Anderson' };
  }
  if (!porNome['nilceia']) {
    savePerson_(ss, {
      id: 'nilceia', nome: 'Nilceia', altura: null, pesoInicial: null, pesoMeta: null,
      medicamento: 'Tirzepatida', doseMg: 2.5, diaSemanaDose: 4, dataInicio: ''
    });
  }

  // Dose inicial do Anderson: 24/12/2026, 2,5 mg.
  var jaTem = state.registros.some(function (r) {
    return r.pessoaId === anderson.id && r.tipo === 'dose' && r.data === '2026-12-24';
  });
  if (!jaTem) {
    addLog_(ss, {
      id: 'dose-anderson-2026-12-24', pessoaId: anderson.id, data: '2026-12-24',
      tipo: 'dose', pesoKg: null, doseMg: 2.5, localDose: '', medidas: null,
      efeitos: '', refeicoes: '', atividade: '', exames: '', obs: '1ª aplicação'
    });
  }
  return getState_();
}

/* ============================ HTTP ============================ */

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function route_(action, payload) {
  var ss = ensureSheets_(getSS_(action === 'seedinitial'));
  switch (action) {
    case 'getstate':
      return getState_();
    case 'saveperson':
      savePerson_(ss, payload.person || {});
      return getState_();
    case 'addlog':
      addLog_(ss, payload.log || {});
      return getState_();
    case 'deletelog':
      deleteLog_(ss, payload.id);
      return getState_();
    case 'deleteperson':
      deletePerson_(ss, payload.id);
      return getState_();
    case 'seedinitial':
      return seedInitial_();
    default:
      return { ok: false, error: 'Ação desconhecida: ' + action };
  }
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'getstate';
    var payload = {};
    if (e && e.parameter) {
      if (e.parameter.person) payload.person = JSON.parse(e.parameter.person);
      if (e.parameter.log) payload.log = JSON.parse(e.parameter.log);
      if (e.parameter.id) payload.id = e.parameter.id;
    }
    return json_(route_(action, payload));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = {};
    if (e && e.postData && e.postData.contents) body = JSON.parse(e.postData.contents);
    var action = body.action || 'getstate';
    return json_(route_(action, body));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ok */ }
  }
}
