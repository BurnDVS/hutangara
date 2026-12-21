const TOTAL = 300000;
const MINIMUM = 5000;
const REDIRECT_URI = 'https://burndvs.github.io/hutangara/';
const ZONE = 'Asia/Kuala_Lumpur';
const HEADERS = ['ID', 'Tarikh Bayaran', 'Amaun (RM)', 'Catatan', 'Direkod Pada'];

// Run from the bound Apps Script editor before deploying. Safe to rerun.
function setupHutangAra() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!sheet) throw new Error('Buka Apps Script daripada Sheet HutangAra.');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SPREADSHEET_ID', sheet.getId());
  ledger_(sheet);
  console.log('Persediaan Sheet HutangAra siap.');
}

function doGet() {
  return json_({ok: true, service: 'HutangAra', api: 3});
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents;
    if (!body || body.length > 2048) return json_({ok: false, code: 'INPUT'});
    let request;
    try { request = JSON.parse(body); } catch (_) { return json_({ok: false, code: 'INPUT'}); }
    const props = PropertiesService.getScriptProperties();
    if (!request || typeof request !== 'object') return json_({ok: false, code: 'INPUT'});
    if (request.action === 'exchange') return json_(exchange_(request, props));
    const role = sessionRole_(request.session, props);
    if (!role) return json_({ok: false, code: 'AUTH'});
    if (request.action === 'logout') {
      CacheService.getScriptCache().remove('session:' + request.session);
      return json_({ok: true});
    }
    if (request.action !== 'read' && request.action !== 'record') {
      return json_({ok: false, code: 'INPUT'});
    }
    if (request.action === 'record' && role !== 'owner') {
      return json_({ok: false, code: 'FORBIDDEN'});
    }
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return json_({ok: false, code: 'BUSY'});
    try {
      const tab = ledger_(SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID')));
      const state = state_(tab);
      if (role === 'viewer') {
        const {total, paid, balance, payments} = state;
        return json_({ok: true, role, total, paid, balance, payments: payments.map(({date, cents}) => ({date, cents}))});
      }
      state.role = role;
      if (request.action === 'read') return json_(state);
      const candidate = payment_(request);
      if (!candidate) return json_({ok: false, code: 'INPUT'});
      const existing = state.payments.find(row => row.id === candidate.id);
      if (existing) {
        const same = existing.cents === candidate.cents && existing.date === candidate.date && existing.note === candidate.note;
        return json_(same ? state : {ok: false, code: 'DUPLICATE'});
      }
      const error = amountError_(candidate.cents, state.balance);
      if (error) return json_({ok: false, code: error});
      const now = new Date();
      const next = tab.getLastRow() + 1;
      const values = [candidate.id, candidate.date, candidate.cents / 100, candidate.note ? "'" + candidate.note : '', now];
      tab.getRange(next, 1, 1, HEADERS.length).setValues([values]);
      SpreadsheetApp.flush();
      return json_(state_(tab));
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.error(error.message);
    return json_({ok: false, code: 'SERVER'});
  }
}

function exchange_(request, props) {
  const client = props.getProperty('GOOGLE_CLIENT_ID');
  const secret = props.getProperty('GOOGLE_CLIENT_SECRET');
  const owner = email_(props.getProperty('OWNER_EMAIL'));
  if (!client || !secret || !owner) return {ok: false, code: 'CONFIG'};
  if (typeof request.code !== 'string' || request.code.length < 10 || request.code.length > 512 || !validToken_(request.verifier)) {
    return {ok: false, code: 'INPUT'};
  }
  const google = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
    method: 'post', muteHttpExceptions: true,
    payload: {
      code: request.code, client_id: client, client_secret: secret,
      redirect_uri: REDIRECT_URI, grant_type: 'authorization_code', code_verifier: request.verifier
    }
  });
  if (google.getResponseCode() !== 200) return {ok: false, code: 'GOOGLE'};
  const access = JSON.parse(google.getContentText()).access_token;
  if (!access) return {ok: false, code: 'GOOGLE'};
  const response = UrlFetchApp.fetch('https://openidconnect.googleapis.com/v1/userinfo', {
    headers: {Authorization: 'Bearer ' + access}, muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) return {ok: false, code: 'GOOGLE'};
  const identity = JSON.parse(response.getContentText());
  const email = email_(identity.email);
  if (!identity.sub || identity.email_verified !== true || !email) {
    return {ok: false, code: 'OWNER'};
  }
  const viewer = email_(props.getProperty('VIEWER_EMAIL'));
  const role = email === owner ? 'owner' : email === viewer ? 'viewer' : '';
  if (!role) return {ok: false, code: 'OWNER'};
  const session = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const grant = role === 'owner' ? '1' : 'viewer:' + email;
  CacheService.getScriptCache().put('session:' + session, grant, 3600);
  return {ok: true, session};
}

function validToken_(value) {
  return typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);
}

function email_(value) {
  return typeof value === 'string' ? value.trim().toLowerCase() : '';
}

function sessionRole_(token, props) {
  if (!validToken_(token)) return '';
  const grant = CacheService.getScriptCache().get('session:' + token);
  if (grant === '1') return 'owner';
  const viewer = email_(props.getProperty('VIEWER_EMAIL'));
  return viewer && grant === 'viewer:' + viewer ? 'viewer' : '';
}

function ledger_(sheet) {
  let tab = sheet.getSheetByName('Transaksi HutangAra');
  if (!tab) tab = sheet.insertSheet('Transaksi HutangAra');
  if (!tab.getLastRow()) {
    tab.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#e9ddfa');
    tab.setFrozenRows(1);
    tab.setColumnWidths(1, 5, 150);
    tab.setColumnWidth(4, 300);
    tab.getRange('B2:B').setNumberFormat('@');
    tab.getRange('C2:C').setNumberFormat('"RM" #,##0.00');
    tab.getRange('D2:D').setNumberFormat('@');
  }
  const headers = tab.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (HEADERS.some((header, index) => header !== headers[index])) throw new Error('Tajuk jadual transaksi berubah.');
  return tab;
}

function state_(tab) {
  const count = tab.getLastRow() - 1;
  const rows = count ? tab.getRange(2, 1, count, HEADERS.length).getValues() : [];
  const payments = [];
  const ids = new Set();
  let paid = 0;
  for (const [id, date, amount, note, recorded] of rows) {
    if ([id, date, amount, note, recorded].every(value => value === '')) continue;
    const cents = Math.round(amount * 100);
    if (!id || ids.has(id) || !date || typeof amount !== 'number' || amountError_(cents, TOTAL - paid)) {
      throw new Error('Rekod transaksi tidak sah. Semak jadual transaksi.');
    }
    ids.add(id);
    paid += cents;
    payments.push({id, date: date instanceof Date ? Utilities.formatDate(date, ZONE, 'yyyy-MM-dd') : String(date), cents, note: String(note)});
  }
  return {ok: true, total: TOTAL, minimum: MINIMUM, paid, balance: TOTAL - paid, payments: payments.reverse()};
}

function payment_(value) {
  if (typeof value.id !== 'string' || !/^[a-f0-9-]{36}$/.test(value.id) || !Number.isSafeInteger(value.cents)) return null;
  if (typeof value.date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value.date)) return null;
  const date = new Date(value.date + 'T00:00:00Z');
  if (!Number.isFinite(date.getTime()) || date.toISOString().slice(0, 10) !== value.date || value.date > Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd')) return null;
  if (typeof value.note !== 'string' || value.note.length > 160 || /[\u0000-\u001f\u007f]/.test(value.note)) return null;
  return {id: value.id, cents: value.cents, date: value.date, note: value.note.trim()};
}

function amountError_(cents, balance) {
  if (cents <= 0) return 'INPUT';
  if (cents > balance) return 'OVER';
  if (cents < MINIMUM && cents !== balance) return 'MIN';
  return '';
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

// Editor test. Validation only. No spreadsheet calls and no transaction writes.
function testHutangAra() {
  const key = 'a'.repeat(64);
  const sample = {id: Utilities.getUuid(), cents: 5000, date: '2024-01-01', note: ' Catatan '};
  const checks = [
    amountError_(4999, TOTAL) === 'MIN',
    amountError_(5000, TOTAL) === '',
    amountError_(300001, TOTAL) === 'OVER',
    amountError_(2500, 2500) === '',
    amountError_(0, 0) === 'INPUT',
    validToken_(key) && !validToken_('z' + key.slice(1)) && !sessionRole_('invalid', null),
    payment_(sample).note === 'Catatan',
    payment_({...sample, date: '2024-02-30'}) === null,
    payment_({...sample, cents: 5000.5}) === null
  ];
  if (checks.some(result => !result)) throw new Error('Ujian gagal: ' + JSON.stringify(checks));
  console.log(checks.length + '/' + checks.length + ' ujian lulus.');
}
