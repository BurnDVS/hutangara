const TOTAL = 300000;
const MINIMUM = 5000;
const ZONE = 'Asia/Kuala_Lumpur';
const HEADERS = ['ID', 'Tarikh Bayaran', 'Amaun (RM)', 'Catatan', 'Direkod Pada'];

// Run from the bound Apps Script editor before deploying. Safe to rerun.
function setupHutangAra() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!sheet) throw new Error('Buka Apps Script daripada Sheet HutangAra.');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SPREADSHEET_ID', sheet.getId());
  if (!props.getProperty('ACCESS_KEY')) {
    props.setProperty('ACCESS_KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''));
  }
  ledger_(sheet);
  console.log('Persediaan HutangAra siap. Kunci tersedia dalam Script Properties.');
}

function doGet() {
  return json_({ok: true, service: 'HutangAra', api: 1});
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents;
    if (!body || body.length > 2048) return json_({ok: false, code: 'INPUT'});
    let request;
    try { request = JSON.parse(body); } catch (_) { return json_({ok: false, code: 'INPUT'}); }
    const props = PropertiesService.getScriptProperties();
    if (!request || !authorised_(request.key, props.getProperty('ACCESS_KEY'))) {
      return json_({ok: false, code: 'AUTH'});
    }
    if (request.action !== 'read' && request.action !== 'record') {
      return json_({ok: false, code: 'INPUT'});
    }
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return json_({ok: false, code: 'BUSY'});
    try {
      const tab = ledger_(SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID')));
      const state = state_(tab);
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

function authorised_(key, expected) {
  if (!expected || typeof key !== 'string' || !/^[a-f0-9]{64}$/.test(key)) return false;
  let diff = key.length ^ expected.length;
  for (let i = 0; i < 64; i++) diff |= key.charCodeAt(i) ^ expected.charCodeAt(i);
  return diff === 0;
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
    authorised_(key, key) && !authorised_(key, 'b' + key.slice(1)),
    payment_(sample).note === 'Catatan',
    payment_({...sample, date: '2024-02-30'}) === null,
    payment_({...sample, cents: 5000.5}) === null
  ];
  if (checks.some(result => !result)) throw new Error('Ujian gagal: ' + JSON.stringify(checks));
  console.log(checks.length + '/' + checks.length + ' ujian lulus.');
}
