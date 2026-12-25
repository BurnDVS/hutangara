const MINIMUM = 5000;
const RECEIPT_LIMIT = 3 * 1024 * 1024;
const RECEIPT_COLUMN = 6;
const EMAIL_COLUMN = 7;
const EMAIL_HEADER = 'Status E-mel Ara';
const RECEIPT_TYPES = {'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png'};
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

// Private values stay in Script Properties, never in this public repository.
// TOTAL_CENTS: original debt in sen. VIEWER_NAME: name used in the email greeting.
function totalCents_() {
  const value = PropertiesService.getScriptProperties().getProperty('TOTAL_CENTS');
  if (!/^[1-9]\d{0,8}$/.test(value || '')) throw new Error('Tetapkan TOTAL_CENTS dalam Script Properties.');
  return Number(value);
}

function doGet() {
  return json_({ok: true, service: 'HutangAra', api: 6});
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents;
    if (!body || body.length > 2048 + RECEIPT_LIMIT * 4 / 3) return json_({ok: false, code: 'INPUT'});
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
    if (request.action !== 'read' && request.action !== 'record' && request.action !== 'receipt') {
      return json_({ok: false, code: 'INPUT'});
    }
    if (request.action === 'record' && role !== 'owner') {
      return json_({ok: false, code: 'FORBIDDEN'});
    }
    const folderId = props.getProperty('RECEIPT_FOLDER_ID');
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return json_({ok: false, code: 'BUSY'});
    try {
      const tab = ledger_(SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID')));
      const state = state_(tab);
      if (request.action === 'receipt') return json_(readReceipt_(folderId, state, request.receiptId));
      if (role === 'viewer') {
        const {total, paid, balance, payments} = state;
        return json_({ok: true, role, total, paid, balance, payments: payments.map(({date, cents, receiptId}) => ({date, cents, receiptId}))});
      }
      state.role = role;
      state.receiptUploads = Boolean(folderId);
      if (request.action === 'read') return json_(state);
      const candidate = payment_(request);
      if (!candidate) return json_({ok: false, code: 'INPUT'});
      const existing = state.payments.find(row => row.id === candidate.id);
      if (existing) {
        const same = existing.cents === candidate.cents && existing.date === candidate.date && existing.note === candidate.note && Boolean(existing.receiptId) === Boolean(request.receipt);
        return json_(same ? state : {ok: false, code: 'DUPLICATE'});
      }
      const error = amountError_(candidate.cents, state.balance);
      if (error) return json_({ok: false, code: error});
      let receiptId = '';
      if (request.receipt !== undefined) {
        const proof = receiptProof_(request.receipt);
        if (!proof) return json_({ok: false, code: 'RECEIPT_FILE'});
        const folder = receiptFolder_(folderId);
        if (!folder) return json_({ok: false, code: 'RECEIPT_FOLDER'});
        const receiptHeader = tab.getRange(1, RECEIPT_COLUMN);
        if (receiptHeader.getValue() === '') receiptHeader.setValue('ID Bukti Pindahan');
        if (receiptHeader.getValue() !== 'ID Bukti Pindahan') {
          return json_({ok: false, code: 'RECEIPT_FOLDER'});
        }
        const name = 'HutangAra-' + candidate.id + '.' + proof.extension;
        const previouslyUploaded = folder.getFilesByName(name);
        const file = previouslyUploaded.hasNext()
          ? previouslyUploaded.next()
          : folder.createFile(Utilities.newBlob(proof.bytes, proof.mime, name));
        receiptId = file.getId();
      }
      const next = tab.getLastRow() + 1;
      const values = [candidate.id, candidate.date, candidate.cents / 100, candidate.note ? "'" + candidate.note : '', new Date()];
      const viewer = email_(props.getProperty('VIEWER_EMAIL'));
      if (viewer) {
        const header = tab.getRange(1, EMAIL_COLUMN);
        if (header.getValue() === '') {
          if (next > 2 && !tab.getRange(2, EMAIL_COLUMN, next - 2, 1).isBlank()) {
            throw new Error('Lajur status e-mel sudah digunakan.');
          }
          header.setValue(EMAIL_HEADER);
        }
        if (header.getValue() !== EMAIL_HEADER) throw new Error('Tajuk lajur status e-mel berubah.');
        values.push(receiptId, 'pending');
      } else if (receiptId) {
        values.push(receiptId);
      }
      tab.getRange(next, 1, 1, values.length).setValues([values]);
      SpreadsheetApp.flush();
      if (viewer) sendPaymentEmail_(tab.getRange(next, EMAIL_COLUMN), viewer, candidate, state.balance - candidate.cents);
      return json_({...state_(tab), role, receiptUploads: Boolean(folderId)});
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.error(error.message);
    return json_({ok: false, code: 'SERVER'});
  }
}

// Run once from the editor to authorise mail and install the retry trigger.
function setupPaymentEmails() {
  if (!email_(PropertiesService.getScriptProperties().getProperty('VIEWER_EMAIL'))) {
    throw new Error('Tetapkan VIEWER_EMAIL sebelum mengaktifkan notifikasi.');
  }
  MailApp.getRemainingDailyQuota();
  if (!ScriptApp.getProjectTriggers().some(trigger => trigger.getHandlerFunction() === 'retryPaymentEmails')) {
    ScriptApp.newTrigger('retryPaymentEmails').timeBased().everyMinutes(15).create();
  }
  console.log('Notifikasi bayaran sedia. Percubaan semula setiap 15 minit.');
}

function retryPaymentEmails() {
  const props = PropertiesService.getScriptProperties();
  const viewer = email_(props.getProperty('VIEWER_EMAIL'));
  if (!viewer) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const tab = ledger_(SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID')));
    const count = tab.getLastRow() - 1;
    if (!count || tab.getRange(1, EMAIL_COLUMN).getValue() !== EMAIL_HEADER) return;
    const rows = tab.getRange(2, 1, count, EMAIL_COLUMN).getValues();
    const payments = new Map(state_(tab).payments.map(payment => [payment.id, payment]));
    let balance = totalCents_();
    for (const [index, row] of rows.entries()) {
      const payment = payments.get(row[0]);
      if (!payment) continue;
      balance -= payment.cents;
      if (row[EMAIL_COLUMN - 1] === 'pending' &&
          !sendPaymentEmail_(tab.getRange(index + 2, EMAIL_COLUMN), viewer, payment, balance)) return;
    }
  } finally {
    lock.releaseLock();
  }
}

function paymentEmail_(viewer, payment, balance, name = '') {
  const format = cents => 'RM' + (cents / 100).toLocaleString('en-MY', {
    minimumFractionDigits: 2, maximumFractionDigits: 2
  });
  return {
    to: viewer,
    name: 'HutangAra',
    subject: 'HutangAra: Bayaran direkodkan',
    body: [
      name ? 'Hai ' + name + ',' : 'Hai,', '',
      'Bayaran ' + format(payment.cents) + ' pada ' + payment.date.split('-').reverse().join('/') + ' telah direkodkan.',
      'Baki selepas bayaran ini: ' + format(balance), '',
      'Semak rekod bayaran di ' + REDIRECT_URI
    ].join('\n')
  };
}

function sendPaymentEmail_(status, viewer, payment, balance) {
  try {
    const name = (PropertiesService.getScriptProperties().getProperty('VIEWER_NAME') || '').trim();
    MailApp.sendEmail(paymentEmail_(viewer, payment, balance, name));
    status.setValue('sent');
    SpreadsheetApp.flush();
    return true;
  } catch (_) {
    console.warn('Notifikasi HutangAra masih menunggu penghantaran. ID rekod: ' + payment.id);
    return false;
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
  const hasReceipts = tab.getRange(1, RECEIPT_COLUMN).getValue() === 'ID Bukti Pindahan';
  const rows = count ? tab.getRange(2, 1, count, hasReceipts ? RECEIPT_COLUMN : HEADERS.length).getValues() : [];
  const total = totalCents_();
  const payments = [];
  const ids = new Set();
  let paid = 0;
  for (const [id, date, amount, note, recorded, receiptId = ''] of rows) {
    if ([id, date, amount, note, recorded, receiptId].every(value => value === '')) continue;
    const cents = Math.round(amount * 100);
    if (!id || ids.has(id) || !date || typeof amount !== 'number' || amountError_(cents, total - paid)) {
      throw new Error('Rekod transaksi tidak sah. Semak jadual transaksi.');
    }
    ids.add(id);
    paid += cents;
    payments.push({id, date: date instanceof Date ? Utilities.formatDate(date, ZONE, 'yyyy-MM-dd') : String(date), cents, note: String(note), ...(receiptId ? {receiptId: String(receiptId)} : {})});
  }
  return {ok: true, total, minimum: MINIMUM, paid, balance: total - paid, payments: payments.reverse()};
}

function receiptFolder_(folderId) {
  if (!folderId) return null;
  const folder = DriveApp.getFolderById(folderId);
  if (folder.isTrashed() || folder.getSharingAccess() !== DriveApp.Access.PRIVATE) return null;
  const owner = email_(folder.getOwner().getEmail());
  const members = folder.getEditors().concat(folder.getViewers());
  return owner && members.every(user => email_(user.getEmail()) === owner) ? folder : null;
}

function checkReceiptFolder() {
  const folderId = PropertiesService.getScriptProperties().getProperty('RECEIPT_FOLDER_ID');
  if (!receiptFolder_(folderId)) throw new Error('Folder bukti pindahan belum tersedia atau tidak private.');
  console.log('Folder bukti pindahan sedia.');
}

function receiptProof_(receipt) {
  if (!receipt || !Object.prototype.hasOwnProperty.call(RECEIPT_TYPES, receipt.mime)) return null;
  if (typeof receipt.data !== 'string' || !receipt.data || receipt.data.length > RECEIPT_LIMIT * 4 / 3) return null;
  let bytes;
  try { bytes = Utilities.base64Decode(receipt.data); } catch (_) { return null; }
  if (bytes.length > RECEIPT_LIMIT) return null;
  const signatures = {
    'application/pdf': [37, 80, 68, 70, 45],
    'image/jpeg': [255, 216, 255],
    'image/png': [137, 80, 78, 71, 13, 10, 26, 10]
  };
  if (!signatures[receipt.mime].every((byte, index) => (bytes[index] & 255) === byte)) return null;
  return {bytes, mime: receipt.mime, extension: RECEIPT_TYPES[receipt.mime]};
}

function readReceipt_(folderId, state, receiptId) {
  if (typeof receiptId !== 'string' || !receiptId || !state.payments.some(payment => payment.receiptId === receiptId)) {
    return {ok: false, code: 'RECEIPT_MISSING'};
  }
  const folder = receiptFolder_(folderId);
  if (!folder) return {ok: false, code: 'RECEIPT_FOLDER'};
  const file = DriveApp.getFileById(receiptId);
  const parents = file.getParents();
  let inFolder = false;
  while (parents.hasNext()) {
    if (parents.next().getId() === folderId) inFolder = true;
  }
  const mime = file.getMimeType();
  if (!inFolder || file.isTrashed() || !Object.prototype.hasOwnProperty.call(RECEIPT_TYPES, mime) || file.getSize() > RECEIPT_LIMIT) {
    return {ok: false, code: 'RECEIPT_MISSING'};
  }
  return {ok: true, mime, extension: RECEIPT_TYPES[mime], data: Utilities.base64Encode(file.getBlob().getBytes())};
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
  const email = paymentEmail_('viewer@example.com', sample, 95000);
  const checks = [
    email.to === 'viewer@example.com' && email.body.includes('RM50.00') && email.body.includes('RM950.00') && email.body.includes('01/01/2024') && email.body.includes(REDIRECT_URI),
    amountError_(4999, 100000) === 'MIN',
    amountError_(5000, 100000) === '',
    amountError_(100001, 100000) === 'OVER',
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
