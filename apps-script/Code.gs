/** حسابات دور النشر: خادم البيانات. يُلصق في Extensions > Apps Script داخل شيت جوجل.
 * الأذونات في appsscript.json: هذا الشيت، وملفات Drive التي ينشئها التطبيق فقط.
 */
var SEED = null; /*SEED*/

var T_TX = 'العمليات', T_PUB = 'الدور', T_USERS = 'المستخدمون', T_LOG = 'سجل التعديلات', T_SHIP = 'الحاويات', T_BOOK = 'كتب الحاويات';
var HEAD = {};
HEAD[T_TX] = ['المعرّف', 'التاريخ', 'دار النشر', 'النوع', 'المبلغ', 'الطرود', 'البيان', 'تاريخ الدفع', 'العملة', 'المرفق'];
HEAD[T_PUB] = ['دار النشر', 'الجناح', 'المسؤول', 'التليفون', 'ملاحظة'];
HEAD[T_USERS] = ['الاسم', 'الصلاحية', 'مفعّل', 'بصمة الرمز', 'تاريخ الإضافة'];
HEAD[T_LOG] = ['الوقت', 'المستخدم', 'الإجراء', 'المعرّف', 'قبل', 'بعد'];
HEAD[T_SHIP] = ['الحاوية', 'م', 'دار النشر', 'عدد الطرود', 'تاريخ الاستلام', 'المسؤول', 'التليفون', 'ملاحظة'];
HEAD[T_BOOK] = ['الحاوية', 'م', 'الكرتونة', 'الكتاب', 'المؤلف', 'العدد', 'دار النشر'];
var EDITOR = 'محرر', VIEWER = 'مشاهد', YES = 'نعم', NO = 'لا';
var CUR = { '$': 'دولار', 'ج.م': 'جنيه مصري', 'ر.س': 'ريال سعودي', '£': 'جنيه إسترليني' };
var FROM = 'عليه', TO = 'له';
var TYPES = { 'image/jpeg': '.jpg', 'image/png': '.png', 'image/webp': '.webp', 'application/pdf': '.pdf' };
var MAX_B64 = 7000000; // نحو 5 ميجابايت

function onOpen() {
  SpreadsheetApp.getUi().createMenu('حسابات الدور')
    .addItem('1. تجهيز الشيت', 'setup')
    .addItem('2. إضافة مستخدم', 'addUser')
    .addItem('إيقاف مستخدم', 'disableUser')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEAD).forEach(function (name) {
    var old = ss.getSheetByName(name);
    if (old) { // يضيف الأعمدة الجديدة إلى شيت جُهّز من قبل
      old.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]);
      return;
    }
    var sh = ss.insertSheet(name);
    // نص عادي حتى لا تُحذف أصفار التليفونات أو ينقلب اليوم والشهر
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  });
  var added = 0;
  var empty = sheet_(T_TX).getLastRow() < 2 && sheet_(T_PUB).getLastRow() < 2;
  var seed = empty ? SEED || seedFromCell_() : null;
  if (seed) {
    append_(T_PUB, Object.keys(seed.publishersMeta).map(function (n) {
      var m = seed.publishersMeta[n];
      return [n, m.booth || '', m.contact || '', m.phone || '', m.sheetNote || ''];
    }));
    append_(T_TX, seed.transactions.map(txRow_));
    added = seed.transactions.length;
    if (!SEED) ss.getSheets()[0].getRange(1, 1, 3, 1).clearContent();
  }
  SpreadsheetApp.getUi().alert('تم تجهيز الشيت.' + (added ? ' نُقلت ' + added + ' عملية.' : '') + '\nالخطوة التالية: إضافة مستخدم.');
}

/** بيانات البداية من الخلية A1 في أول تبويب، وتُمسح بعد نقلها. */
function seedFromCell_() {
  var m = /const SEED_DATA = (\{.*\});/.exec(ss_().getSheets()[0].getRange(1, 1).getValue());
  return m ? JSON.parse(m[1]) : null;
}

function addUser() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('إضافة مستخدم', 'اسم المستخدم:', ui.ButtonSet.OK_CANCEL);
  var name = r.getResponseText().trim();
  if (r.getSelectedButton() !== ui.Button.OK || !name) return;
  if (rows_(T_USERS).some(function (u) { return String(u[0]).trim() === name && u[2] === YES; })) {
    ui.alert('يوجد مستخدم مفعّل بهذا الاسم. أوقفه أولًا لإصدار رمز جديد.');
    return;
  }
  var a = ui.alert('صلاحية ' + name, 'هل يُسمح له بالإضافة والتعديل والحذف؟\nنعم = محرر، لا = مشاهد فقط', ui.ButtonSet.YES_NO_CANCEL);
  if (a !== ui.Button.YES && a !== ui.Button.NO) return;
  var code = newCode_();
  append_(T_USERS, [[name, a === ui.Button.YES ? EDITOR : VIEWER, YES, hash_(clean_(code)), new Date().toISOString()]]);
  ui.alert('رمز دخول ' + name, code + '\n\nانسخه الآن وأرسله له وحده. لن يظهر مرة أخرى.', ui.ButtonSet.OK);
}

function disableUser() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('إيقاف مستخدم', 'اسم المستخدم:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = r.getResponseText().trim(), n = 0;
  rows_(T_USERS).forEach(function (u, i) {
    if (String(u[0]).trim() === name && u[2] === YES) { sheet_(T_USERS).getRange(i + 2, 3).setValue(NO); n++; }
  });
  ui.alert(n ? 'تم إيقاف ' + name + '.' : 'لا يوجد مستخدم مفعّل بهذا الاسم.');
}

function doGet() { return out_({ ok: true, service: 'publishing-accounts' }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var user = auth_(req.code);
    if (!user) return out_({ ok: false, error: 'unauthorized' });
    if (req.action === 'file') return out_({ ok: true, file: file_(req) });
    if (req.action !== 'list' && req.action !== 'books' && user.role !== EDITOR) return out_({ ok: false, error: 'forbidden' });
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return out_({ ok: false, error: 'busy' });
    try {
      if (req.action === 'ship_save') saveShip_(req, user);
      if (req.action === 'ship_delete') removeShip_(req, user);
      if (/^(books|ship_save|ship_delete)$/.test(req.action)) {
        SpreadsheetApp.flush();
        return out_({ ok: true, shipments: shipments_() });
      }
      var extra = {};
      if (req.action === 'save') save_(req, user);
      else if (req.action === 'delete') remove_(req, user);
      else if (req.action === 'attach') attach_(req, user);
      else if (req.action === 'import') extra = import_(req, user);
      else if (req.action !== 'list') fail_('bad_request');
      SpreadsheetApp.flush();
      var snap = snapshot_();
      return out_({ ok: true, user: user, transactions: snap.tx, publishersMeta: snap.pubs, problems: snap.problems, files: typeof Drive !== 'undefined', books: ss_().getSheetByName(T_SHIP) ? 2 : 0, result: extra });
    } finally { lock.releaseLock(); }
  } catch (err) {
    if (err && err.code) return out_({ ok: false, error: err.code });
    console.error(err);
    return out_({ ok: false, error: 'server' });
  }
}

function save_(req, user) {
  var tx = validTx_(req.tx);
  tx.publisher = ensurePub_(tx.publisher, req.booth);
  var cur = find_(tx.id);
  if (cur && cur.tx.file) tx.file = cur.tx.file; // التعديل لا يمسح المرفق
  if (!cur) {
    if (req.rev) fail_('conflict'); // حُذفت أثناء التعديل
    append_(T_TX, [txRow_(tx)]);
    log_(user, 'إضافة', tx.id, '', tx);
    return;
  }
  if (!req.rev) { // إعادة إرسال بعد انقطاع: لا تُكرَّر العملية
    if (rev_(tx) === cur.tx.rev) return;
    fail_('conflict');
  }
  if (req.rev !== cur.tx.rev) fail_('conflict');
  write_(T_TX, cur.row, [txRow_(tx)]);
  log_(user, 'تعديل', tx.id, cur.tx, tx);
}

/** يحفظ صورة الفاتورة أو ملفها خاصًا في Drive المالك ويربطه بالعملية. */
function attach_(req, user) {
  var cur = find_(String(req.id || ''));
  if (!cur) fail_('conflict');
  var mime = String(req.mime || ''), data = String(req.data || '');
  if (!TYPES.hasOwnProperty(mime) || !data || data.length > MAX_B64) fail_('bad_file');
  var name = 'فاتورة ' + cur.tx.publisher + ' ' + (cur.tx.date || '') + TYPES[mime];
  var blob = Utilities.newBlob(Utilities.base64Decode(data), mime, name);
  var made = Drive.Files.create({ name: name, parents: [folder_()] }, blob);
  var head = sheet_(T_TX).getRange(1, HEAD[T_TX].length);
  if (!head.getValue()) head.setValue('المرفق').setFontWeight('bold');
  sheet_(T_TX).getRange(cur.row, HEAD[T_TX].length).setNumberFormat('@').setValue(made.id);
  log_(user, 'مرفق', cur.tx.id, cur.tx.file || '', made.id);
}

/** يعيد المرفق لمن معه رمز صحيح؛ الملف نفسه لا يُشارك برابط عام. */
function file_(req) {
  var cur = find_(String(req.id || ''));
  if (!cur || !cur.tx.file) fail_('no_file');
  var url = 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(cur.tx.file) + '?alt=media';
  var r = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) fail_('no_file');
  var blob = r.getBlob(), mime = String(blob.getContentType()).split(';')[0];
  return { mime: TYPES.hasOwnProperty(mime) ? mime : 'application/octet-stream', data: Utilities.base64Encode(blob.getBytes()) };
}

function folder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('folder');
  if (id) return id;
  id = Drive.Files.create({ name: 'مرفقات حسابات دور النشر', mimeType: 'application/vnd.google-apps.folder' }).id;
  props.setProperty('folder', id);
  return id;
}

function remove_(req, user) {
  var cur = find_(String(req.id || ''));
  if (!cur) return;
  if (req.rev !== cur.tx.rev) fail_('conflict');
  sheet_(T_TX).deleteRow(cur.row);
  log_(user, 'حذف', cur.tx.id, cur.tx, '');
}

function import_(req, user) {
  var list = req.items;
  if (!Array.isArray(list) || !list.length || list.length > 2000) fail_('bad_request');
  var have = {}, add = [];
  readTx_().list.forEach(function (r) { have[r.tx.id] = 1; });
  list = list.map(validTx_);
  list.forEach(function (tx) {
    if (have[tx.id]) return;
    have[tx.id] = 1;
    add.push(tx);
  });
  var names = {};
  add.forEach(function (tx) {
    var k = norm_(tx.publisher);
    if (!names[k]) names[k] = ensurePub_(tx.publisher, '');
    tx.publisher = names[k];
  });
  if (add.length) {
    append_(T_TX, add.map(txRow_));
    log_(user, 'استيراد', '', '', { count: add.length, ids: add.map(function (t) { return t.id; }).join(' ').slice(0, 20000) });
  }
  return { added: add.length, skipped: list.length - add.length };
}

function snapshot_() {
  var r = readTx_(), pubs = {};
  rows_(T_PUB).forEach(function (p) {
    var n = text_(p[0]);
    if (n) pubs[n] = { booth: text_(p[1]), contact: text_(p[2]), phone: text_(p[3]), sheetNote: text_(p[4]) };
  });
  return { tx: r.list.map(function (x) { return x.tx; }), pubs: pubs, problems: r.problems };
}

/** يقرأ العمليات، ويعطي معرّفًا لأي صف أُضيف يدويًا في الشيت أو نُسخ. */
function readTx_() {
  var seen = {}, list = [], problems = [];
  rows_(T_TX).forEach(function (r, i) {
    if (r.every(function (c) { return c === ''; })) return;
    var row = i + 2, type = text_(r[3]), amount = num_(r[4]), date = date_(r[1]), pub = text_(r[2]), cur = cur_(r[8]);
    if (!pub || !(amount > 0) || (type !== FROM && type !== TO) || date === null || !cur) { problems.push(row); return; }
    var id = text_(r[0]);
    if (!/^[\w-]{1,80}$/.test(id) || seen[id]) {
      id = 'sh_' + Utilities.getUuid();
      write_(T_TX, row, [[id]]);
    }
    seen[id] = 1;
    var file = text_(r[9]);
    var tx = { id: id, date: date, publisher: pub, type: type === FROM ? 'from_them' : 'to_them', amount: amount, currency: cur,
      parcels: Math.floor(num_(r[5])) || null, note: text_(r[6]), payDate: date_(r[7]) || '' };
    if (/^[\w-]{10,100}$/.test(file)) tx.file = file;
    tx.rev = rev_(tx);
    list.push({ row: row, tx: tx });
  });
  return { list: list, problems: problems };
}

/** محتويات الحاويات. يرتبط الكتاب بطرده بعمودي «الحاوية» و«م». */
function shipments_() {
  if (!ss_().getSheetByName(T_SHIP)) return [];
  var list = [], by = {};
  rows_(T_SHIP).forEach(function (r) {
    if (!text_(r[2])) return;
    var s = { container: text_(r[0]), no: text_(r[1]), publisher: text_(r[2]), parcels: num_(r[3]) || 0,
      date: r[4] instanceof Date ? date_(r[4]) : text_(r[4]), contact: text_(r[5]), phone: text_(r[6]), note: text_(r[7]), books: [] };
    list.push(s);
    by[shipKey_(r[0], r[1])] = s;
  });
  if (ss_().getSheetByName(T_BOOK)) rows_(T_BOOK).forEach(function (r) {
    var s = by[shipKey_(r[0], r[1])];
    // كل كتاب: [الكرتونة، الاسم، المؤلف، العدد]
    if (s && text_(r[3])) s.books.push([text_(r[2]), text_(r[3]), text_(r[4]), num_(r[5]) || 0]);
  });
  list.forEach(function (s) { s.rev = shipRev_(s); });
  return list;
}
function shipKey_(container, no) { return norm_(text_(container)) + '|' + latin_(text_(no)); }
function shipRev_(s) { return hash_(JSON.stringify([s.publisher, s.parcels, s.date, s.contact, s.phone, s.note, s.books])).slice(0, 16); }

function saveShip_(req, user) {
  var s = validShip_(req.ship), key = shipKey_(s.container, s.no), all = shipments_();
  all.forEach(function (x) { if (norm_(x.container) === norm_(s.container)) s.container = x.container; });
  var old = findShip_(all, key);
  if (!old && req.rev) fail_('conflict');
  if (old && !req.rev) { // إعادة إرسال بعد انقطاع: لا يُكرَّر الطرد
    if (old.rev === shipRev_(s)) return;
    fail_('conflict');
  }
  if (old && req.rev !== old.rev) fail_('conflict');
  var row = [s.container, s.no, s.publisher, s.parcels, s.date, s.contact, s.phone, s.note], at = shipRows_(T_SHIP, key);
  putBooks_(key, s.books.map(function (b) { return [s.container, s.no, b[0], b[1], b[2], b[3], s.publisher]; }));
  if (at.length) write_(T_SHIP, at[at.length - 1], [row]); else append_(T_SHIP, [row]);
  log_(user, old ? 'تعديل طرد' : 'إضافة طرد', s.container + ' / ' + s.no, old || '', s);
}

function removeShip_(req, user) {
  var ship = req.ship || {}, key = shipKey_(ship.container, ship.no), old = findShip_(shipments_(), key);
  if (!old) return;
  if (req.rev !== old.rev) fail_('conflict');
  putBooks_(key, []);
  var at = shipRows_(T_SHIP, key);
  sheet_(T_SHIP).deleteRow(at[at.length - 1]);
  log_(user, 'حذف طرد', old.container + ' / ' + old.no, old, '');
}

function findShip_(list, key) {
  return list.filter(function (x) { return shipKey_(x.container, x.no) === key; }).pop() || null;
}
function shipRows_(name, key) {
  var at = [];
  rows_(name).forEach(function (r, i) {
    if (shipKey_(r[0], r[1]) === key && (name !== T_SHIP || text_(r[2]))) at.push(i + 2);
  });
  return at;
}
/** يستبدل كتب طرد واحد في مكانها: يكتب الجديد أولًا ثم يحذف القديم. */
function putBooks_(key, add) {
  var sh = sheet_(T_BOOK), at = shipRows_(T_BOOK, key), n = add.length;
  if (n && at.length) {
    sh.insertRowsBefore(at[0], n);
    write_(T_BOOK, at[0], add);
    at = at.map(function (r) { return r + n; });
  } else append_(T_BOOK, add);
  for (var i = at.length - 1; i >= 0;) {
    var j = i;
    while (j > 0 && at[j - 1] === at[j] - 1) j--;
    sh.deleteRows(at[j], i - j + 1);
    i = j - 1;
  }
}

function validShip_(t) {
  t = t || {};
  var s = function (v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max); };
  var out = { container: s(t.container, 100), no: s(t.no, 6), publisher: s(t.publisher, 200), parcels: Math.floor(Number(t.parcels)),
    date: s(t.date, 30), contact: s(t.contact, 200), phone: s(t.phone, 50), note: s(t.note, 1000) };
  if (!Array.isArray(t.books) || t.books.length > 1000) fail_('bad_request');
  out.books = t.books.map(function (b) {
    if (!Array.isArray(b)) fail_('bad_request');
    var q = Math.floor(Number(b[3]));
    if (!s(b[1], 500) || !(q >= 0 && q <= 1e7)) fail_('bad_request');
    return [s(b[0], 20), s(b[1], 500), s(b[2], 300), q];
  });
  if (!out.container || !/^[0-9]{1,6}$/.test(out.no) || !out.publisher || !(out.parcels >= 0 && out.parcels <= 100000)) fail_('bad_request');
  return out;
}

function find_(id) {
  return readTx_().list.filter(function (x) { return x.tx.id === id; })[0] || null;
}

function validTx_(t) {
  t = t || {};
  var s = function (v, max) { return String(v == null ? '' : v).trim().slice(0, max); };
  var tx = { id: s(t.id, 81), date: s(t.date, 10), publisher: s(t.publisher, 200).replace(/\s+/g, ' '), type: t.type,
    amount: Number(t.amount), currency: t.currency || '$', parcels: Math.floor(Number(t.parcels)) || null, note: s(t.note, 2000), payDate: s(t.payDate, 10) };
  var okDate = function (d) { return d === '' || date_(d) === d; };
  if (!CUR.hasOwnProperty(tx.currency) || !/^[\w-]{1,80}$/.test(tx.id) || !tx.publisher || !isFinite(tx.amount) || tx.amount <= 0 || tx.amount > 1e12 ||
    (tx.type !== 'from_them' && tx.type !== 'to_them') || !okDate(tx.date) || !okDate(tx.payDate) || tx.parcels < 0) fail_('bad_request');
  return tx;
}

function ensurePub_(name, booth) {
  booth = String(booth || '').trim().slice(0, 50);
  var k = norm_(name), rows = rows_(T_PUB);
  for (var i = 0; i < rows.length; i++) {
    if (norm_(text_(rows[i][0])) !== k) continue;
    if (booth && text_(rows[i][1]) !== booth) sheet_(T_PUB).getRange(i + 2, 2).setNumberFormat('@').setValue(safe_(booth));
    return text_(rows[i][0]);
  }
  append_(T_PUB, [[name, booth, '', '', '']]);
  return name;
}

function auth_(code) {
  code = clean_(code);
  if (code.length < 16) return null;
  var h = hash_(code);
  var u = rows_(T_USERS).filter(function (r) { return r[3] === h && r[2] === YES; })[0];
  return u ? { name: String(u[0]), role: u[1] === EDITOR ? EDITOR : VIEWER } : null;
}

function newCode_() {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  var abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = '';
  for (var i = 0; i < 20; i++) s += (i && i % 5 === 0 ? '-' : '') + abc[(b[i] + 256) % 32];
  return s;
}
function clean_(c) { return String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
function rev_(t) {
  return hash_(JSON.stringify([t.date || '', t.publisher, t.type, Number(t.amount), t.parcels || null, t.note || '', t.payDate || '', t.currency || '$'].concat(t.file ? [t.file] : []))).slice(0, 16);
}
function norm_(s) {
  return String(s || '').trim().replace(/[\u064B-\u065F\u0670\u0640]/g, '').replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي').replace(/\s+/g, ' ').toLowerCase();
}

function txRow_(t) {
  return [t.id, t.date || '', t.publisher, t.type === 'from_them' ? FROM : TO, t.amount, t.parcels || '', t.note || '', t.payDate || '', CUR[t.currency || '$'], t.file || ''];
}
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { return ss_().getSheetByName(name) || fail_('not_ready'); }
function rows_(name) {
  var sh = sheet_(name), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, HEAD[name].length).getValues() : [];
}
function write_(name, row, values) {
  sheet_(name).getRange(row, 1, values.length, values[0].length).setNumberFormat('@')
    .setValues(values.map(function (r) { return r.map(function (v) { return safe_(v); }); }));
}
function append_(name, values) {
  if (!values.length) return;
  var sh = sheet_(name), row = sh.getLastRow() + 1, need = row + values.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
  write_(name, row, values);
}
function log_(user, action, id, before, after) {
  var j = function (v) { return v ? JSON.stringify(v).slice(0, 45000) : ''; };
  append_(T_LOG, [[new Date().toISOString(), user.name, action, id, j(before), j(after)]]);
}
/** يمنع تفسير النص كمعادلة. */
function safe_(v) { v = String(v == null ? '' : v); return v.charAt(0) === '=' ? '\u200B' + v : v; }
/** عملة الصف: الفارغ دولار، وnull لغير المعروف. */
function cur_(v) {
  var s = norm_(text_(v));
  if (!s) return '$';
  if (s === '£' || s === 'gbp' || s.indexOf('سترلين') >= 0) return '£';
  if (s === '$' || s === 'usd' || s.indexOf('دولار') >= 0) return '$';
  if (s === 'ر.س' || s === 'sar' || s.indexOf('ريال') >= 0) return 'ر.س';
  if (s === 'ج.م' || s === 'egp' || s.indexOf('جنيه') >= 0) return 'ج.م';
  return null;
}
function text_(v) { return String(v == null ? '' : v).replace(/^\u200B/, '').trim(); }
function latin_(s) { return s.replace(/[٠-٩]/g, function (d) { return d.charCodeAt(0) - 1632; }); }
function num_(v) { return typeof v === 'number' ? v : Number(latin_(text_(v)).replace(/[,،٬$\s]/g, '').replace('٫', '.')); }
/** YYYY-MM-DD أو يوم/شهر/سنة. يعيد '' للفارغ وnull لغير الصالح. */
function date_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  var s = latin_(text_(v)), m, y, mo, d;
  if (!s) return '';
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = /^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/.exec(s))) { y = +m[3]; mo = +m[2]; d = +m[1]; }
  else return null;
  var t = new Date(Date.UTC(y, mo - 1, d));
  if (t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return null;
  return t.toISOString().slice(0, 10);
}
function fail_(code) { var e = new Error(code); e.code = code; throw e; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
