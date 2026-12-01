/**
 * บัญชีห้องเช่า — ฝั่งเซิร์ฟเวอร์ (Google Apps Script)
 *
 * หน้าที่: สมัครสมาชิก / เข้าสู่ระบบ และเก็บข้อมูลลง Google Sheets
 *  - ไฟล์ "บัญชีห้องเช่า - ผู้ใช้" 1 ไฟล์ เก็บรายชื่อบัญชี (รหัสผ่านเก็บเป็นค่าแฮช ไม่เก็บตัวจริง)
 *  - ไฟล์ "บัญชีห้องเช่า - <ชื่อ>" แยกต่อ 1 บัญชี มี 4 แท็บ: ห้อง / บิลรายเดือน / รายจ่ายซ่อม-ตกแต่ง / ตั้งค่า
 *
 * วิธีติดตั้งดูในไฟล์ คู่มือติดตั้ง.md
 */

var APP = 'บัญชีห้องเช่า';
var TZ = 'Asia/Bangkok';
var SESSION_DAYS = 30;
var HASH_ROUNDS = 400;

/* [key, type, หัวคอลัมน์]  type: s=ข้อความ n=ตัวเลข b=จริง/เท็จ c=คำนวณให้อัตโนมัติ */
var SCHEMA = {
  rooms: [
    ['id', 's', 'รหัส'], ['name', 's', 'ห้อง'], ['tenant', 's', 'ผู้เช่า'], ['phone', 's', 'เบอร์โทรผู้เช่า'],
    ['rent', 'n', 'ค่าเช่า (บาท)'], ['active', 'b', 'มีผู้เช่า']
  ],
  bills: [
    ['id', 's', 'รหัส'], ['month', 's', 'เดือน'], ['roomId', 's', 'รหัสห้อง'], ['roomName', 's', 'ห้อง'],
    ['rent', 'n', 'ค่าเช่า'], ['ePrev', 'n', 'มิเตอร์ไฟก่อนหน้า'], ['eCurr', 'n', 'มิเตอร์ไฟปัจจุบัน'], ['eRate', 'n', 'ไฟ บาท/หน่วย'],
    ['wPrev', 'n', 'มิเตอร์น้ำก่อนหน้า'], ['wCurr', 'n', 'มิเตอร์น้ำปัจจุบัน'], ['wRate', 'n', 'น้ำ บาท/หน่วย'],
    ['other', 'n', 'ค่าอื่นๆ'], ['otherNote', 's', 'รายการค่าอื่นๆ'], ['dueDate', 's', 'ครบกำหนด'],
    ['paid', 'b', 'ชำระแล้ว'], ['paidDate', 's', 'วันที่ชำระ'],
    ['eUnits', 'c', 'หน่วยไฟ'], ['wUnits', 'c', 'หน่วยน้ำ'], ['elec', 'c', 'ค่าไฟ'], ['water', 'c', 'ค่าน้ำ'], ['total', 'c', 'รวมที่ต้องจ่าย']
  ],
  expenses: [
    ['id', 's', 'รหัส'], ['date', 's', 'วันที่'], ['roomId', 's', 'รหัสห้อง'], ['roomName', 's', 'ห้อง'],
    ['category', 's', 'ประเภท'], ['desc', 's', 'รายละเอียด'], ['amount', 'n', 'จำนวนเงิน (บาท)']
  ]
};
var SHEET_NAME = { rooms: 'ห้อง', bills: 'บิลรายเดือน', expenses: 'รายจ่ายซ่อม-ตกแต่ง', profile: 'ตั้งค่า' };
var PROFILE = [
  ['name', 'ชื่อผู้ให้เช่า', 's'], ['address', 'ที่อยู่', 's'], ['phone', 'เบอร์โทร', 's'], ['bank', 'ช่องทางรับเงิน', 's'],
  ['note', 'หมายเหตุท้ายใบเก็บเงิน', 's'], ['rateElec', 'ค่าไฟ บาท/หน่วย', 'n'], ['rateWater', 'ค่าน้ำ บาท/หน่วย', 'n'], ['dueDay', 'ครบกำหนดวันที่', 'n']
];
var USER_HEAD = ['รหัส', 'ชื่อ (คีย์)', 'ชื่อ', 'เบอร์โทร', 'salt', 'hash', 'ไฟล์ข้อมูล (ID)', 'สมัครเมื่อ'];

/* ---------- จุดรับคำขอ ---------- */

function doGet() {
  return ContentService.createTextOutput(APP + ' API พร้อมใช้งาน');
}

function doPost(e) {
  var res;
  try {
    var req = JSON.parse(e.postData.contents);
    res = route_(req);
    res.ok = true;
  } catch (err) {
    res = { ok: false, error: err.code || 'server', message: err.userMessage || 'เกิดข้อผิดพลาดในระบบ ลองใหม่อีกครั้ง' };
    if (!err.code) console.error(err && err.stack ? err.stack : String(err));
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/** กดรันครั้งแรกจากหน้าแก้ไขสคริปต์ เพื่ออนุญาตสิทธิ์ Sheets/Drive และสร้างไฟล์ผู้ใช้ */
function setup() {
  var ss = getMaster_();
  Logger.log('พร้อมใช้งาน ไฟล์บัญชีผู้ใช้: ' + ss.getUrl());
}

function route_(r) {
  var s;
  switch (r.action) {
    case 'signup': return withLock_(function () { return signup_(r); });
    case 'login': return login_(r);
    case 'session':
      s = auth_(r.token);
      return { user: { id: s.uid, name: s.name, phone: s.phone }, data: loadAll_(s.fileId) };
    case 'logout':
      if (typeof r.token === 'string') PropertiesService.getScriptProperties().deleteProperty('T_' + r.token);
      return {};
    case 'load':
      s = auth_(r.token);
      return { data: loadAll_(s.fileId) };
    case 'save':
      s = auth_(r.token);
      return withLock_(function () { save_(s.fileId, r); return {}; });
    case 'remove':
      s = auth_(r.token);
      return withLock_(function () { remove_(s.fileId, r); return {}; });
    case 'changePassword':
      s = auth_(r.token);
      return withLock_(function () { return changePassword_(s, r); });
  }
  throw fail_('invalid', 'คำสั่งไม่ถูกต้อง');
}

function fail_(code, msg) {
  var e = new Error(msg);
  e.code = code;
  e.userMessage = msg;
  return e;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- บัญชีผู้ใช้ ---------- */

function normName_(n) {
  return String(n == null ? '' : n).normalize('NFC').replace(/\s+/g, ' ').trim();
}

function hash_(pw, salt) {
  var h = salt + ':' + pw;
  for (var i = 0; i < HASH_ROUNDS; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + h + pw, Utilities.Charset.UTF_8));
  }
  return h;
}

function getMaster_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('MASTER_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (err) { /* ไฟล์ถูกลบ สร้างใหม่ด้านล่าง */ }
  }
  var ss = SpreadsheetApp.create(APP + ' - ผู้ใช้ (ห้ามลบไฟล์นี้)');
  var sh = ss.getSheets()[0];
  sh.setName('ผู้ใช้');
  sh.getRange(1, 1, sh.getMaxRows(), USER_HEAD.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, USER_HEAD.length).setValues([USER_HEAD]);
  styleHeader_(sh, USER_HEAD.length);
  props.setProperty('MASTER_ID', ss.getId());
  return ss;
}

function findUser_(ss, by, value) {
  var sh = ss.getSheetByName('ผู้ใช้');
  var last = sh.getLastRow();
  if (last < 2) return null;
  var rows = sh.getRange(2, 1, last - 1, USER_HEAD.length).getValues();
  var col = by === 'id' ? 0 : 1;
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][col]) === value) {
      var r = rows[i];
      return { row: i + 2, id: String(r[0]), nameKey: String(r[1]), name: String(r[2]), phone: String(r[3]), salt: String(r[4]), hash: String(r[5]), fileId: String(r[6]) };
    }
  }
  return null;
}

function signup_(r) {
  var name = normName_(r.name);
  var phone = String(r.phone == null ? '' : r.phone).replace(/[\s-]/g, '');
  var pw = String(r.password == null ? '' : r.password);
  if (name.length < 2 || name.length > 60) throw fail_('invalid', 'กรุณาใส่ชื่อ 2-60 ตัวอักษร');
  if (!/^0\d{8,9}$/.test(phone)) throw fail_('invalid', 'เบอร์โทรไม่ถูกต้อง ใส่ตัวเลข 9-10 หลัก เช่น 0812345678');
  if (pw.length < 6 || pw.length > 100) throw fail_('invalid', 'รหัสผ่านต้องยาว 6-100 ตัวอักษร');
  var key = name.toLowerCase();
  var master = getMaster_();
  if (findUser_(master, 'key', key)) throw fail_('name_taken', 'ชื่อนี้มีคนใช้แล้ว ลองใช้ชื่ออื่น หรือเข้าสู่ระบบ');
  var fileId = createUserFile_(name);
  var salt = Utilities.getUuid();
  var id = Utilities.getUuid().replace(/-/g, '');
  var sh = master.getSheetByName('ผู้ใช้');
  var row = Math.max(2, sh.getLastRow() + 1);
  sh.getRange(row, 1, 1, USER_HEAD.length).setNumberFormat('@');
  sh.getRange(row, 1, 1, USER_HEAD.length).setValues([[id, key, name, phone, salt, hash_(pw, salt), fileId, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')]]);
  var user = { id: id, name: name, phone: phone, fileId: fileId };
  return { user: { id: id, name: name, phone: phone }, token: createToken_(user), data: loadAll_(fileId) };
}

function login_(r) {
  var name = normName_(r.name);
  var pw = String(r.password == null ? '' : r.password);
  var key = name.toLowerCase();
  var props = PropertiesService.getScriptProperties();
  var failKey = 'F_' + key.slice(0, 80);
  var f = null;
  try { f = JSON.parse(props.getProperty(failKey) || 'null'); } catch (e) { f = null; }
  if (f && f.until && f.until > Date.now()) throw fail_('locked', 'ใส่ผิดหลายครั้ง กรุณารอ 5 นาทีแล้วลองใหม่');
  var user = name ? findUser_(getMaster_(), 'key', key) : null;
  var ok = false;
  if (user) ok = hash_(pw, user.salt) === user.hash;
  else hash_(pw, 'x');
  if (!ok) {
    var n = ((f && f.n) || 0) + 1;
    props.setProperty(failKey, JSON.stringify(n >= 5 ? { n: 0, until: Date.now() + 5 * 60000 } : { n: n, until: 0 }));
    throw fail_('bad_credentials', 'ชื่อหรือรหัสผ่านไม่ถูกต้อง');
  }
  props.deleteProperty(failKey);
  return { user: { id: user.id, name: user.name, phone: user.phone }, token: createToken_(user), data: loadAll_(user.fileId) };
}

function changePassword_(s, r) {
  var oldPw = String(r.oldPassword == null ? '' : r.oldPassword);
  var newPw = String(r.newPassword == null ? '' : r.newPassword);
  if (newPw.length < 6 || newPw.length > 100) throw fail_('invalid', 'รหัสผ่านใหม่ต้องยาว 6-100 ตัวอักษร');
  var master = getMaster_();
  var user = findUser_(master, 'id', s.uid);
  if (!user) throw fail_('unauthorized', 'ไม่พบบัญชี กรุณาเข้าสู่ระบบใหม่');
  if (hash_(oldPw, user.salt) !== user.hash) throw fail_('bad_credentials', 'รหัสผ่านปัจจุบันไม่ถูกต้อง');
  var salt = Utilities.getUuid();
  master.getSheetByName('ผู้ใช้').getRange(user.row, 5, 1, 2).setValues([[salt, hash_(newPw, salt)]]);
  return {};
}

/* ---------- เซสชัน ---------- */

function createToken_(user) {
  var props = PropertiesService.getScriptProperties();
  if (Math.random() < 0.1) purgeTokens_();
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props.setProperty('T_' + token, JSON.stringify({
    uid: user.id, name: user.name, phone: user.phone, fileId: user.fileId, exp: Date.now() + SESSION_DAYS * 86400000
  }));
  return token;
}

function purgeTokens_() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('T_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < Date.now()) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

function auth_(token) {
  if (typeof token !== 'string' || token.length < 32) throw fail_('unauthorized', 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบอีกครั้ง');
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('T_' + token);
  var s = null;
  try { s = raw ? JSON.parse(raw) : null; } catch (e) { s = null; }
  if (!s || s.exp < Date.now()) {
    if (raw) props.deleteProperty('T_' + token);
    throw fail_('unauthorized', 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบอีกครั้ง');
  }
  return s;
}

/* ---------- ไฟล์ข้อมูลของแต่ละบัญชี ---------- */

function styleHeader_(sh, n) {
  try {
    sh.getRange(1, 1, 1, n).setBackground('#5B2FA8').setFontColor('#F0CF7A').setFontWeight('bold').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
  } catch (e) { /* ตกแต่งไม่สำเร็จไม่เป็นไร */ }
}

function initSheet_(sh, schema) {
  var n = schema.length;
  schema.forEach(function (c, i) {
    if (c[1] === 's') sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  });
  sh.getRange(1, 1, 1, n).setValues([schema.map(function (c) { return c[2]; })]);
  styleHeader_(sh, n);
  try { for (var i = 1; i <= n; i++) sh.setColumnWidth(i, i === 1 ? 90 : 120); } catch (e) { /* ignore */ }
}

function createUserFile_(name) {
  var ss = SpreadsheetApp.create(APP + ' - ' + name);
  var first = ss.getSheets()[0];
  first.setName(SHEET_NAME.rooms);
  initSheet_(first, SCHEMA.rooms);
  initSheet_(ss.insertSheet(SHEET_NAME.bills), SCHEMA.bills);
  initSheet_(ss.insertSheet(SHEET_NAME.expenses), SCHEMA.expenses);
  var p = ss.insertSheet(SHEET_NAME.profile);
  p.getRange(1, 1, p.getMaxRows(), 2).setNumberFormat('@');
  p.getRange(1, 1, 1, 2).setValues([['รายการ', 'ค่า']]);
  styleHeader_(p, 2);
  try { p.setColumnWidth(1, 200); p.setColumnWidth(2, 320); } catch (e) { /* ignore */ }
  return ss.getId();
}

function openUserFile_(fileId) {
  try { return SpreadsheetApp.openById(fileId); }
  catch (e) { throw fail_('file_missing', 'ไม่พบไฟล์ Google Sheets ของบัญชีนี้ (อาจถูกลบหรือย้ายไปถังขยะ)'); }
}

function toText_(v, key) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, key === 'month' ? 'yyyy-MM' : 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}

function readTable_(ss, t) {
  var sh = ss.getSheetByName(SHEET_NAME[t]);
  var schema = SCHEMA[t];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, schema.length).getValues();
  var out = [];
  vals.forEach(function (row) {
    if (row[0] === '' || row[0] == null) return;
    var o = {};
    schema.forEach(function (c, i) {
      var v = row[i];
      if (c[1] === 'c') return;
      if (c[1] === 'n') { var n = Number(v); o[c[0]] = (v === '' || v == null || isNaN(n)) ? '' : n; }
      else if (c[1] === 'b') o[c[0]] = (v === true || String(v).toLowerCase() === 'true');
      else o[c[0]] = toText_(v, c[0]);
    });
    out.push(o);
  });
  return out;
}

function readProfile_(ss) {
  var sh = ss.getSheetByName(SHEET_NAME.profile);
  var last = sh.getLastRow();
  var o = {};
  if (last < 2) return o;
  var vals = sh.getRange(2, 1, Math.min(last - 1, PROFILE.length), 2).getValues();
  PROFILE.forEach(function (p, i) {
    var v = vals[i] ? vals[i][1] : '';
    if (v === '' || v == null) return;
    if (p[2] === 'n') { var n = Number(v); if (!isNaN(n)) o[p[0]] = n; }
    else o[p[0]] = String(v);
  });
  return o;
}

function loadAll_(fileId) {
  var ss = openUserFile_(fileId);
  return { rooms: readTable_(ss, 'rooms'), bills: readTable_(ss, 'bills'), expenses: readTable_(ss, 'expenses'), profile: readProfile_(ss) };
}

function num_(v) { var n = Number(v); return (v === '' || v == null || isNaN(n)) ? 0 : n; }
function has_(v) { return v !== '' && v != null && !isNaN(Number(v)); }

function computeBill_(d) {
  var hasE = has_(d.eCurr), hasW = has_(d.wCurr);
  var eU = hasE ? Math.max(0, num_(d.eCurr) - num_(d.ePrev)) : '';
  var wU = hasW ? Math.max(0, num_(d.wCurr) - num_(d.wPrev)) : '';
  var elec = hasE ? Math.round(eU * num_(d.eRate) * 100) / 100 : 0;
  var water = hasW ? Math.round(wU * num_(d.wRate) * 100) / 100 : 0;
  var total = Math.round((num_(d.rent) + elec + water + num_(d.other)) * 100) / 100;
  return { eUnits: eU, wUnits: wU, elec: elec, water: water, total: total };
}

function rowFromData_(t, id, d) {
  var comp = t === 'bills' ? computeBill_(d) : null;
  return SCHEMA[t].map(function (c) {
    var k = c[0], ty = c[1], v;
    if (k === 'id') return id;
    if (ty === 'c') return comp[k];
    v = d[k];
    if (ty === 'n') { var n = Number(v); return (v === '' || v == null || isNaN(n)) ? '' : n; }
    if (ty === 'b') return !!v;
    return v == null ? '' : String(v).slice(0, 500);
  });
}

function checkIdAndTable_(r) {
  if (r.table !== 'profile' && !SCHEMA[r.table]) throw fail_('invalid', 'ตารางไม่ถูกต้อง');
  if (typeof r.id !== 'string' || !/^[A-Za-z0-9_-]{1,80}$/.test(r.id)) throw fail_('invalid', 'รหัสรายการไม่ถูกต้อง');
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function ensureRows_(sh, schema, row) {
  var max = sh.getMaxRows();
  if (row <= max) return;
  sh.insertRowsAfter(max, 200);
  schema.forEach(function (c, i) {
    if (c[1] === 's') sh.getRange(max + 1, i + 1, 200, 1).setNumberFormat('@');
  });
}

function save_(fileId, r) {
  checkIdAndTable_(r);
  var d = r.data;
  if (!d || typeof d !== 'object' || JSON.stringify(d).length > 20000) throw fail_('invalid', 'ข้อมูลไม่ถูกต้อง');
  var ss = openUserFile_(fileId);
  if (r.table === 'profile') {
    var sh0 = ss.getSheetByName(SHEET_NAME.profile);
    var rows = PROFILE.map(function (p) {
      var v = d[p[0]];
      if (p[2] === 'n') { var n = Number(v); return [p[1], (v === '' || v == null || isNaN(n)) ? '' : n]; }
      return [p[1], v == null ? '' : String(v).slice(0, 1000)];
    });
    sh0.getRange(2, 1, rows.length, 2).setValues(rows);
    return;
  }
  var sh = ss.getSheetByName(SHEET_NAME[r.table]);
  var schema = SCHEMA[r.table];
  var row = findRow_(sh, r.id);
  if (!row) { row = Math.max(2, sh.getLastRow() + 1); ensureRows_(sh, schema, row); }
  sh.getRange(row, 1, 1, schema.length).setValues([rowFromData_(r.table, r.id, d)]);
}

function remove_(fileId, r) {
  checkIdAndTable_(r);
  if (r.table === 'profile') throw fail_('invalid', 'ลบข้อมูลตั้งค่าไม่ได้');
  var ss = openUserFile_(fileId);
  var sh = ss.getSheetByName(SHEET_NAME[r.table]);
  var row = findRow_(sh, r.id);
  if (row) sh.deleteRow(row);
}
