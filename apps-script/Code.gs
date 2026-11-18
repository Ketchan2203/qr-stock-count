/**
 * QR Stock Count — Google Apps Script backend
 *
 * วางโค้ดนี้ใน Extensions > Apps Script ของ Google Sheet ที่หัวหน้าเป็นเจ้าของ
 * ดูขั้นตอนติดตั้งใน docs/SETUP.md
 *
 * Sheets:
 *   Config  : ค่าตั้งค่า (key / value)
 *   Master  : วางข้อมูลจาก Factorium Excel (แถวแรกเป็นหัวคอลัมน์)
 *   ScanLog : ทุกการสแกนจากมือถือ (เพิ่มแถวอย่างเดียว)
 *   Summary : รายงานเทียบยอด สร้างจากเมนู
 *   Sessions: ประวัติรอบนับ
 */

var SHEET_CONFIG = 'Config';
var SHEET_MASTER = 'Master';
var SHEET_LOG = 'ScanLog';
var SHEET_SUMMARY = 'Summary';
var SHEET_SESSIONS = 'Sessions';
var TZ = 'Asia/Bangkok';

var LOG_HEADERS = ['Scan ID', 'รอบนับ', 'เวลารับข้อมูล', 'เวลาสแกน (เครื่อง)', 'คนนับ', 'Device ID', 'Part No', 'จำนวน', 'หมายเหตุ'];
var SESSION_HEADERS = ['รอบนับ', 'เปิดเมื่อ', 'ปิดเมื่อ', 'สถานะ'];

var CONFIG_ROWS = [
  ['API_KEY', '', 'รหัสลับที่แอปต้องส่งมา (สร้างอัตโนมัติ) ห้ามแชร์ให้คนนอก'],
  ['ACTIVE_SESSION', '', 'รอบนับที่เปิดอยู่ (ตั้งจากเมนู ห้ามแก้เอง)'],
  ['MASTER_COL_PART', '', 'ชื่อหัวคอลัมน์ Part No ในแท็บ Master'],
  ['MASTER_COL_DESC', '', 'ชื่อหัวคอลัมน์ ชื่อ/คำอธิบาย (ไม่บังคับ)'],
  ['MASTER_COL_QTY', '', 'ชื่อหัวคอลัมน์ ยอดในระบบ'],
  ['MASTER_COL_LOC', '', 'ชื่อหัวคอลัมน์ Location (ไม่บังคับ)'],
  ['APP_URL', 'https://qrstockcount.netlify.app/', 'ลิงก์แอปมือถือ'],
  ['WEB_APP_URL', '', 'ลิงก์ Web app (/exec) ที่ได้ตอน Deploy — วางเองหลัง Deploy']
];

// ---------------------------------------------------------------- menu

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📦 นับสต๊อก')
    .addItem('1) ตั้งค่าครั้งแรก', 'setup')
    .addItem('2) อัปเดตตัวเลือกคอลัมน์ Master', 'refreshMasterColumnChoices')
    .addSeparator()
    .addItem('เปิดรอบนับใหม่', 'menuOpenSession')
    .addItem('ปิดรอบนับ', 'menuCloseSession')
    .addSeparator()
    .addItem('สร้างรายงานสรุป (Summary)', 'menuBuildSummary')
    .addItem('ลิงก์สำหรับคนนับ', 'menuShowCounterLink')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  var cfg = ensureSheet_(SHEET_CONFIG);
  if (cfg.getLastRow() === 0) {
    cfg.getRange(1, 1, 1, 3).setValues([['Key', 'Value', 'คำอธิบาย']]).setFontWeight('bold');
  }
  var existing = readConfig_();
  CONFIG_ROWS.forEach(function (row) {
    if (!(row[0] in existing)) cfg.appendRow(row);
  });
  if (!readConfig_().API_KEY) {
    setConfig_('API_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  }
  cfg.setColumnWidth(1, 170); cfg.setColumnWidth(2, 320); cfg.setColumnWidth(3, 380);

  ensureSheet_(SHEET_MASTER);

  var log = ensureSheet_(SHEET_LOG);
  if (log.getLastRow() === 0) {
    log.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight('bold');
    log.setFrozenRows(1);
    log.getRange('A:A').setNumberFormat('@');
    log.getRange('G:G').setNumberFormat('@');
  }

  var ses = ensureSheet_(SHEET_SESSIONS);
  if (ses.getLastRow() === 0) {
    ses.getRange(1, 1, 1, SESSION_HEADERS.length).setValues([SESSION_HEADERS]).setFontWeight('bold');
    ses.setFrozenRows(1);
  }

  refreshMasterColumnChoices();
  SpreadsheetApp.getUi().alert(
    'ตั้งค่าเสร็จแล้ว\n\n' +
    '• วางข้อมูล Factorium ลงแท็บ "Master" (แถวแรกเป็นหัวคอลัมน์)\n' +
    '• แล้วกดเมนู "2) อัปเดตตัวเลือกคอลัมน์ Master" และเลือกคอลัมน์ในแท็บ Config\n' +
    '• จากนั้น Deploy เป็น Web app (ดู docs/SETUP.md)'
  );
}

/** Put dropdowns of Master headers on the MASTER_COL_* rows and guess sensible defaults. */
function refreshMasterColumnChoices() {
  var headers = masterHeaders_();
  var cfg = ensureSheet_(SHEET_CONFIG);
  var data = cfg.getDataRange().getValues();
  var conf = readConfig_();
  var guesses = {
    MASTER_COL_PART: [/^part\s*no/i, /part/i, /item\s*(code|no)/i, /^code$/i, /รหัส/],
    MASTER_COL_DESC: [/desc/i, /name/i, /ชื่อ/, /รายละเอียด/],
    MASTER_COL_QTY: [/on\s*hand/i, /balance/i, /stock/i, /qty|quantity/i, /คงเหลือ|จำนวน|ยอด/],
    MASTER_COL_LOC: [/loc/i, /bin/i, /shelf/i, /ตำแหน่ง|ที่เก็บ/]
  };
  for (var r = 1; r < data.length; r++) {
    var key = String(data[r][0]);
    if (!guesses[key]) continue;
    var cell = cfg.getRange(r + 1, 2);
    if (headers.length) {
      cell.setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInList([''].concat(headers), true).setAllowInvalid(true).build());
    }
    if (!conf[key] && headers.length) {
      var g = guessHeader_(headers, guesses[key]);
      if (g) cell.setValue(g);
    }
  }
}

function menuOpenSession() {
  var ui = SpreadsheetApp.getUi();
  var conf = readConfig_();
  if (conf.ACTIVE_SESSION) {
    var c = ui.alert('ยังมีรอบนับ "' + conf.ACTIVE_SESSION + '" เปิดอยู่', 'ปิดรอบเดิมแล้วเปิดรอบใหม่?', ui.ButtonSet.OK_CANCEL);
    if (c !== ui.Button.OK) return;
    closeSession_();
  }
  var def = 'นับสต๊อก ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var res = ui.prompt('เปิดรอบนับใหม่', 'ตั้งชื่อรอบนับ (เช่น ' + def + ')', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var name = String(res.getResponseText() || '').trim() || def;
  openSession_(name);
  ui.alert('เปิดรอบนับ "' + name + '" แล้ว\nมือถือจะเห็นรอบนี้เมื่อเชื่อมต่อครั้งถัดไป');
}

function menuCloseSession() {
  var ui = SpreadsheetApp.getUi();
  var conf = readConfig_();
  if (!conf.ACTIVE_SESSION) { ui.alert('ไม่มีรอบนับที่เปิดอยู่'); return; }
  var c = ui.alert('ปิดรอบนับ "' + conf.ACTIVE_SESSION + '"?',
    'ข้อมูลที่ค้างในมือถือ (ยังไม่ได้ส่ง) จะยังส่งเข้ามาได้ และถูกบันทึกเป็น "ส่งหลังปิดรอบ"',
    ui.ButtonSet.OK_CANCEL);
  if (c !== ui.Button.OK) return;
  var name = closeSession_();
  buildSummary_(name);
  ui.alert('ปิดรอบนับแล้ว และสร้างรายงานในแท็บ Summary');
}

function menuBuildSummary() {
  var ui = SpreadsheetApp.getUi();
  var sessions = listSessions_();
  var conf = readConfig_();
  var def = conf.ACTIVE_SESSION || (sessions.length ? sessions[sessions.length - 1] : '');
  if (!def) { ui.alert('ยังไม่มีรอบนับ'); return; }
  var res = ui.prompt('สร้างรายงานสรุป', 'รอบนับ (ว่าง = "' + def + '")\nรอบที่มี: ' + sessions.join(', '), ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var name = String(res.getResponseText() || '').trim() || def;
  var n = buildSummary_(name);
  ui.alert('สร้างรายงาน "' + name + '" แล้ว (' + n + ' แถว)');
}

function menuShowCounterLink() {
  var conf = readConfig_();
  var ui = SpreadsheetApp.getUi();
  var webUrl = conf.WEB_APP_URL || (function () { try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; } })();
  if (!webUrl) {
    ui.alert('ยังไม่มีลิงก์ Web app\nให้ Deploy เป็น Web app ก่อน แล้ววางลิงก์ /exec ลงในแถว WEB_APP_URL ของแท็บ Config');
    return;
  }
  var link = String(conf.APP_URL || '').replace(/[?#].*$/, '') +
    '?api=' + encodeURIComponent(webUrl) + '&key=' + encodeURIComponent(conf.API_KEY);
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:14px">' +
    '<p>ส่งลิงก์นี้ให้คนนับเปิดบนมือถือ (เปิดครั้งเดียว แอปจะจำไว้)</p>' +
    '<textarea style="width:100%;height:110px" onclick="this.select()">' + escHtml_(link) + '</textarea>' +
    '<p><a href="' + escHtml_(link) + '" target="_blank">เปิดลิงก์</a></p>' +
    '<p style="color:#b00">อย่าส่งลิงก์นี้ให้คนนอก เพราะมีรหัสสำหรับส่งข้อมูลเข้าชีต</p></div>'
  ).setWidth(520).setHeight(280);
  ui.showModalDialog(html, 'ลิงก์สำหรับคนนับ');
}

// ---------------------------------------------------------------- web app

/** GET ?action=parts&key=...  -> { ok, session, parts: [[partNo, desc], ...], updated } (never system qty) */
function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    checkKey_(p.key);
    var action = p.action || 'parts';
    if (action === 'ping') return json_({ ok: true, session: readConfig_().ACTIVE_SESSION || '' });
    if (action === 'parts') return json_(partsPayload_());
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/**
 * POST body (text/plain JSON):
 * { key, counter, deviceId, scans: [{ id, part, qty, t, session }] }
 * -> { ok, accepted: [id...], session }
 * Scans already in ScanLog (same id) are acknowledged but not written again.
 */
function doPost(e) {
  var body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkKey_(body.key);
    return json_(receiveScans_(body));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function receiveScans_(body) {
  var scans = Array.isArray(body.scans) ? body.scans : [];
  var counter = String(body.counter || '').slice(0, 80);
  var deviceId = String(body.deviceId || '').slice(0, 60);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var conf = readConfig_();
    var active = conf.ACTIVE_SESSION || '';
    var log = ensureSheet_(SHEET_LOG);
    var seen = {};
    var last = log.getLastRow();
    if (last > 1) {
      log.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { seen[String(r[0])] = true; });
    }
    var closed = {};
    listSessionRows_().forEach(function (s) { if (s.status === 'ปิดแล้ว') closed[s.name] = true; });

    var now = new Date();
    var rows = [];
    var accepted = [];
    scans.forEach(function (s) {
      var id = String(s && s.id || '').slice(0, 60);
      var part = String(s && s.part || '').trim().slice(0, 200);
      var qty = Number(s && s.qty);
      if (!id || !part || !isFinite(qty) || qty === 0 || Math.floor(qty) !== qty) {
        if (id) accepted.push(id); // drop invalid rows so they don't block the queue forever
        return;
      }
      if (seen[id]) { accepted.push(id); return; }
      var session = String(s.session || '').slice(0, 120) || active;
      if (!session) return; // no open session yet: keep it queued on the phone
      var notes = [];
      if (closed[session]) notes.push('ส่งหลังปิดรอบ');
      if (qty < 0) notes.push('ปรับลด');
      var t = s.t ? new Date(s.t) : '';
      rows.push([id, session, now, (t && !isNaN(t.getTime())) ? t : '', counter, deviceId, part, qty, notes.join(', ')]);
      seen[id] = true;
      accepted.push(id);
    });
    if (rows.length) {
      log.getRange(log.getLastRow() + 1, 1, rows.length, LOG_HEADERS.length).setValues(rows);
    }
    return { ok: true, accepted: accepted, written: rows.length, session: active };
  } finally {
    lock.releaseLock();
  }
}

function partsPayload_() {
  var conf = readConfig_();
  var m = readMaster_(conf);
  var parts = [];
  Object.keys(m.byKey).forEach(function (k) {
    var r = m.byKey[k];
    parts.push([r.part, r.desc]);
  });
  return {
    ok: true,
    session: conf.ACTIVE_SESSION || '',
    parts: parts,
    updated: new Date().toISOString()
  };
}

// ---------------------------------------------------------------- sessions

function openSession_(name) {
  setConfig_('ACTIVE_SESSION', name);
  var ses = ensureSheet_(SHEET_SESSIONS);
  ses.appendRow([name, new Date(), '', 'เปิดอยู่']);
}

function closeSession_() {
  var conf = readConfig_();
  var name = conf.ACTIVE_SESSION;
  if (!name) return '';
  setConfig_('ACTIVE_SESSION', '');
  var ses = ensureSheet_(SHEET_SESSIONS);
  var data = ses.getDataRange().getValues();
  for (var r = data.length - 1; r >= 1; r--) {
    if (String(data[r][0]) === name && data[r][3] !== 'ปิดแล้ว') {
      ses.getRange(r + 1, 3, 1, 2).setValues([[new Date(), 'ปิดแล้ว']]);
      break;
    }
  }
  return name;
}

function listSessionRows_() {
  var ses = ensureSheet_(SHEET_SESSIONS);
  var data = ses.getDataRange().getValues();
  var out = [];
  for (var r = 1; r < data.length; r++) {
    if (data[r][0] !== '') out.push({ name: String(data[r][0]), status: String(data[r][3]) });
  }
  return out;
}

function listSessions_() {
  var seen = {}, out = [];
  listSessionRows_().forEach(function (s) { if (!seen[s.name]) { seen[s.name] = 1; out.push(s.name); } });
  return out;
}

// ---------------------------------------------------------------- summary

/** Builds the Summary sheet for one session. Returns number of data rows. */
function buildSummary_(session) {
  var conf = readConfig_();
  var m = readMaster_(conf);
  var log = ensureSheet_(SHEET_LOG);
  var last = log.getLastRow();
  var counted = {}; // key -> { part, qty, counters: {name: qty} }
  if (last > 1) {
    log.getRange(2, 1, last - 1, LOG_HEADERS.length).getValues().forEach(function (r) {
      if (String(r[1]) !== session) return;
      var part = String(r[6]).trim();
      var k = normKey_(part);
      if (!k) return;
      var qty = Number(r[7]) || 0;
      var c = counted[k] || (counted[k] = { part: part, qty: 0, counters: {} });
      c.qty += qty;
      var who = String(r[4] || '?');
      c.counters[who] = (c.counters[who] || 0) + qty;
    });
  }

  var rows = [];
  var stats = { match: 0, short: 0, over: 0, notCounted: 0, notInMaster: 0 };
  Object.keys(m.byKey).forEach(function (k) {
    var r = m.byKey[k];
    var c = counted[k];
    var sys = r.qty;
    var cnt = c ? c.qty : '';
    var diff = c ? c.qty - sys : '';
    var status;
    if (!c && sys === 0) { status = '✅ ตรง'; stats.match++; } // nothing in the system and nothing found
    else if (!c) { status = '⚠️ ยังไม่นับ'; stats.notCounted++; }
    else if (diff === 0) { status = '✅ ตรง'; stats.match++; }
    else if (diff < 0) { status = '🔻 ขาด'; stats.short++; }
    else { status = '🔺 เกิน'; stats.over++; }
    rows.push([r.part, r.desc, r.loc, sys, cnt, diff, status, c ? countersText_(c.counters) : '']);
  });
  Object.keys(counted).forEach(function (k) {
    if (m.byKey[k]) return;
    var c = counted[k];
    stats.notInMaster++;
    rows.push([c.part, '', '', '', c.qty, '', '❓ ไม่มีใน Master', countersText_(c.counters)]);
  });
  var order = { '🔻 ขาด': 0, '🔺 เกิน': 1, '❓ ไม่มีใน Master': 2, '⚠️ ยังไม่นับ': 3, '✅ ตรง': 4 };
  rows.sort(function (a, b) {
    return (order[a[6]] - order[b[6]]) || String(a[0]).localeCompare(String(b[0]));
  });

  var sh = ensureSheet_(SHEET_SUMMARY);
  sh.clear();
  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, 3, 2).setValues([
    ['รอบนับ', session],
    ['สร้างเมื่อ', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')],
    ['สรุป', 'ตรง ' + stats.match + ' | ขาด ' + stats.short + ' | เกิน ' + stats.over +
      ' | ยังไม่นับ ' + stats.notCounted + ' | ไม่มีใน Master ' + stats.notInMaster]
  ]);
  sh.getRange(1, 1, 3, 1).setFontWeight('bold');
  var headers = ['Part No', 'ชื่อ/คำอธิบาย', 'Location', 'ยอดระบบ', 'นับได้', 'ต่าง', 'สถานะ', 'คนนับ (จำนวน)'];
  var hr = 5;
  sh.getRange(hr, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#EEF0FF');
  if (rows.length) {
    sh.getRange(hr + 1, 1, rows.length, headers.length).setValues(rows);
    var colors = rows.map(function (r) {
      var c = { '✅ ตรง': '#DCFCE7', '🔻 ขาด': '#FEE2E2', '🔺 เกิน': '#FEF3C7', '⚠️ ยังไม่นับ': '#F3F4F6', '❓ ไม่มีใน Master': '#E0E7FF' }[r[6]] || null;
      return [c];
    });
    sh.getRange(hr + 1, 7, rows.length, 1).setBackgrounds(colors);
    sh.getRange(hr, 1, rows.length + 1, headers.length).createFilter();
  }
  sh.setFrozenRows(hr);
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 260); sh.setColumnWidth(7, 140); sh.setColumnWidth(8, 220);
  return rows.length;
}

function countersText_(counters) {
  return Object.keys(counters).map(function (n) { return n + ' (' + counters[n] + ')'; }).join(', ');
}

// ---------------------------------------------------------------- master

function masterHeaders_() {
  var sh = ensureSheet_(SHEET_MASTER);
  if (sh.getLastRow() < 1 || sh.getLastColumn() < 1) return [];
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h).trim(); })
    .filter(function (h) { return h !== ''; });
}

/** -> { byKey: { normKey: {part, desc, loc, qty} } }  (same Part No in several rows is summed) */
function readMaster_(conf) {
  var sh = ensureSheet_(SHEET_MASTER);
  var out = { byKey: {} };
  if (sh.getLastRow() < 2) return out;
  var data = sh.getDataRange().getValues();
  var head = data[0].map(function (h) { return String(h).trim(); });
  var iPart = head.indexOf(String(conf.MASTER_COL_PART || '').trim());
  if (iPart < 0) throw new Error('ยังไม่ได้ตั้งค่า MASTER_COL_PART ในแท็บ Config ให้ตรงกับหัวคอลัมน์ Master');
  var iDesc = conf.MASTER_COL_DESC ? head.indexOf(String(conf.MASTER_COL_DESC).trim()) : -1;
  var iQty = conf.MASTER_COL_QTY ? head.indexOf(String(conf.MASTER_COL_QTY).trim()) : -1;
  var iLoc = conf.MASTER_COL_LOC ? head.indexOf(String(conf.MASTER_COL_LOC).trim()) : -1;
  for (var r = 1; r < data.length; r++) {
    var part = String(data[r][iPart]).trim();
    var k = normKey_(part);
    if (!k) continue;
    var qty = iQty >= 0 ? Number(String(data[r][iQty]).replace(/,/g, '')) || 0 : 0;
    var loc = iLoc >= 0 ? String(data[r][iLoc]).trim() : '';
    var ex = out.byKey[k];
    if (ex) {
      ex.qty += qty;
      if (loc && ex.loc.split(', ').indexOf(loc) < 0) ex.loc = ex.loc ? ex.loc + ', ' + loc : loc;
    } else {
      out.byKey[k] = { part: part, desc: iDesc >= 0 ? String(data[r][iDesc]).trim() : '', loc: loc, qty: qty };
    }
  }
  return out;
}

/** Part numbers compare case-insensitively and ignore surrounding / repeated spaces. */
function normKey_(s) {
  return String(s || '').trim().replace(/\s+/g, ' ').toUpperCase();
}

function guessHeader_(headers, patterns) {
  for (var i = 0; i < patterns.length; i++) {
    for (var j = 0; j < headers.length; j++) {
      if (patterns[i].test(headers[j])) return headers[j];
    }
  }
  return '';
}

// ---------------------------------------------------------------- helpers

function ensureSheet_(name) {
  var ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function readConfig_() {
  var sh = ensureSheet_(SHEET_CONFIG);
  var out = {};
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0] !== '') out[String(r[0])] = String(r[1]).trim();
  });
  return out;
}

function setConfig_(key, value) {
  var sh = ensureSheet_(SHEET_CONFIG);
  var data = sh.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === key) { sh.getRange(r + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value, '']);
}

function checkKey_(key) {
  var expected = readConfig_().API_KEY;
  if (!expected || String(key || '') !== expected) throw new Error('รหัส (key) ไม่ถูกต้อง');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function escHtml_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
