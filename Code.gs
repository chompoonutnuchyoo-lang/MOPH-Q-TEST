/* =========================================================================
   1. CONFIG & CACHE
   ========================================================================= */
var SHEET_ID = '1FWBmVlePMRJNF4uwx7r41yhGRToy9CQpU-UIzaIW9z8';
// Prod: '1ugXdDznmXF-2S_XOmK4xGztAKIKblQn649tAcheg8EQ'
// Test: '1JHQczw82rTxaAUsedmNpgLWczPF_tVHeMclEvGLDsM0'
// GG AI: '1FWBmVlePMRJNF4uwx7r41yhGRToy9CQpU-UIzaIW9z8'

var START_NAMES = [["d1","เป้"],["d2","นัท"],["d3","กิฟ"],["d4","เท่"],["d5","อาร์ม"],["d6","หยิน"],["d7","กระติก"],["d8","นุ๊ก"],["d9","ชิด"],["d10","ฟ้า"],["d11","เอก"],["d12","เบิร์ด"],["d13","เอ"],["d14","น็อต"],["d15","แพร"],["d16","ต่อ"],["d17","ยง"],["d18","เจ้ย"],["d19","เอ็ม"],["d20","สา"],["d21","โอ๊บ"],["d22","ธีร์"],["d23","เรศ"],["d24","มาร์ท"],["d25","มิว"],["d26","แน็ค"]];
var TZ = 'Asia/Bangkok', STATE_TTL = 5, CHUNK = 30000, SEARCH_MAX = 300, REPORT_MAX_DAYS = 366;
var LOG_HEAD = ['วันที่','เวลา','ชื่อ','เหตุการณ์','ผู้กด','id','เลขเคส','หมายเหตุ','เวลาที่ดำเนินการ','ผลตรวจ/การดำเนินการ','เหตุผล','ผู้จอง/ผู้ตรวจ','ผู้รับโอน'];
var ST_HEAD = ['id','ชื่อ','สถานะ','เวลาที่กดว่าง','(ไม่ใช้)','งานที่ได้รับ (รวม)','เคสปัจจุบัน','เวลามอบหมาย','เวลารับงาน','สถานะ','เคสคืนรอรับ (JSON)','ข้อมูลเคสคืนปัจจุบัน (JSON)','เคส Hold ติดต่อไม่ได้ (JSON)'];
var ST_COLS = 13, EV3 = ['ส่งต่อเคส', 'เสร็จสิ้น', 'นำเข้าตรวจ'], EV_HOLD = 'Pending', EV_RESUME = 'กลับไปรับงานใหม่', EV_RET = 'เคสถูกคืน';
var STATUSES = ['Ready', 'ตรวจ', 'ส่งต่อ', 'ลางาน', 'เปิดงาน', 'ปิดงาน'], PAUSES = ['ลางาน', 'เปิดงาน', 'ปิดงาน'];

var _ss, _tabs = {}, CACHE = CacheService.getScriptCache();

function cget_(key) {
  var v = CACHE.get(key);
  if (v === null || v === undefined) return null;
  if (v.charAt(0) !== '#') return v;
  var n = Number(v.slice(1)) || 0, keys = [], i;
  for (i = 0; i < n; i++) keys.push(key + '#' + i);
  var all = CACHE.getAll(keys), out = [];
  for (i = 0; i < n; i++) { if (all[keys[i]] === undefined) return null; out.push(all[keys[i]]); }
  return out.join('');
}
function cput_(key, str, ttl) {
  try {
    if (str.length <= CHUNK) { CACHE.put(key, str, ttl); return; }
    var n = Math.ceil(str.length / CHUNK), o = {}, i;
    for (i = 0; i < n; i++) o[key + '#' + i] = str.slice(i * CHUNK, (i + 1) * CHUNK);
    CACHE.putAll(o, ttl); CACHE.put(key, '#' + n, ttl);
  } catch (err) {}
}
function bust_(date) { var d = date || today_(); CACHE.removeAll(['st', 'c:' + d, 'd:' + d]); }

/* =========================================================================
   2. WEB ENTRY & HELPERS
   ========================================================================= */
function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
function appUrl_() { try { return ScriptApp.getService().getUrl() || ''; } catch (err) { return ''; } }
function doGet(e) {
  if (!CACHE.get('init4')) { init_(); CACHE.put('init4', '1', 21600); }
  var page = String((e && e.parameter && e.parameter.page) || '');
  var file = page === 'control' ? 'Control' : page === 'report' ? 'Report' : 'Index';
  var tpl = HtmlService.createTemplateFromFile(file);
  tpl.appUrl = appUrl_();
  return tpl.evaluate()
    .setTitle(file === 'Control' ? 'ผู้ควบคุมคิว' : file === 'Report' ? 'รายงาน KPI รายบุคคล' : 'ระบบคิวทีม')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ss_() { return _ss || (_ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet()); }
function tab_(name) {
  if (!_tabs[name]) _tabs[name] = ss_().getSheetByName(name);
  if (!_tabs[name]) { init_(); _tabs[name] = ss_().getSheetByName(name); }
  return _tabs[name];
}
function lock_(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function d_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }
function t_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'HH:mm:ss') : String(v); }
function stamp_(d) { return Utilities.formatDate(d || new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function ackStr_(v) { return v instanceof Date ? stamp_(v) : String(v || ''); }
function cleanName_(v) { return String(v || '').trim().replace(/^[=+\-@]+/, '').slice(0, 30); }
function evName_(e) { return String(e) === 'ติดต่อไม่ได้' ? EV_HOLD : String(e); }
function showCase_(r) { var c = String(r[6] || ''); return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(c) ? '' : c; }
function rowMs_(r) { try { return Utilities.parseDate(d_(r[0]) + ' ' + t_(r[1]), TZ, 'yyyy-MM-dd HH:mm:ss').getTime(); } catch (err) { return 0; } }
function parseJson_(v, def) { try { var x = JSON.parse(String(v || '')); return x === null || x === undefined ? def : x; } catch (err) { return def; } }
function pendList_(v) { var a = parseJson_(v, []); return a instanceof Array ? a : []; }
function holdList_(v) { return pendList_(v).map(function (h) { return { c: String(h.c || ''), at: Number(h.at) || 0 }; }).filter(function (h) { return h.c; }); }
function stVals_(sh) { var l = sh.getLastRow(); return l < 2 ? [] : sh.getRange(2, 1, l - 1, ST_COLS).getValues(); }
function findRowById_(vals, id) { for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(id)) return i; return -1; }

function pinOk_(pin) {
  var p = String(pin || '').trim();
  if (!p) return false;
  var real = CACHE.get('pin');
  if (real === null) { real = String(tab_('Settings').getRange('B2').getValue()).trim(); CACHE.put('pin', real, 300); }
  return p === real;
}
function checkPin(pin) { return pinOk_(pin); }

function init_() {
  var ss = ss_(), sh = ss.getSheetByName('Status');
  if (!sh) {
    sh = ss.insertSheet('Status'); sh.appendRow(ST_HEAD);
    START_NAMES.forEach(function (n) { sh.appendRow([n[0], n[1], 'busy', 0, '', 0, '', '', '', '', '', '', '']); });
    sh.setFrozenRows(1);
  }
  if (sh.getMaxColumns() < ST_COLS) sh.insertColumnsAfter(sh.getMaxColumns(), ST_COLS - sh.getMaxColumns());
  sh.getRange(1, 1, 1, ST_COLS).setValues([ST_HEAD]).setFontWeight('bold');
  sh.getRange(1, 11, sh.getMaxRows(), 3).setNumberFormat('@');
  var st = ss.getSheetByName('Settings');
  if (!st) {
    st = ss.insertSheet('Settings');
    st.getRange('A1').setValue('การตั้งค่า').setFontWeight('bold');
    st.setColumnWidth(1, 300); st.setColumnWidth(2, 220);
  }
  var v = String(st.getRange('B2').getValue()).trim();
  if (!v) {
    st.getRange('A2').setValue('รหัสผู้ควบคุม (แก้เป็นอะไรก็ได้)');
    st.getRange('B2').setNumberFormat('@').setValue(String(Math.floor(100000 + Math.random() * 900000)));
  }
  var lg = ss.getSheetByName('Log');
  if (!lg) { lg = ss.insertSheet('Log'); lg.getRange('A:B').setNumberFormat('@'); lg.setFrozenRows(1); }
  if (lg.getMaxColumns() < LOG_HEAD.length) lg.insertColumnsAfter(lg.getMaxColumns(), LOG_HEAD.length - lg.getMaxColumns());
  lg.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight('bold');
  return true;
}

function caseOwner_(vals, caze, exceptId, mode) {
  var k = String(caze || '').trim().toLowerCase();
  if (!k) return '';
  function same(c) { return String(c || '').trim().toLowerCase() === k; }
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (String(r[0]) === String(exceptId)) continue;
    if (r[2] !== 'free' && same(r[6])) return String(r[1]).trim();
    if (mode !== 'busy' && holdList_(r[12]).some(function (h) { return same(h.c); })) return String(r[1]).trim();
    if (mode !== 'busy' && mode !== 'live' && pendList_(r[10]).some(function (p) { return same(p.c); })) return String(r[1]).trim();
  }
  return '';
}
function firstAssignee_(caze, exceptId) {
  var k = String(caze || '').trim().toLowerCase(), sh = tab_('Log'), last = sh.getLastRow();
  if (!k || last < 2) return '';
  var v = sh.getRange(2, 3, last - 1, 5).getValues();
  for (var i = 0; i < v.length; i++) {
    var ev = v[i][1];
    if ((ev === 'ถูกมอบหมายงาน' || ev === EV_RET || ev === EV_RESUME) &&
        String(v[i][4] || '').trim().toLowerCase() === k && String(v[i][3]) !== String(exceptId)) return String(v[i][0]).trim();
  }
  return '';
}

function logRange_(ds) {
  var sh = tab_('Log'), last = sh.getLastRow();
  if (last < 2) return { row: 2, rows: [] };
  var s = ds === today_() ? Math.max(2, last - 2999) : 2, n = last - s + 1;
  var a = sh.getRange(s, 1, n, 1).getValues(), f = -1, l = -1;
  for (var i = 0; i < n; i++) { if (d_(a[i][0]) === ds) { if (f < 0) f = i; l = i; } else if (f >= 0) break; }
  if (f < 0) return { row: 2, rows: [] };
  return { row: s + f, rows: sh.getRange(s + f, 1, l - f + 1, 13).getValues() };
}
function logRows_(ds) { return logRange_(ds).rows; }
function findRow_(rows, date, time, id, caze) {
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (EV3.indexOf(r[3]) >= 0 && d_(r[0]) === String(date) && t_(r[1]) === String(time) &&
        String(r[5]) === String(id) && String(r[6] || '') === String(caze)) return i;
  }
  return -1;
}

/* =========================================================================
   3. STATE, QUEUE & ROLES
   ========================================================================= */
function normRoles_(arr) {
  var set = {};
  (arr || []).forEach(function (x) { x = String(x).trim(); if (STATUSES.indexOf(x) >= 0) set[x] = true; });
  var pause = PAUSES.filter(function (p) { return set[p]; })[0] || '', out = [];
  if (pause) out.push(pause); else if (set['Ready']) out.push('Ready');
  if (set['ตรวจ']) out.push('ตรวจ');
  if (set['ส่งต่อ']) out.push('ส่งต่อ');
  return out.length ? out : ['Ready'];
}
function roles_(v) {
  var s = String(v || '').trim(); if (!s) return ['Ready'];
  var arr = s.split(/[,|+]/).map(function (x) { return x.trim(); }).filter(function (x) { return STATUSES.indexOf(x) >= 0; });
  return arr.length ? normRoles_(arr) : ['ลางาน'];
}
function storeRoles_(r) { return r.length === 1 && r[0] === 'Ready' ? '' : r.join(','); }
function pauseOf_(roles) { return PAUSES.filter(function (p) { return roles.indexOf(p) >= 0; })[0] || ''; }
function canWork_(roles) { return roles.indexOf('Ready') >= 0 && !pauseOf_(roles); }
function has_(roles, role) { return roles.indexOf(role) >= 0 && !pauseOf_(roles); }
function roleNames_(vals, role) {
  var out = [];
  vals.forEach(function (r) { var n = cleanName_(r[1]); if (n && String(r[0]).trim() && has_(roles_(r[9]), role)) out.push(n); });
  return out;
}
function reviewerNames_(vals) {
  var out = [];
  vals.forEach(function (r) { var n = cleanName_(r[1]); if (n && String(r[0]).trim() && roles_(r[9]).indexOf('ตรวจ') >= 0) out.push(n); });
  return out;
}
function handoffNames_(vals) { return roleNames_(vals, 'ส่งต่อ'); }
function pickReviewer_(names, key) {
  if (!names.length) return '';
  var props = PropertiesService.getScriptProperties(), k = key || 'rr', i = (Number(props.getProperty(k)) || 0) % names.length;
  props.setProperty(k, String(i + 1));
  return names[i];
}

function syncWithLog_(sh) {
  var vals = stVals_(sh);
  if (!vals.some(function (r) { return r[2] !== 'free' && String(r[6] || '').trim(); })) return;
  var lg = tab_('Log'), n = lg.getLastRow() - 1, has = {}, out = [];
  if (n > 0) lg.getRange(2, 6, n, 2).getValues().forEach(function (r) { has[String(r[0]) + '|' + String(r[1]).trim()] = 1; });
  vals.forEach(function (r, i) { var c = String(r[6] || '').trim(); if (r[2] !== 'free' && c && !has[String(r[0]) + '|' + c]) out.push(i + 2); });
  if (!out.length) return;
  lock_(function () {
    out.forEach(function (row) { sh.getRange(row, 3, 1, 2).setValues([['free', Date.now()]]); sh.getRange(row, 7, 1, 3).setValues([['', '', '']]); });
  });
}

function promote_() {
  var sh = tab_('Status'), vals = stVals_(sh), any = false;
  vals.forEach(function (r, i) {
    if (r[2] !== 'free' || String(r[6] || '').trim() || !canWork_(roles_(r[9]))) return;
    var pend = pendList_(r[10]);
    if (!pend.length || caseOwner_(vals, pend[0].c, r[0], 'live')) return;
    var p = pend.shift(), now = new Date(), ms = now.getTime();
    sh.getRange(i + 2, 3, 1, 7).setValues([['busy', 0, r[4], Number(r[5]) || 0, String(p.c), ms, '']]);
    sh.getRange(i + 2, 11, 1, 2).setNumberFormat('@').setValues([[pend.length ? JSON.stringify(pend) : '', JSON.stringify({ c: String(p.c), why: String(p.why || ''), by: String(p.by || '') })]]);
    tab_('Log').appendRow([d_(now), t_(now), String(r[1]).trim(), EV_RET, String(p.by || ''), String(r[0]), String(p.c), String(p.why || '')]);
    any = true;
  });
  return any;
}

function logPack_(rows) {
  var counts = {}, done = {};
  rows.forEach(function (r) {
    var id = String(r[5]);
    if (r[3] === 'ถูกมอบหมายงาน') counts[id] = (counts[id] || 0) + 1;
    else if (r[3] === 'เสร็จสิ้น') done[id] = (done[id] || 0) + 1;
    else if (r[3] === 'ยกเลิกเสร็จสิ้น') done[id] = (done[id] || 0) - 1;
  });
  return { counts: counts, done: done };
}

function getState() {
  var c = cget_('st'); if (c) return JSON.parse(c);
  var sh = tab_('Status');
  if (!CACHE.get('sync')) { CACHE.put('sync', '1', 30); syncWithLog_(sh); lock_(function () { promote_(); }); }
  var vals = stVals_(sh), fix = [];
  vals.forEach(function (r, i) { if (String(r[1]).trim() && !String(r[0]).trim()) { r[0] = 'r' + Utilities.getUuid().slice(0, 8); fix.push(i); } });
  if (fix.length) lock_(function () {
    fix.forEach(function (i) { var cell = sh.getRange(i + 2, 1); if (!String(cell.getValue()).trim()) cell.setValue(vals[i][0]); });
  });
  var todayRows = logRows_(today_()), tp = logPack_(todayRows);
  var rows = vals.filter(function (r) { return String(r[1]).trim() && String(r[0]).trim(); }).map(function (r) {
    var free = r[2] === 'free', ro = roles_(r[9]), cc = free ? '' : String(r[6] || '').trim(), cur = parseJson_(r[11], null);
    return {
      id: String(r[0]), name: String(r[1]).trim(), status: free ? 'free' : 'busy', freeSince: Number(r[3]) || 0,
      total: Number(r[5]) || 0, currentCase: cc, caseSince: Number(r[7]) || 0, acceptedAt: free ? 0 : (Number(r[8]) || 0),
      leave: pauseOf_(ro), roles: ro, ready: canWork_(ro),
      ret: (cur && cc && String(cur.c) === cc) ? { why: String(cur.why || ''), by: String(cur.by || '') } : null,
      pendRet: pendList_(r[10]).length, holds: holdList_(r[12])
    };
  });
  var res = { rows: rows, today: today_(), counts: tp.counts, done: tp.done, cases: casesFrom_(vals, todayRows) };
  cput_('st', JSON.stringify(res), STATE_TTL);
  return res;
}

function setStatus(id, status, kind, caseNo, pin, who) {
  var caze = '', actor = cleanName_(who) || 'ผู้ควบคุม', assign = kind === 'assign';
  if (assign) {
    if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
    caze = String(caseNo || '').trim().slice(0, 40);
    if (!caze) throw new Error('ต้องกรอกเลขเคส');
  }
  lock_(function () {
    var sh = tab_('Status'), vals = stVals_(sh), i = findRowById_(vals, id);
    if (i < 0) return;
    var r = vals[i];
    if (assign && !canWork_(roles_(r[9]))) throw new Error('มอบหมายไม่ได้ เพราะคนนี้พักรับงาน');
    if (contactLocked_(r)) throw new Error('มอบหมายไม่ได้ เพราะคนนี้กำลังรอติดต่อผู้แจ้ง ต้องส่งต่อเคสก่อน');
    var cur = r[2] === 'free' ? 'free' : 'busy', want = status === 'free' ? 'free' : 'busy';
    if (assign && cur !== 'free') throw new Error('มอบหมายไม่ได้ เพราะคนนี้ไม่ว่างแล้ว');
    if (assign) {
      var dupOwner = caseOwner_(vals, caze, '', '');
      if (dupOwner) throw new Error('เคส ' + caze + ' ซ้ำ: ยังค้างอยู่กับ ' + dupOwner + ' (กำลังทำ / Pending / รอรับเคสคืน)');
      var firstOwner = firstAssignee_(caze, r[0]);
      if (firstOwner) throw new Error('เคส ' + caze + ' ซ้ำ: ถูกมอบหมายให้ ' + firstOwner + ' ไปก่อนแล้ว');
    }
    if (cur === want) return;
    var curCase = String(r[6] || '').trim(), now = new Date(), ms = now.getTime(), ev, upd;
    if (want === 'free') { ev = curCase ? 'เสร็จสิ้น' : 'ว่าง'; caze = curCase; upd = ['free', ms, r[4], r[5], '', '', '']; }
    else if (assign) { ev = 'ถูกมอบหมายงาน'; upd = ['busy', 0, r[4], (Number(r[5]) || 0) + 1, caze, ms, '']; }
    else { ev = 'ไม่ว่าง'; upd = ['busy', 0, r[4], r[5], r[6], r[7], r[8]]; }
    sh.getRange(i + 2, 3, 1, 7).setValues([upd]);
    var row = [d_(now), t_(now), String(r[1]), ev, assign ? actor : '', String(r[0]), caze, ''];
    if (ev === 'เสร็จสิ้น') row = row.concat(['', '', '', pickReviewer_(reviewerNames_(vals), 'rr')]);
    tab_('Log').appendRow(row);
    if (want === 'free') promote_();
  });
  bust_();
  return getState();
}

function setRoles(id, roles, pin, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var want = normRoles_(roles), touched = false, actor = cleanName_(who) || 'ผู้ควบคุม';
  lock_(function () {
    var sh = tab_('Status'), vals = stVals_(sh), i = findRowById_(vals, id);
    if (i < 0) return;
    var r = vals[i], was = roles_(r[9]);
    if (storeRoles_(was) === storeRoles_(want)) return;
    if (canWork_(was) && !canWork_(want) && r[2] !== 'free') throw new Error('เปลี่ยนสถานะไม่ได้ เพราะคนนี้ไม่ว่างแล้ว');
    var now = new Date();
    sh.getRange(i + 2, 10).setNumberFormat('@').setValue(storeRoles_(want));
    if (!canWork_(was) && canWork_(want) && r[2] === 'free') sh.getRange(i + 2, 4).setValue(now.getTime());
    tab_('Log').appendRow([d_(now), t_(now), String(r[1]), 'สถานะ ' + want.join('+'), actor, String(r[0]), '', '']);
    promote_();
    touched = true;
  });
  if (touched) sweep_();
  bust_();
  return getState();
}

/* =========================================================================
   4. CASE, REVIEW & HOLD ACTIONS
   ========================================================================= */
function contactInfo_(r) {
  if (r[2] === 'free') return null;
  var raw = PropertiesService.getScriptProperties().getProperty('wait_' + r[0]);
  if (!raw) return null;
  var cur = String(r[6]).trim() + '|' + r[8];
  if (raw.charAt(0) === '{') {
    var o = parseJson_(raw, null);
    return (o && String(o.c) === String(r[6]).trim() && String(o.acc) === String(r[8])) ? o : null;
  }
  return raw === cur ? { c: String(r[6]).trim(), acc: r[8], due: 0 } : null;
}
function contactLocked_(r) { return !!contactInfo_(r); }
function setContact(id, caze, on, waitMs) {
  lock_(function () {
    var props = PropertiesService.getScriptProperties(), k = 'wait_' + id;
    if (!on) { props.deleteProperty(k); return; }
    var vals = stVals_(tab_('Status')), i = findRowById_(vals, id);
    if (i >= 0 && String(vals[i][6]).trim() === String(caze)) {
      props.setProperty(k, JSON.stringify({ c: String(caze), acc: vals[i][8], due: Date.now() + (Number(waitMs) || 600000) }));
    }
  });
  bust_();
  return true;
}

function casesFrom_(vals, rows) {
  var active = [];
  (vals || []).forEach(function (r) {
    var id = String(r[0]).trim(), name = String(r[1]).trim(), c = String(r[6] || '').trim();
    if (!id || !name) return;
    if (r[2] !== 'free' && c) {
      var acc = Number(r[8]) || 0, cur = parseJson_(r[11], null), info = contactInfo_(r);
      active.push({ id: id, name: name, caze: c, state: acc ? 'accepted' : 'assigned', since: Number(r[7]) || 0, acceptedAt: acc, reason: '', time: '',
        contactDue: info ? Number(info.due) || 0 : 0,
        ret: (cur && String(cur.c) === c) ? { why: String(cur.why || ''), by: String(cur.by || '') } : null });
    }
    holdList_(r[12]).forEach(function (h) { active.push({ id: id, name: name, caze: h.c, state: 'hold', since: h.at, acceptedAt: 0, reason: '', time: '', ret: null }); });
    pendList_(r[10]).forEach(function (p) { active.push({ id: id, name: name, caze: String(p.c), state: 'retwait', since: Number(p.at) || 0, acceptedAt: 0, reason: '', time: '', ret: { why: String(p.why || ''), by: String(p.by || '') } }); });
  });
  active.sort(function (a, b) { return b.since - a.since; });
  var fin = [], stamp = {};
  rows.forEach(function (r) {
    var ev = r[3], id = String(r[5]), c = String(r[6] || ''), k = id + '|' + c, tm = t_(r[1]);
    if (ev === 'ถูกมอบหมายงาน' || ev === EV_RET || ev === EV_RESUME) stamp[k] = { a: tm, r: '' };
    else if (ev === 'รับงาน') { stamp[k] = stamp[k] || { a: '', r: '' }; stamp[k].r = tm; }
    else if (ev === 'เสร็จสิ้น' || ev === 'ส่งต่อเคส') {
      var s = stamp[k] || { a: '', r: '' };
      fin.push({ id: id, name: String(r[2]), caze: c, state: ev === 'เสร็จสิ้น' ? 'done' : 'handoff', since: 0, reason: String(r[7] || ''), time: tm,
        assignedTime: s.a, acceptedTime: s.r, ack: ackStr_(r[8]), result: String(r[9] || ''), wrong: String(r[10] || ''), claim: String(r[11] || ''), to: String(r[12] || '') });
    } else if (ev === 'ยกเลิกเสร็จสิ้น') {
      for (var j = fin.length - 1; j >= 0; j--) if (fin[j].state === 'done' && fin[j].id === id && fin[j].caze === c) { fin.splice(j, 1); break; }
    }
  });
  fin.reverse();
  return active.concat(fin.slice(0, 200));
}

function caseAction(id, caze, action, reason) {
  caze = String(caze || '').trim();
  var why = String(reason || '').trim().slice(0, 200);
  if (['accept', 'done', 'handoff', 'hold', 'resume', 'reopen'].indexOf(action) < 0) throw new Error('คำสั่งไม่ถูกต้อง');
  if (action === 'handoff' && !why) throw new Error('ต้องระบุเหตุผลที่ส่งต่อเคส');
  lock_(function () {
    var sh = tab_('Status'), vals = stVals_(sh), i = findRowById_(vals, id);
    if (i < 0) return;
    var r = vals[i], curCase = String(r[6] || '').trim(), now = new Date(), ms = now.getTime(), dateStr = d_(now), ev;
    if (action === 'reopen') {
      if (r[2] !== 'free' || curCase) throw new Error('ย้อนกลับไม่ได้ เพราะคนนี้ได้รับเคสใหม่แล้ว');
      var dupRe = caseOwner_(vals, caze, r[0], false);
      if (dupRe) throw new Error('ย้อนกลับไม่ได้ เคส ' + caze + ' ซ้ำ: ' + dupRe + ' ถือเคสนี้อยู่');
      var net = 0, asgAt = 0, accAt = 0;
      logRows_(dateStr).forEach(function (x) {
        if (String(x[5]) !== String(id) || String(x[6] || '') !== caze) return;
        if (x[3] === 'เสร็จสิ้น') net++;
        else if (x[3] === 'ยกเลิกเสร็จสิ้น') net--;
        else if (x[3] === 'ถูกมอบหมายงาน' || x[3] === EV_RET || x[3] === EV_RESUME) { asgAt = rowMs_(x); accAt = 0; }
        else if (x[3] === 'รับงาน') accAt = rowMs_(x);
      });
      if (net <= 0) return;
      sh.getRange(i + 2, 3, 1, 2).setValues([['busy', 0]]);
      sh.getRange(i + 2, 7, 1, 3).setValues([[caze, asgAt || ms, accAt || '']]);
      ev = 'ยกเลิกเสร็จสิ้น';
    } else if (action === 'resume') {
      var hl = holdList_(r[12]), hi = -1;
      hl.forEach(function (h, n) { if (hi < 0 && h.c.trim().toLowerCase() === caze.toLowerCase()) hi = n; });
      if (hi < 0) return;
      if (r[2] !== 'free' || curCase) throw new Error('กลับไปรับงานไม่ได้ เพราะคุณมีเคสที่กำลังทำอยู่ ทำให้เสร็จก่อน');
      if (!canWork_(roles_(r[9]))) throw new Error('กลับไปรับงานไม่ได้ เพราะพักรับงานอยู่');
      var dupRs = caseOwner_(vals, caze, r[0], 'live');
      if (dupRs) throw new Error('กลับไปรับงานไม่ได้ เคส ' + caze + ' ซ้ำ: ยังค้างอยู่กับ ' + dupRs);
      caze = hl[hi].c; hl.splice(hi, 1);
      sh.getRange(i + 2, 3, 1, 7).setValues([['busy', 0, r[4], Number(r[5]) || 0, caze, ms, ms]]);
      sh.getRange(i + 2, 11, 1, 3).setNumberFormat('@').setValues([[r[10], '', hl.length ? JSON.stringify(hl) : '']]);
      ev = EV_RESUME;
    } else {
      if (r[2] === 'free' || !curCase || curCase !== caze) return;
      if (action === 'accept') {
        if (Number(r[8]) || 0) return;
        var dupAcc = caseOwner_(vals, caze, r[0], 'busy');
        if (dupAcc) throw new Error('เคส ' + caze + ' ซ้ำ: ' + dupAcc + ' ถือเคสนี้อยู่แล้ว รับงานไม่ได้');
        sh.getRange(i + 2, 9).setValue(ms); ev = 'รับงาน';
      } else {
        if (!(Number(r[8]) || 0)) throw new Error('ต้องกดรับงานก่อน');
        ev = action === 'done' ? 'เสร็จสิ้น' : action === 'hold' ? EV_HOLD : 'ส่งต่อเคส';
        sh.getRange(i + 2, 3, 1, 2).setValues([['free', ms]]);
        sh.getRange(i + 2, 7, 1, 3).setValues([['', '', '']]);
        PropertiesService.getScriptProperties().deleteProperty('wait_' + id);
        if (action === 'hold') {
          var hold = holdList_(r[12]); hold.push({ c: caze, at: ms });
          sh.getRange(i + 2, 13).setNumberFormat('@').setValue(JSON.stringify(hold));
        }
      }
    }
    var row = [dateStr, t_(now), String(r[1]), ev, '', String(r[0]), caze, action === 'handoff' || action === 'hold' ? why : ''];
    if (ev === 'เสร็จสิ้น') row = row.concat(['', '', '', pickReviewer_(reviewerNames_(vals), 'rr')]);
    else if (ev === 'ส่งต่อเคส') row = row.concat(['', '', '', pickReviewer_(handoffNames_(vals), 'rrh')]);
    tab_('Log').appendRow(row);
    if (ev === EV_RESUME) tab_('Log').appendRow([dateStr, row[1], String(r[1]), 'รับงาน', '', String(r[0]), caze, '']);
    if (ev === 'เสร็จสิ้น' || ev === 'ส่งต่อเคส' || ev === EV_HOLD) promote_();
  });
  bust_();
  return getState();
}

function ackHandoff(date, time, id, caze, pin, result, reason, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var res = String(result || ''), why = String(reason || '').trim().slice(0, 200), me = cleanName_(who);
  lock_(function () {
    var rg = logRange_(String(date)), i = findRow_(rg.rows, date, time, id, caze);
    if (i < 0) throw new Error('ไม่พบรายการในชีต Log');
    var r = rg.rows[i], done = r[3] !== 'ส่งต่อเคส', asg = String(r[11] || '');
    if ((done ? !r[9] : !r[8]) && (done || asg)) {
      if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
      if (asg && asg !== me) throw new Error('เคสนี้ถูกแบ่งให้ ' + asg);
    }
    if (done && res !== 'ถูกต้อง' && res !== 'ผิด') throw new Error('คำสั่งไม่ถูกต้อง');
    if (done && res === 'ผิด' && !why) throw new Error('ต้องระบุเหตุผลที่ผิด');
    if (done ? !r[9] : !r[8]) tab_('Log').getRange(rg.row + i, 9, 1, 4).setNumberFormat('@').setValues([[stamp_(), done ? res : '', done && res === 'ผิด' ? why : '', me]]);
  });
  bust_(String(date));
  return true;
}

function returnCase(date, time, id, caze, pin, reason, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var why = String(reason || '').trim().slice(0, 200), me = cleanName_(who);
  if (!why) throw new Error('ต้องระบุเหตุผลที่คืนเคส');
  if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var rg = logRange_(String(date)), i = findRow_(rg.rows, date, time, id, caze);
    if (i < 0) throw new Error('ไม่พบรายการในชีต Log');
    var r = rg.rows[i], asg = String(r[11] || '');
    if (r[3] !== 'ส่งต่อเคส') throw new Error('คืนได้เฉพาะเคสที่ส่งต่อ');
    if (r[8]) throw new Error('รายการนี้ดำเนินการแล้ว');
    if (asg && asg !== me) throw new Error('เคสนี้ถูกแบ่งให้ ' + asg);
    var st = tab_('Status'), vals = stVals_(st), j = findRowById_(vals, id);
    if (j < 0) throw new Error('ไม่พบพนักงานเจ้าของเคสในชีต Status');
    var pend = pendList_(vals[j][10]);
    tab_('Log').getRange(rg.row + i, 9, 1, 4).setNumberFormat('@').setValues([[stamp_(), 'คืนเคส', why, me]]);
    pend.push({ c: String(caze), why: why, by: me, at: Date.now() });
    st.getRange(j + 2, 11).setNumberFormat('@').setValue(JSON.stringify(pend));
    promote_();
  });
  bust_(String(date)); bust_();
  return true;
}

function transferCase(date, time, id, caze, pin, toId, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var me = cleanName_(who); if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var rg = logRange_(String(date)), i = findRow_(rg.rows, date, time, id, caze);
    if (i < 0) throw new Error('ไม่พบรายการในชีต Log');
    var r = rg.rows[i], asg = String(r[11] || '');
    if (r[3] !== 'ส่งต่อเคส' || r[8]) throw new Error('รายการนี้ดำเนินการแล้ว');
    if (asg && asg !== me) throw new Error('เคสนี้ถูกแบ่งให้ ' + asg);
    var st = tab_('Status'), vals = stVals_(st), j = findRowById_(vals, toId);
    if (j < 0 || String(toId) === String(id)) throw new Error('เลือกผู้รับโอนไม่ถูกต้อง');
    var t = vals[j];
    if (t[2] !== 'free' || String(t[6] || '').trim() || !canWork_(roles_(t[9]))) throw new Error('โอนไม่ได้ เพราะผู้รับไม่ว่างแล้ว');
    var owner = caseOwner_(vals, caze, '', '');
    if (owner) throw new Error('เคส ' + caze + ' ซ้ำ: ยังค้างอยู่กับ ' + owner);
    var now = new Date(), toName = String(t[1]).trim(), sh = tab_('Log');
    st.getRange(j + 2, 3, 1, 7).setValues([['busy', 0, t[4], (Number(t[5]) || 0) + 1, String(caze), now.getTime(), '']]);
    st.getRange(j + 2, 12).setValue('');
    sh.getRange(rg.row + i, 9, 1, 5).setNumberFormat('@').setValues([[stamp_(now), 'โอนเคส', '', me, toName]]);
    sh.appendRow([d_(now), t_(now), String(r[2]), 'โอนเคส', me, String(id), String(caze), '', '', '', '', '', toName]);
    sh.appendRow([d_(now), t_(now), toName, 'ถูกมอบหมายงาน', me, String(toId), String(caze), 'โอนจาก ' + r[2] + ': ' + (r[7] || '')]);
  });
  bust_(String(date)); bust_();
  return true;
}

function takeOver(date, time, id, caze, pin, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var me = cleanName_(who); if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var rg = logRange_(String(date)), i = findRow_(rg.rows, date, time, id, caze);
    if (i < 0) throw new Error('ไม่พบรายการในชีต Log');
    var r = rg.rows[i];
    if (r[3] === 'ส่งต่อเคส' ? r[8] : r[9]) throw new Error('รายการนี้ดำเนินการแล้ว');
    tab_('Log').getRange(rg.row + i, 12).setNumberFormat('@').setValue(me);
  });
  bust_(String(date));
  return true;
}

function importCases(list, pin, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var actor = cleanName_(who) || 'ผู้ควบคุม';
  var out = lock_(function () {
    var sh = tab_('Log'), last = sh.getLastRow(), seen = {};
    if (last > 1) sh.getRange(2, 4, last - 1, 7).getValues().forEach(function (r) {
      var c = String(r[3] || '').trim();
      if (c && (r[0] === 'เสร็จสิ้น' || r[0] === 'นำเข้าตรวจ') && !r[6]) seen[c] = true;
    });
    var now = new Date(), date = d_(now), time = t_(now), names = reviewerNames_(stVals_(tab_('Status'))), rows = [], skipped = 0;
    (list || []).slice(0, 200).forEach(function (v) {
      var pair = v instanceof Array ? v : [v, ''], c = String(pair[0] || '').trim().slice(0, 40);
      if (!c) return;
      if (seen[c]) { skipped++; return; }
      seen[c] = true;
      rows.push([date, time, cleanName_(pair[1]) || 'นำเข้า', 'นำเข้าตรวจ', actor, 'import', c, '', '', '', '', pickReviewer_(names, 'rr')]);
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 12).setNumberFormat('@').setValues(rows);
    return { added: rows.length, skipped: skipped };
  });
  bust_();
  return out;
}

function sweep_() {
  lock_(function () {
    var svals = stVals_(tab_('Status')), pools = { check: reviewerNames_(svals), hand: handoffNames_(svals) };
    var props = PropertiesService.getScriptProperties(), sig = JSON.stringify(pools.check.slice().sort()), moved = props.getProperty('checkPool') !== sig;
    var sh = tab_('Log'), last = sh.getLastRow();
    if (last < 2) { props.setProperty('checkPool', sig); return; }
    var vals = sh.getRange(2, 1, last - 1, 12).getValues(), open = {}, voided = {}, items = { check: [], hand: [] }, changed = false;
    vals.forEach(function (r, i) {
      var k = String(r[5]) + '|' + String(r[6] || '');
      if (r[3] === 'เสร็จสิ้น') open[k] = i;
      else if (r[3] === 'ยกเลิกเสร็จสิ้น' && open[k] !== undefined) { voided[open[k]] = true; delete open[k]; }
    });
    vals.forEach(function (r, i) {
      if ((r[3] === 'เสร็จสิ้น' || r[3] === 'นำเข้าตรวจ') && !r[9] && !voided[i]) items.check.push(i);
      else if (r[3] === 'ส่งต่อเคส' && !r[8]) items.hand.push(i);
    });
    ['check', 'hand'].forEach(function (kind) {
      var names = pools[kind], load = {}, quota = {}, todo = [];
      names.forEach(function (n) { load[n] = 0; });
      if (kind === 'check' && moved && names.length) {
        var held = {}, base = Math.floor(items[kind].length / names.length), extra = items[kind].length % names.length;
        items[kind].forEach(function (i) { var w = String(vals[i][11] || ''); held[w] = (held[w] || 0) + 1; });
        names.slice().sort(function (a, b) { return (held[b] || 0) - (held[a] || 0); }).forEach(function (n, x) { quota[n] = base + (x < extra ? 1 : 0); });
      }
      items[kind].forEach(function (i) {
        var w = String(vals[i][11] || '');
        if (w && names.indexOf(w) >= 0 && (quota[w] === undefined || load[w] < quota[w])) load[w]++; else todo.push(i);
      });
      todo.forEach(function (i) {
        var pick = ''; names.forEach(function (n) { if (!pick || load[n] < load[pick]) pick = n; });
        if (pick) load[pick]++;
        if (String(vals[i][11] || '') !== pick) { vals[i][11] = pick; changed = true; }
      });
    });
    if (changed) sh.getRange(2, 12, vals.length, 1).setNumberFormat('@').setValues(vals.map(function (r) { return [String(r[11] || '')]; }));
    props.setProperty('checkPool', sig);
  });
  bust_();
}

function pendingCase(date, time, id, caze, pin, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var me = cleanName_(who); if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var rg = logRange_(String(date)), i = findRow_(rg.rows, date, time, id, caze);
    if (i < 0) throw new Error('ไม่พบรายการในชีต Log');
    var r = rg.rows[i], asg = String(r[11] || '');
    if (r[3] !== 'ส่งต่อเคส') throw new Error('ทำรายการได้เฉพาะเคสที่ส่งต่อ');
    if (r[8]) throw new Error('รายการนี้ดำเนินการแล้ว');
    if (asg && asg !== me) throw new Error('เคสนี้ถูกแบ่งให้ ' + asg);
    var st = tab_('Status'), vals = stVals_(st), j = findRowById_(vals, id);
    if (j < 0) throw new Error('ไม่พบพนักงานเจ้าของเคสในชีต Status');
    var owner = caseOwner_(vals, caze, '', '');
    if (owner) throw new Error('เคส ' + caze + ' ซ้ำ: ยังค้างอยู่กับ ' + owner);
    var now = new Date(), hold = holdList_(vals[j][12]), sh = tab_('Log');
    sh.getRange(rg.row + i, 9, 1, 4).setNumberFormat('@').setValues([[stamp_(now), EV_HOLD, '', me]]);
    hold.push({ c: String(caze), at: now.getTime() });
    st.getRange(j + 2, 13).setNumberFormat('@').setValue(JSON.stringify(hold));
    sh.appendRow([d_(now), t_(now), String(vals[j][1]).trim(), EV_HOLD, me, String(id), String(caze), '']);
  });
  bust_(String(date)); bust_();
  return true;
}

function holdHandoff(id, caze, reason) {
  var why = String(reason || '').trim().slice(0, 200);
  if (!why) throw new Error('ต้องระบุเหตุผลที่ส่งต่อเคส');
  lock_(function () {
    var sh = tab_('Status'), vals = stVals_(sh), i = findRowById_(vals, id);
    if (i < 0) return;
    var r = vals[i], hold = holdList_(r[12]), left = hold.filter(function (h) { return h.c !== String(caze); });
    if (left.length === hold.length) return;
    sh.getRange(i + 2, 13).setNumberFormat('@').setValue(left.length ? JSON.stringify(left) : '');
    var now = new Date(), d = d_(now), t = t_(now);
    tab_('Log').appendRow([d, t, String(r[1]), EV_RESUME, '', String(r[0]), String(caze), '']);
    tab_('Log').appendRow([d, t, String(r[1]), 'ส่งต่อเคส', '', String(r[0]), String(caze), why, '', '', '', pickReviewer_(handoffNames_(vals), 'rrh')]);
  });
  bust_();
  return getState();
}

function returnHoldToOwner(id, caze, pin, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var me = cleanName_(who); if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var sh = tab_('Status'), vals = stVals_(sh), i = findRowById_(vals, id);
    if (i < 0) throw new Error('ไม่พบเจ้าของเคส');
    var r = vals[i], hold = holdList_(r[12]), left = hold.filter(function (h) { return h.c !== String(caze); });
    if (left.length === hold.length) throw new Error('เคสนี้ไม่ได้ Pending แล้ว');
    if (r[2] !== 'free' || String(r[6] || '').trim() || !canWork_(roles_(r[9]))) throw new Error('โอนไม่ได้ เพราะเจ้าของเคสไม่ว่างแล้ว');
    var owner = caseOwner_(vals, caze, r[0], '');
    if (owner) throw new Error('เคส ' + caze + ' ซ้ำ: ยังค้างอยู่กับ ' + owner);
    var now = new Date();
    sh.getRange(i + 2, 3, 1, 7).setValues([['busy', 0, r[4], Number(r[5]) || 0, String(caze), now.getTime(), '']]);
    sh.getRange(i + 2, 12, 1, 2).setNumberFormat('@').setValues([['', left.length ? JSON.stringify(left) : '']]);
    tab_('Log').appendRow([d_(now), t_(now), String(r[1]), EV_RESUME, me, String(id), String(caze), 'โอนกลับให้เจ้าของเคส']);
  });
  bust_();
  return true;
}

function transferHold(id, caze, pin, toId, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var me = cleanName_(who); if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var st = tab_('Status'), vals = stVals_(st), i = findRowById_(vals, id), j = findRowById_(vals, toId);
    if (i < 0) throw new Error('ไม่พบเจ้าของเคส');
    if (j < 0 || String(toId) === String(id)) throw new Error('เลือกผู้รับโอนไม่ถูกต้อง');
    var r = vals[i], t = vals[j], hold = holdList_(r[12]), left = hold.filter(function (h) { return h.c !== String(caze); });
    if (left.length === hold.length) throw new Error('เคสนี้ไม่ได้ Pending แล้ว');
    if (t[2] !== 'free' || String(t[6] || '').trim() || !canWork_(roles_(t[9]))) throw new Error('โอนไม่ได้ เพราะผู้รับไม่ว่างแล้ว');
    var owner = caseOwner_(vals, caze, r[0], '');
    if (owner) throw new Error('เคส ' + caze + ' ซ้ำ: ยังค้างอยู่กับ ' + owner);
    var now = new Date(), toName = String(t[1]).trim(), sh = tab_('Log');
    st.getRange(i + 2, 13).setNumberFormat('@').setValue(left.length ? JSON.stringify(left) : '');
    st.getRange(j + 2, 3, 1, 7).setValues([['busy', 0, t[4], (Number(t[5]) || 0) + 1, String(caze), now.getTime(), '']]);
    st.getRange(j + 2, 12).setValue('');
    sh.appendRow([d_(now), t_(now), String(r[1]).trim(), 'โอนเคส', me, String(id), String(caze), '', '', '', '', '', toName]);
    sh.appendRow([d_(now), t_(now), toName, 'ถูกมอบหมายงาน', me, String(toId), String(caze), 'โอนจากเคส Pending ของ ' + String(r[1]).trim()]);
  });
  bust_();
  return true;
}

function cancelHold(id, caze, pin, who) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var me = cleanName_(who); if (!me) throw new Error('ต้องเลือกชื่อผู้ตรวจ');
  lock_(function () {
    var st = tab_('Status'), vals = stVals_(st), i = findRowById_(vals, id);
    if (i < 0) throw new Error('ไม่พบเจ้าของเคส');
    var r = vals[i], hold = holdList_(r[12]), left = hold.filter(function (h) { return h.c !== String(caze); });
    if (left.length === hold.length) throw new Error('เคสนี้ไม่ได้ Pending แล้ว');
    st.getRange(i + 2, 13).setNumberFormat('@').setValue(left.length ? JSON.stringify(left) : '');
    var now = new Date();
    tab_('Log').appendRow([d_(now), t_(now), String(r[1]).trim(), 'ยกเลิกเคสแล้ว', me, String(id), String(caze), '']);
  });
  bust_();
  return true;
}

/* =========================================================================
   5. LOG, KPI REPORT & ARCHIVE
   ========================================================================= */
function getDayLog(date) {
  var ds = String(date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ds)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  var c = cget_('d:' + ds); if (c) return JSON.parse(c);
  var rows = logRows_(ds), p = logPack_(rows);
  p.cases = casesFrom_(null, rows); p.date = ds;
  cput_('d:' + ds, JSON.stringify(p), 120);
  return p;
}

function getControlLog(date, pin) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var ds = String(date || today_());
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ds)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  var c = cget_('c:' + ds); if (c) return JSON.parse(c);
  var res = { date: ds, rows: logRows_(ds).map(function (r) {
    return { time: t_(r[1]), name: String(r[2]), event: evName_(r[3]), by: String(r[4] || ''), id: String(r[5]),
      caze: showCase_(r), reason: String(r[7] || ''), ack: ackStr_(r[8]), result: String(r[9] || ''),
      wrong: String(r[10] || ''), claim: String(r[11] || ''), to: String(r[12] || '') };
  }) };
  cput_('c:' + ds, JSON.stringify(res), ds === today_() ? 4 : 60);
  return res;
}

function searchLog(query, pin) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var q = String(query || '').trim().toLowerCase().slice(0, 40), res = { q: q, total: 0, rows: [] };
  if (q.length < 2) return res;
  var sh = tab_('Log'), last = sh.getLastRow();
  if (last < 2) return res;
  var v = sh.getRange(2, 1, last - 1, 13).getValues(), undone = {};
  for (var i = v.length - 1; i >= 0; i--) {
    var r = v[i], caze = showCase_(r), k = String(r[5]) + '|' + String(r[6] || ''), voided = false;
    if (r[3] === 'ยกเลิกเสร็จสิ้น') undone[k] = (undone[k] || 0) + 1;
    else if (r[3] === 'เสร็จสิ้น' && undone[k]) { undone[k]--; voided = true; }
    if (String(r[2]).toLowerCase().indexOf(q) < 0 && caze.toLowerCase().indexOf(q) < 0) continue;
    res.total++;
    if (res.rows.length < SEARCH_MAX) res.rows.push({
      date: d_(r[0]), time: t_(r[1]), name: String(r[2]), event: evName_(r[3]), id: String(r[5]), ack: ackStr_(r[8]), voided: voided,
      by: String(r[4] || ''), caze: caze, reason: String(r[7] || ''), result: String(r[9] || ''),
      wrong: String(r[10] || ''), claim: String(r[11] || ''), to: String(r[12] || '')
    });
  }
  return res;
}

function getReport(from, to, pin) {
  if (!pinOk_(pin)) throw new Error('รหัสผู้ควบคุมไม่ถูกต้อง');
  var re = /^\d{4}-\d{2}-\d{2}$/;
  from = String(from || ''); to = String(to || '');
  if (!re.test(from) || !re.test(to)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  if (from > to) { var x = from; from = to; to = x; }
  if ((Date.parse(to) - Date.parse(from)) / 864e5 + 1 > REPORT_MAX_DAYS) throw new Error('เลือกช่วงเวลาได้ไม่เกิน ' + REPORT_MAX_DAYS + ' วัน');
  var sh = tab_('Log'), last = sh.getLastRow();
  var log = last < 2 ? [] : sh.getRange(2, 1, last - 1, 12).getValues();
  var res = buildReport_(log, stVals_(tab_('Status')), from, to);
  res.today = today_();
  return res;
}

function buildReport_(log, status, from, to) {
  var people = {}, order = [], byName = {};
  function person(id, name) {
    if (!people[id]) {
      people[id] = { id: id, name: name, assigned: 0, days: {}, checks: 0, checkSecs: [], handled: 0 };
      order.push(id);
      if (!byName[name]) byName[name] = id;
    }
    return people[id];
  }
  status.forEach(function (r) { var id = String(r[0]).trim(), name = String(r[1]).trim(); if (id && name) person(id, name); });
  function inRange(d) { return d >= from && d <= to; }
  function secs(a, b) { return a && b && b >= a ? Math.round((b - a) / 1000) : null; }
  function ms(date, time) { var t = Date.parse(date + 'T' + time + '+07:00'); return isNaN(t) ? 0 : t; }

  var open = {}, lastDone = {}, cases = [], checkRows = [];
  log.forEach(function (r) {
    var date = d_(r[0]), time = t_(r[1]), ev = String(r[3]), id = String(r[5]), caze = showCase_(r);
    if (!date) return;
    var at = ms(date, time), k = id + '|' + String(r[6] || ''), imported = ev === 'นำเข้าตรวจ';
    var ack = ackStr_(r[8]), claim = String(r[11] || '').trim();

    if ((ev === 'เสร็จสิ้น' || imported || ev === 'ส่งต่อเคส') && ack && claim && inRange(ack.slice(0, 10))) {
      checkRows.push({ name: claim, hand: ev === 'ส่งต่อเคส', sec: secs(at, ms(ack.slice(0, 10), ack.slice(11))), date: ack.slice(0, 10) });
    }
    if (ev === 'ถูกมอบหมายงาน') {
      open[k] = { a: at, acc: 0, ret: false };
      if (inRange(date)) { var p = person(id, String(r[2])); p.assigned++; p.days[date] = 1; }
    } else if (ev === EV_RET || ev === EV_RESUME) {
      var prevRet = open[k] ? open[k].ret : false;
      open[k] = { a: at, acc: 0, ret: ev === EV_RET || prevRet, noWait: ev === EV_RESUME };
      if (inRange(date)) person(id, String(r[2])).days[date] = 1;
    } else if (ev === 'รับงาน') {
      open[k] = open[k] || { a: 0, acc: 0, ret: false };
      open[k].acc = at;
    } else if (ev === 'เสร็จสิ้น' || ev === 'ส่งต่อเคส' || imported) {
      var s = imported ? { a: 0, acc: 0, ret: false } : open[k] || { a: 0, acc: 0, ret: false };
      var isHand = ev === 'ส่งต่อเคส', res9 = String(r[9] || ''), returned = isHand && res9 === 'คืนเคส';
      var c = { date: date, time: time, id: id, name: String(r[2]).trim(), caze: caze,
        type: isHand ? 'handoff' : imported ? 'import' : 'done',
        wait: s.noWait ? null : secs(s.a, s.acc), work: secs(s.acc, at), total: secs(s.a, at),
        result: isHand ? '' : res9, wrong: isHand ? '' : String(r[10] || ''),
        reason: String(r[7] || ''), checker: claim, ack: ack, returned: returned,
        hstate: isHand ? (returned ? 'ret' : ack ? 'ok' : 'pend') : '',
        hwhy: returned ? String(r[10] || '') : '', afterRet: !!s.ret };
      if (ev === 'เสร็จสิ้น') lastDone[k] = c;
      cases.push(c);
    } else if (ev === 'ยกเลิกเสร็จสิ้น') {
      if (lastDone[k]) { lastDone[k].voided = true; delete lastDone[k]; }
    }
  });

  var unmatched = 0;
  cases = cases.filter(function (c) {
    if (c.voided || !inRange(c.date)) return false;
    if (c.type === 'import') {
      var id = byName[c.name];
      if (!id) { unmatched++; return false; }
      c.id = id;
    }
    person(c.id, c.name).days[c.date] = 1;
    return true;
  });
  checkRows.forEach(function (x) {
    var id = byName[x.name]; if (!id) return;
    var p = people[id];
    if (x.hand) p.handled++; else { p.checks++; if (x.sec !== null) p.checkSecs.push(x.sec); }
  });

  return {
    from: from, to: to, unmatched: unmatched, cases: cases,
    people: order.map(function (id) { var p = people[id]; p.days = Object.keys(p.days).length; return p; })
  };
}

function rebalanceNow() {
  PropertiesService.getScriptProperties().deleteProperty('checkPool');
  var names = reviewerNames_(stVals_(tab_('Status')));
  Logger.log('คนที่อยู่สถานะตรวจ: ' + (names.join(', ') || 'ไม่มี'));
  sweep_();
  var count = {};
  logRows_(today_()).forEach(function (r) {
    if ((r[3] === 'เสร็จสิ้น' || r[3] === 'นำเข้าตรวจ') && !r[9]) {
      var n = String(r[11] || 'ยังไม่มีผู้ตรวจ');
      count[n] = (count[n] || 0) + 1;
    }
  });
  Logger.log('เคสรอตรวจวันนี้: ' + JSON.stringify(count));
}

// ย้าย Log ที่เก่ากว่า keepDays วัน (ขั้นต่ำ 30 วัน) ไปเก็บที่ชีต Log_Archive เพื่อรักษาความเร็วระบบ
// ย้าย Log ที่เก่ากว่า keepDays วัน ไปเก็บแยกแท็บตามปี (เช่น Log_Archive_2026)
function archiveOldLogs(keepDays) {
  var days = Math.max(1, Number(keepDays) || 90);
  var cutoff = Utilities.formatDate(new Date(Date.now() - days * 864e5), TZ, 'yyyy-MM-dd');
  var res = lock_(function () {
    var ss = ss_(), sh = tab_('Log'), last = sh.getLastRow();
    if (last < 2) return { moved: 0, detail: '' };
    var vals = sh.getRange(2, 1, last - 1, LOG_HEAD.length).getValues(), byYear = {}, keepRows = [], total = 0;
    vals.forEach(function (r) {
      var ds = d_(r[0]);
      if (ds && ds < cutoff) {
        r[0] = ds;
        r[1] = t_(r[1]);
        var m = ds.match(/^(\d{4})-/), yr = m ? m[1] : 'Other';
        (byYear[yr] = byYear[yr] || []).push(r);
        total++;
      } else {
        keepRows.push(r);
      }
    });
    if (!total) return { moved: 0, detail: '' };
    var years = Object.keys(byYear).sort();
    years.forEach(function (yr) {
      var name = 'Log_Archive_' + yr, list = byYear[yr], arch = ss.getSheetByName(name);
      if (!arch) {
        arch = ss.insertSheet(name, ss.getSheets().length);
        arch.getRange('A:B').setNumberFormat('@');
        arch.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight('bold');
        arch.setFrozenRows(1);
      }
      arch.getRange(arch.getLastRow() + 1, 1, list.length, LOG_HEAD.length).setValues(list);
    });
    sh.getRange(2, 1, last - 1, LOG_HEAD.length).clearContent();
    if (keepRows.length) sh.getRange(2, 1, keepRows.length, LOG_HEAD.length).setValues(keepRows);
    return {
      moved: total,
      detail: years.map(function (y) { return 'Log_Archive_' + y + ': ' + byYear[y].length; }).join(', ')
    };
  });
  if (res.moved) bust_();
  Logger.log('ย้ายข้อมูลก่อนวันที่ ' + cutoff + ' แล้ว ' + res.moved + ' แถว' + (res.detail ? ' (' + res.detail + ')' : ''));
  return res.moved;
}
// function archive30Days() {
//   archiveOldLogs(1);
// }