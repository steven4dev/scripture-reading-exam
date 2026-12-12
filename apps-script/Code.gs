/**
 * 115年度小狀元讀經會考 報到後端（Google Apps Script）
 * 綁定在「115報到系統」試算表：擴充功能 → Apps Script，貼上本檔。
 * 1. 專案設定 → 指令碼屬性 → 新增 VIEW_KEY = 管理頁密碼（只用來解鎖管理頁）
 * 2. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
 * 3. 複製網頁應用程式網址，用 ?u=網址 的連結開啟報到頁與管理頁一次即可記住
 * 報到頁不需密碼；請勿公開網頁應用程式網址。
 */
var SCAN = '掃碼記錄', ROSTER = '名冊', MAXROW = 600;

function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (_) {}
  return handle_(p);
}

function handle_(p) {
  if (p.action === 'verify') {
    var vkey = PropertiesService.getScriptProperties().getProperty('VIEW_KEY');
    return out_({ ok: !!(vkey && p.key === vkey), error: 'wrong password' });
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (p.action) {
      case 'roster': return out_(state_());
      case 'checkin': return out_(checkin_(p));
      case 'undo': return out_(undo_(p));
      case 'companions': return out_(companions_(p));
      case 'teacherRoster': return out_(teacherRoster_(p));
      case 'teacherSubmit': return out_(teacherSubmit_(p));
      case 'reports': return out_(reports_(p));
      default: return out_({ ok: false, error: 'bad action' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function roster_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(ROSTER);
  var n = sh.getLastRow() - 1;
  var v = sh.getRange(2, 1, n, 9).getValues();
  /* 考官對照表：名冊 N 欄（組別）、O 欄（考官），第 2～51 列 */
  var jd = {};
  sh.getRange(2, 14, 50, 2).getValues().forEach(function (j) { if (j[0] !== '') jd[String(j[0])] = String(j[1] || ''); });
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { no: Number(r[0]), name: r[1], area: r[2], ident: r[3], group: String(r[4]),
             room: r[5], comp: Number(r[6]) || 0, compIn: Number(r[8]) || 0, judge: jd[String(r[4])] || '' };
  });
}

function scans_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SCAN);
  var v = sh.getRange(2, 1, MAXROW - 1, 1).getValues();
  var out = [];
  v.forEach(function (r) { if (r[0] !== '') out.push(Number(r[0])); });
  return out;
}

function state_() { return { ok: true, roster: roster_(), scans: scans_(), ts: new Date().getTime() }; }

function find_(no) {
  var r = roster_();
  for (var i = 0; i < r.length; i++) if (r[i].no === no) return r[i];
  return null;
}

function checkin_(p) {
  var no = parseInt(p.no, 10);
  var person = find_(no);
  if (!person) return { ok: true, status: 'unknown', no: no };
  var sh = SpreadsheetApp.getActive().getSheetByName(SCAN);
  var col = sh.getRange(2, 1, MAXROW - 1, 1).getValues();
  var dup = false, empty = -1;
  for (var i = 0; i < col.length; i++) {
    if (col[i][0] === '') { if (empty < 0) empty = i; }
    else if (Number(col[i][0]) === no) dup = true;
  }
  if (dup) return { ok: true, status: 'dup', person: person };
  if (empty < 0) return { ok: false, error: '掃碼記錄已滿' };
  var row = empty + 2;
  var c = sh.getRange(row, 1);
  c.setNumberFormat('@').setValue(('000' + no).slice(-3));
  sh.getRange(row, 11).setValue(new Date());
  return { ok: true, status: 'ok', person: person };
}

function undo_(p) {
  var no = parseInt(p.no, 10);
  var sh = SpreadsheetApp.getActive().getSheetByName(SCAN);
  var col = sh.getRange(2, 1, MAXROW - 1, 1).getValues();
  var last = -1;
  for (var i = 0; i < col.length; i++) if (col[i][0] !== '' && Number(col[i][0]) === no) last = i;
  if (last < 0) return { ok: true, status: 'none' };
  sh.getRange(last + 2, 1).clearContent();
  sh.getRange(last + 2, 11).clearContent();
  return { ok: true, status: 'undone' };
}

function companions_(p) {
  var no = parseInt(p.no, 10), n = Math.max(0, Math.min(20, parseInt(p.n, 10) || 0));
  var sh = SpreadsheetApp.getActive().getSheetByName(ROSTER);
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (Number(ids[i][0]) === no) { sh.getRange(i + 2, 9).setValue(n); return { ok: true, n: n }; }
  }
  return { ok: false, error: 'not found' };
}


/* ================= 各區窗口：名冊確認 =================
 * 一次性設定：在 Apps Script 編輯器選 setupTeacher → 執行（需授權），
 * 會建立「師資連結」「師資回報」兩個分頁，每區產生一組不易猜的代碼與專屬連結。
 * 改過程式後記得：部署 → 管理部署作業 → 編輯 → 新版本。
 * 師資只能看到自己區的考生，回報只寫進「師資回報」，不會直接改動名冊。
 */
var TLINK = '師資連結', TREP = '師資回報';
var TEACHER_PAGE = 'https://steven4dev.github.io/scripture-reading-exam/115/teacher/';

function setupTeacher() {
  var ss = SpreadsheetApp.getActive();
  var areas = [];
  roster_().forEach(function (p) { if (areas.indexOf(p.area) < 0) areas.push(p.area); });
  var sh = ss.getSheetByName(TLINK) || ss.insertSheet(TLINK);
  var old = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { old[r[0]] = r[1]; });
  sh.clear();
  sh.getRange(1, 1, 1, 5).setValues([['區域', '代碼', '專屬連結（傳給該區窗口）', '應回報人數', '最近回報時間']]).setFontWeight('bold');
  var url = ScriptApp.getService().getUrl();
  var rows = areas.map(function (a) {
    var t = old[a] || Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    var link = TEACHER_PAGE + '?u=' + encodeURIComponent(url) + '&a=' + encodeURIComponent(a) + '&t=' + t;
    return [a, t, link, roster_().filter(function (p) { return p.area === a; }).length, ''];
  });
  sh.getRange(2, 1, rows.length, 5).setValues(rows);
  sh.setColumnWidth(3, 420);
  var rp = ss.getSheetByName(TREP) || ss.insertSheet(TREP);
  if (rp.getLastRow() < 1) rp.getRange(1, 1, 1, 8).setValues([['時間', '區域', '流水號', '姓名', '欄位', '原值', '新值', '備註']]).setFontWeight('bold');
}

function teacherOk_(p) {
  var sh = SpreadsheetApp.getActive().getSheetByName(TLINK);
  if (!sh || !p.area || !p.token) return -1;
  var v = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 2).getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === p.area && v[i][1] === p.token) return i + 2;
  return -1;
}

function teacherRoster_(p) {
  if (teacherOk_(p) < 0) return { ok: false, error: '連結無效，請向主辦單位索取新連結' };
  var rows = roster_().filter(function (r) { return r.area === p.area; })
    .map(function (r) { return { no: r.no, name: r.name, comp: r.comp, ident: r.ident }; });
  return { ok: true, area: p.area, rows: rows };
}

function teacherSubmit_(p) {
  var row = teacherOk_(p);
  if (row < 0) return { ok: false, error: '連結無效' };
  var ss = SpreadsheetApp.getActive(), rp = ss.getSheetByName(TREP), now = new Date();
  var mine = {};
  roster_().forEach(function (r) { if (r.area === p.area) mine[r.no] = r; });
  var out = [];
  // 「組別」＝學齡組（學齡前／國小組…／國中組／高中組），對應名冊的「對象」欄
  (p.changes || []).forEach(function (c) {
    var no = parseInt(c.no, 10), r = mine[no];
    if (!r || ['姓名', '組別', '家屬人數'].indexOf(c.field) < 0) return;
    out.push([now, p.area, ('000' + no).slice(-3), r.name, c.field, String(c.from == null ? '' : c.from).slice(0, 60), String(c.to == null ? '' : c.to).slice(0, 60), '']);
  });
  var note = String(p.note || '').slice(0, 500);
  if (!out.length) out.push([now, p.area, '', '', p.allOk ? '全部正確' : '備註', '', '', note]);
  else if (note) out.push([now, p.area, '', '', '備註', '', '', note]);
  rp.getRange(rp.getLastRow() + 1, 1, out.length, 8).setValues(out);
  ss.getSheetByName(TLINK).getRange(row, 5).setValue(now);
  return { ok: true, saved: out.length };
}

/* 管理頁：各區回報狀態（需管理密碼）。同一區以「最近一次送出」為準。 */
function reports_(p) {
  var vkey = PropertiesService.getScriptProperties().getProperty('VIEW_KEY');
  if (!vkey || p.key !== vkey) return { ok: false, error: 'wrong password' };
  var ss = SpreadsheetApp.getActive(), lk = ss.getSheetByName(TLINK), rp = ss.getSheetByName(TREP);
  if (!lk) return { ok: true, areas: [], note: '尚未執行 setupTeacher' };
  var areas = lk.getRange(2, 1, Math.max(1, lk.getLastRow() - 1), 5).getValues().filter(function (r) { return r[0] !== ''; });
  var reps = rp && rp.getLastRow() > 1 ? rp.getRange(2, 1, rp.getLastRow() - 1, 8).getValues() : [];
  var out = areas.map(function (a) {
    var last = a[4] ? new Date(a[4]).getTime() : 0, items = [], note = '';
    reps.forEach(function (r) {
      if (r[1] !== a[0] || !last || Math.abs(new Date(r[0]).getTime() - last) > 1000) return;
      if (r[4] === '備註') note = r[7];
      else if (r[4] === '全部正確') { /* 無修改 */ }
      else items.push({ no: r[2], name: r[3], field: r[4], from: r[5], to: r[6] });
    });
    return { area: a[0], total: a[3], last: last, status: !last ? 'none' : (items.length ? 'changed' : 'ok'), items: items, note: note };
  });
  return { ok: true, areas: out };
}
